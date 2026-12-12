# -*- coding: utf-8 -*-
"""Analyse des données importées depuis un export KoboCollect.

Le module ne fait que lire les tableaux produits par
:mod:`src.import_donnees` et le formulaire de référence : il ne modifie ni
l'export ni le XLSForm. Tous les chiffres sont calculés à partir des données
réellement présentes ; chaque pourcentage est accompagné de son effectif.
"""
from __future__ import annotations

from collections import Counter

import pandas as pd

from .formulaire import Formulaire, texte
from .import_donnees import DonneesImportees
from .logique import evaluer_souple

# Champs des indicateurs de tête validés lors du cadrage.
IND_CARTOGRAPHIE = {
    "cout_tonne_usd": "f7_cout_par_tonne_usd",
    "part_prix_achat_pct": "f7_part_prix_achat_pct",
    "jours_rupture_f3": "f3_prod_jours_rupture_3mois",
    "jours_rupture_f4": "f4_prod_jours_rupture_3mois",
    "score_stockage_f3": "f3_score_note",
    "zone_trajet_f4": "f4_zone_trajet_calculee",
}
COUT_TOURNEE = "f5_cout_tournee_total_usd"
CHARGE_TOURNEE_KG = "f5_tournee_charge_kg"
DISTANCE_TOURNEE_KM = "f5_tournee_distance_km"


# ---------------------------------------------------------------------------
# Petits utilitaires
# ---------------------------------------------------------------------------

def _masque_non_vide(serie: pd.Series) -> pd.Series:
    return serie.map(lambda v: texte(v) != "")


def _numerique(serie: pd.Series) -> pd.Series:
    return pd.to_numeric(serie.map(texte), errors="coerce")


def _arrondi(valeur, decimales: int = 2):
    if valeur is None or (isinstance(valeur, float) and pd.isna(valeur)):
        return None
    return round(float(valeur), decimales)


def _resume_numerique(serie: pd.Series) -> dict | None:
    nombres = _numerique(serie).dropna()
    if nombres.empty:
        return None
    return {
        "n": int(len(nombres)),
        "moyenne": _arrondi(nombres.mean()),
        "mediane": _arrondi(nombres.median()),
        "minimum": _arrondi(nombres.min()),
        "maximum": _arrondi(nombres.max()),
    }


def _libelle(form: Formulaire, champ, code: str) -> str:
    if champ is None or not getattr(champ, "liste", ""):
        return code
    return form.libelle_choix(champ.liste, code)


def _repartition(form: Formulaire, champ, serie: pd.Series) -> list[dict]:
    """Effectifs et pourcentages d'un champ à choix unique (codes convertis)."""
    valeurs = [texte(v) for v in serie.tolist()]
    compte = Counter(v for v in valeurs if v != "")
    total = sum(compte.values())
    lignes = []
    for code, effectif in compte.most_common():
        lignes.append({
            "code": code,
            "libelle": _libelle(form, champ, code),
            "n": effectif,
            "pct": _arrondi(100.0 * effectif / total, 1) if total else None,
        })
    return lignes


def _repartition_multiple(form: Formulaire, champ, serie: pd.Series) -> list[dict]:
    """Comptage des modalités retenues dans un choix multiple « collé »."""
    compte: Counter = Counter()
    repondus = 0
    for valeur in serie.tolist():
        jetons = texte(valeur).split()
        if jetons:
            repondus += 1
            for jeton in dict.fromkeys(jetons):
                compte[jeton] += 1
    lignes = []
    for code, effectif in compte.most_common():
        lignes.append({
            "code": code,
            "libelle": _libelle(form, champ, code),
            "n": effectif,
            "pct": _arrondi(100.0 * effectif / repondus, 1) if repondus else None,
        })
    return lignes


def _serie_tableau(donnees: DonneesImportees, champ) -> pd.Series | None:
    """Série des valeurs d'un champ : tableau principal ou sa répétition."""
    if champ.nom in donnees.principale.columns:
        return donnees.principale[champ.nom]
    if champ.repetition and champ.repetition in donnees.repetitions:
        table = donnees.repetitions[champ.repetition]
        if champ.nom in table.columns:
            return table[champ.nom]
    return None


def _dict_ligne(ligne) -> dict[str, str]:
    return {str(k): texte(v) for k, v in ligne.items()}


def _pertinente(expression: str, valeurs: dict[str, str]) -> bool:
    """Comme dans le générateur de test : expression illisible = pertinent."""
    if not expression:
        return True
    resultat, _ = evaluer_souple(expression, valeurs)
    return True if resultat is None else bool(resultat)


# ---------------------------------------------------------------------------
# Contrôles de qualité
# ---------------------------------------------------------------------------

def _qualite(donnees: DonneesImportees, form: Formulaire) -> dict:
    principale = donnees.principale
    resultat: dict = {"doublons_uuid": 0, "uuid_en_doublon": 0,
                      "uuid_manquants": 0, "obligatoires": [],
                      "contraintes": []}

    if "_uuid" in principale.columns:
        uuids = [texte(v) for v in principale["_uuid"].tolist()]
        resultat["uuid_manquants"] = sum(1 for u in uuids if u == "")
        compte = Counter(u for u in uuids if u != "")
        doublons = {u: n for u, n in compte.items() if n > 1}
        resultat["uuid_en_doublon"] = len(doublons)
        resultat["doublons_uuid"] = sum(n - 1 for n in doublons.values())

    for champ in form.champs:
        expression = getattr(champ, "constraint", "") or getattr(champ, "contrainte", "")
        est_requis = bool(getattr(champ, "required", False))
        if not est_requis and not expression:
            continue
        serie = _serie_tableau(donnees, champ)
        if serie is None:
            continue
        table = (donnees.repetitions.get(champ.repetition)
                 if champ.repetition else principale)
        if champ.repetition and table is None:
            continue
        if table is None or champ.nom not in table.columns:
            table = principale
        manquants = 0
        concernes = 0
        violations = 0
        non_verifiables = 0
        for _, ligne in table.iterrows():
            valeurs = _dict_ligne(ligne)
            propre = valeurs.get(champ.nom, "")
            if est_requis and _pertinente(champ.relevant, valeurs):
                concernes += 1
                if propre == "":
                    manquants += 1
            if expression and propre != "":
                verdict, _ = evaluer_souple(expression, valeurs, courant=propre)
                if verdict is None:
                    non_verifiables += 1
                elif not verdict:
                    violations += 1
        if est_requis:
            resultat["obligatoires"].append({
                "champ": champ.nom,
                "libelle": champ.libelle_fr,
                "concernes": concernes,
                "manquants": manquants,
            })
        if expression:
            resultat["contraintes"].append({
                "champ": champ.nom,
                "libelle": champ.libelle_fr,
                "violations": violations,
                "non_verifiables": non_verifiables,
                "expression": expression,
            })
    return resultat


# ---------------------------------------------------------------------------
# Indicateurs et croisements
# ---------------------------------------------------------------------------

def _indicateurs(donnees: DonneesImportees, form: Formulaire) -> dict:
    principale = donnees.principale
    sortie: dict = {}
    for cle, nom in IND_CARTOGRAPHIE.items():
        champ = form.champ(nom)
        serie = _serie_tableau(donnees, champ) if champ else None
        if serie is None:
            sortie[cle] = None
            continue
        if cle == "zone_trajet_f4":
            repartition = _repartition(form, champ, serie)
            part = next((l["pct"] for l in repartition if l["code"] == "plus_5h"), None)
            effectif = next((l["n"] for l in repartition if l["code"] == "plus_5h"), 0)
            sortie[cle] = {"repartition": repartition, "n_plus_5h": effectif,
                           "pct_plus_5h": part}
        else:
            sortie[cle] = _resume_numerique(serie)

    # Coût par tonne-kilomètre, dérivé des trois champs de la tournée.
    necessaires = [COUT_TOURNEE, CHARGE_TOURNEE_KG, DISTANCE_TOURNEE_KM]
    if all(n in principale.columns for n in necessaires):
        cout = _numerique(principale[COUT_TOURNEE])
        charge_t = _numerique(principale[CHARGE_TOURNEE_KG]) / 1000.0
        distance = _numerique(principale[DISTANCE_TOURNEE_KM])
        denominateur = charge_t * distance
        derives = cout.where((denominateur > 0) & cout.notna())
        derives = derives.dropna()
        sortie["cout_tonne_km"] = (
            {"n": int(len(derives)), "moyenne": _arrondi(derives.mean()),
             "mediane": _arrondi(derives.median())}
            if not derives.empty else None
        )
    else:
        sortie["cout_tonne_km"] = None
    return sortie


def _table_croisee(donnees: DonneesImportees, form: Formulaire,
                   nom_lignes: str, nom_colonnes: str) -> dict | None:
    """Tableau croisé effectifs (lignes × colonnes), libellés si choix."""
    champ_l = form.champ(nom_lignes)
    champ_c = form.champ(nom_colonnes)
    serie_l = _serie_tableau(donnees, champ_l) if champ_l else None
    serie_c = _serie_tableau(donnees, champ_c) if champ_c else None
    if serie_l is None or serie_c is None:
        return None
    lignes: Counter = Counter()
    colonnes: Counter = Counter()
    cellules: Counter = Counter()
    for valeur_l, valeur_c in zip(serie_l.tolist(), serie_c.tolist()):
        l, c = texte(valeur_l), texte(valeur_c)
        if l == "" or c == "":
            continue
        lignes[l] += 1
        colonnes[c] += 1
        cellules[(l, c)] += 1
    ordre_l = [code for code, _ in lignes.most_common()]
    ordre_c = [code for code, _ in colonnes.most_common()]
    return {
        "lignes": [{"code": code, "libelle": _libelle(form, champ_l, code),
                    "total": lignes[code]} for code in ordre_l],
        "colonnes": [{"code": code, "libelle": _libelle(form, champ_c, code),
                      "total": colonnes[code]} for code in ordre_c],
        "cellules": {f"{l}|{c}": n for (l, c), n in cellules.items()},
    }


def _moyenne_par_categorie(donnees: DonneesImportees, form: Formulaire,
                           nom_categorie: str, nom_numerique: str) -> dict | None:
    """Moyenne d'un champ numérique selon les modalités d'un choix."""
    champ_cat = form.champ(nom_categorie)
    champ_num = form.champ(nom_numerique)
    serie_cat = _serie_tableau(donnees, champ_cat) if champ_cat else None
    serie_num = _serie_tableau(donnees, champ_num) if champ_num else None
    if serie_cat is None or serie_num is None:
        return None
    groupes: dict[str, list[float]] = {}
    for cat, brut in zip(serie_cat.tolist(), serie_num.tolist()):
        categorie, valeur = texte(cat), texte(brut)
        if categorie == "" or valeur == "":
            continue
        try:
            groupes.setdefault(categorie, []).append(float(valeur.replace(",", ".")))
        except ValueError:
            continue
    lignes = []
    for code, valeurs in sorted(groupes.items(), key=lambda kv: -len(kv[1])):
        moyennes = pd.Series(valeurs)
        lignes.append({
            "code": code,
            "libelle": _libelle(form, champ_cat, code),
            "n": len(valeurs),
            "moyenne": _arrondi(moyennes.mean()),
            "mediane": _arrondi(moyennes.median()),
        })
    return {"categorie": nom_categorie, "numerique": nom_numerique, "lignes": lignes}


def _croisements(donnees: DonneesImportees, form: Formulaire) -> dict:
    return {
        "dps_zone_trajet": _table_croisee(donnees, form, "dps", "f4_zone_trajet_calculee"),
        "dps_etat_f6": _table_croisee(donnees, form, "dps", "f6_etat"),
        "produit_voie_f7": _table_croisee(donnees, form, "f7_produit", "f7_voie_entree"),
        "type_etab_ruptures": _moyenne_par_categorie(
            donnees, form, "f1_type_etab", "f4_prod_jours_rupture_3mois"),
        "moyen_tarif_f5": _moyenne_par_categorie(
            donnees, form, "f5_type_moyen", "f5_tarif_facture_usd"),
        "categorie_f8": (
            _repartition(form, form.champ("f8_categorie"),
                         _serie_tableau(donnees, form.champ("f8_categorie")))
            if form.champ("f8_categorie") and
            _serie_tableau(donnees, form.champ("f8_categorie")) is not None
            else None
        ),
    }


# ---------------------------------------------------------------------------
# Analyse complète
# ---------------------------------------------------------------------------

def analyser(donnees: DonneesImportees, form: Formulaire) -> dict:
    """Calcule toutes les statistiques à partir des données importées."""
    principale = donnees.principale
    champs: list[dict] = []
    for champ in form.champs:
        serie = _serie_tableau(donnees, champ)
        info = {
            "nom": champ.nom,
            "libelle": champ.libelle_fr,
            "type": champ.type,
            "section": champ.section_libelle or champ.section or "",
            "repetition": champ.repetition or "",
            "present": serie is not None,
            "n": 0,
            "taux": None,
        }
        if serie is not None:
            denominateur = len(serie)
            info["n"] = int(_masque_non_vide(serie).sum())
            info["taux"] = _arrondi(100.0 * info["n"] / denominateur, 1) if denominateur else None
            if champ.est_choix_unique:
                info["repartition"] = _repartition(form, champ, serie)
            elif champ.est_choix_multiple:
                info["repartition"] = _repartition_multiple(form, champ, serie)
            elif champ.type in ("integer", "decimal"):
                info["numerique"] = _resume_numerique(serie)
            elif champ.type in ("date", "dateTime"):
                dates = sorted(v for v in (texte(x) for x in serie.tolist()) if v)
                if dates:
                    info["debut"] = dates[0]
                    info["fin"] = dates[-1]
            elif champ.type == "geopoint":
                valides = 0
                for valeur in serie.tolist():
                    morceaux = texte(valeur).split()
                    if len(morceaux) >= 2:
                        try:
                            float(morceaux[0].replace(",", "."))
                            float(morceaux[1].replace(",", "."))
                            valides += 1
                        except ValueError:
                            pass
                info["points_valides"] = valides
        champs.append(info)

    def repartition_de(nom: str):
        champ = form.champ(nom)
        serie = _serie_tableau(donnees, champ) if champ else None
        return _repartition(form, champ, serie) if serie is not None else []

    return {
        "effectif": len(principale),
        "types_visite": repartition_de("type_visite"),
        "dps": repartition_de("dps"),
        "champs": champs,
        "qualite": _qualite(donnees, form),
        "indicateurs": _indicateurs(donnees, form),
        "croisements": _croisements(donnees, form),
    }
