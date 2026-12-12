# -*- coding: utf-8 -*-
"""Génère des données fictives « TEST » conformes au XLSForm de référence.

Le script ne sert qu'aux tests : il remplit le formulaire réel, respecte les
conditions de pertinence (`relevant`), les contraintes (`constraint`) et les
groupes répétés, puis écrit les mêmes soumissions dans tous les formats que
l'import doit savoir lire :

- ``export_codes.xlsx``      : codes, une feuille par groupe répété ;
- ``export_libelles.xlsx``   : libellés français, en-têtes avec le chemin des groupes ;
- ``export_points_virgules.csv`` : codes, séparateur ``;``, choix multiples éclatés ;
- ``export_virgules.csv``    : libellés, séparateur ``,``, choix multiples en une colonne ;
- ``soumissions_xml/*.xml``  : une soumission KoboCollect par fichier ;
- ``soumissions_xml.zip``    : les mêmes fichiers dans une archive ;
- des fichiers limites : vide, malformé, colonnes manquantes, encodage Windows.

``attendus.json`` contient les effectifs calculés à la génération, sans passer
par l'import : c'est la référence indépendante des tests.

Usage :
    python tests/generer_donnees_test.py
"""
from __future__ import annotations

import csv
import json
import random
import sys
import zipfile
from collections import Counter
from datetime import date, timedelta
from pathlib import Path
from xml.etree import ElementTree

RACINE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RACINE))

import pandas as pd  # noqa: E402

from src.formulaire import Champ, Formulaire, texte  # noqa: E402
from src.logique import calculer, evaluer, ErreurExpression  # noqa: E402

DOSSIER = RACINE / "tests" / "donnees"
XLSFORM = (RACINE.parent / "XLSForm_KoboToolbox"
           / "XLSForm_Cartographie_Logistique_RDC_KoboToolbox.xlsx")

GRAINE = 20261211
NB_SOUMISSIONS = 240

# Coordonnées approximatives des chefs-lieux, uniquement pour fabriquer des
# points GPS plausibles dans les données de test.
CENTRES = {
    "hk": (-11.6647, 27.4794),
    "mn": (-2.9490, 25.9180),
    "kr": (-5.8950, 22.4090),
    "ke": (-6.1500, 23.6000),
    "it": (1.5600, 30.2500),
    "kc": (-5.8200, 13.4500),
    "tp": (0.5150, 25.1910),
    "kn": (-4.3276, 15.3136),
    "kl": (-3.3167, 17.3833),
    "national": (-4.3276, 15.3136),
}

POIDS_TYPES = [
    ("etablissement_entrepot", 26),
    ("etablissement_ess", 28),
    ("dps", 12),
    ("transporteur", 12),
    ("troncon", 12),
    ("cout_acquisition", 7),
    ("entretien", 3),
]

# (fragment du nom, minimum, maximum), du plus précis au plus général.
PLAGES_DECIMALES = [
    ("capacite_tonnes", 3.0, 25.0),
    ("part_espace", 5.0, 60.0),
    ("taux_occupation", 30.0, 95.0),
    ("poids_total_distribue_tonnes", 5.0, 200.0),
    ("poids_total_recu_kg", 200.0, 6000.0),
    ("tournee_charge_kg", 200.0, 4000.0),
    ("poids_moyen_colis_kg", 5.0, 40.0),
    ("poids_moyen_enleve_kg", 20.0, 500.0),
    ("poids_moyen_kg", 100.0, 2000.0),
    ("poids_kg", 20.0, 1500.0),
    ("quantite", 50.0, 5000.0),
    ("prix_achat", 500.0, 40000.0),
    ("fret_international", 100.0, 6000.0),
    ("assurance", 50.0, 1500.0),
    ("dedouanement", 100.0, 5000.0),
    ("transport_national", 100.0, 5000.0),
    ("valeur_perimes", 0.0, 4000.0),
    ("perte_valeur", 0.0, 3000.0),
    ("valeur_stock", 800.0, 45000.0),
    ("budget_distribution", 20000.0, 400000.0),
    ("carburant", 50.0, 800.0),
    ("per_diems", 20.0, 400.0),
    ("peages", 0.0, 150.0),
    ("autres_frais", 0.0, 200.0),
    ("tarif_facture", 100.0, 4000.0),
    ("tournee_cout_usd", 100.0, 3000.0),
    ("tournee_distance_km", 40.0, 600.0),
    ("distance_km", 5.0, 350.0),
    ("delai_moyen_jours", 1.0, 45.0),
    ("retard_moyen_jours", 0.0, 20.0),
    ("loyer", 100.0, 5000.0),
    ("energie", 50.0, 2500.0),
    ("salaires", 500.0, 15000.0),
    ("manutention", 100.0, 3000.0),
    ("securite_assurance", 50.0, 1500.0),
    ("surface_m2", 15.0, 400.0),
    ("volume_m3", 40.0, 1200.0),
    ("cout_dernier_ramassage", 20.0, 600.0),
    ("trans_duree", 1.0, 20.0),
    ("temps", 0.5, 10.0),
    ("entretien", 20.0, 300.0),
    ("pct", 10.0, 90.0),
]

PLAGES_ENTIERES = [
    ("jours_rupture", 0, 90),
    ("nb_approvisionnes", 1, 35),
    ("nb_receptions", 1, 24),
    ("nb_colis", 0, 200),
    ("nb_ramassages", 0, 24),
    ("nb_zones_sante", 8, 35),
    ("nb_ess_publiques", 0, 70),
    ("nb_ess_privees", 0, 50),
    ("nb_ess_non_desservies", 0, 20),
    ("nb_ess_rupture", 0, 30),
    ("nb_tournees", 1, 60),
    ("nb_ess_livrees", 2, 15),
    ("nb_personnel", 1, 12),
]


class GenerationImpossible(Exception):
    """Le générateur refuse de produire une valeur qui violerait le formulaire."""


# ---------------------------------------------------------------------------
# Choix des valeurs
# ---------------------------------------------------------------------------

def _plage(nom: str, table, defaut):
    for fragment, mini, maxi in table:
        if fragment in nom:
            return mini, maxi
    return defaut


def _texte_libre(nom: str, numero: int) -> str:
    if "nom_repondant" in nom:
        return f"Répondant TEST {numero:03d}"
    if nom == "enqueteur_nom":
        return f"Enquêteur TEST {numero % 12:02d}"
    if "nom" in nom or "structure" in nom:
        return f"Structure TEST {numero:03d}"
    if "code" in nom:
        return f"CODE-{numero:03d}"
    if "numero" in nom or "num_" in nom:
        return f"N-{numero:04d}"
    if nom == "periode_couverte":
        return "01/2025 - 12/2025"
    if nom == "langue_entretien":
        return "Français"
    if nom in ("f8_langue_entretien", "f8_q81_arrivee_produits"):
        return "Observation TEST"
    if "raison" in nom:
        return "Activité récente (TEST)"
    if nom.startswith("f8_q") or "observation" in nom or "remarque" in nom:
        return f"Observation TEST {numero:03d}"
    if "autre" in nom:
        return "Autre (TEST)"
    return f"Valeur TEST {numero:03d}"


def _choix_poids(nom: str, rng: random.Random) -> list[tuple[str, int]] | None:
    if nom in ("f1_consentement", "f2_consentement", "f5_consentement", "f8_consentement"):
        return [("oui", 90), ("non", 10)]
    if nom == "f1_activite_12mois":
        return [("oui", 88), ("non", 12)]
    if nom == "statut_visite":
        return [("realisee", 92), ("etablissement_ferme", 2), ("inaccessible", 2),
                ("refus_repondant", 2), ("repondant_absent", 1), ("remplace", 1)]
    return None


def _valeur(
    champ: Champ,
    form: Formulaire,
    rng: random.Random,
    valeurs: dict[str, str],
    numero: int,
):
    nom = champ.nom
    if champ.type == "select_one":
        return _valeur_choix(champ, form, rng, valeurs)
    if champ.type == "select_multiple":
        candidats = form.choix_filtres(champ, valeurs) or form.codes(champ.liste)
        if not candidats:
            return ""
        nombre = rng.choice([1, 1, 2, 2, 3])
        retenus = rng.sample(candidats, min(nombre, len(candidats)))
        return " ".join(retenus)
    if champ.type == "integer":
        mini, maxi = _plage(nom, PLAGES_ENTIERES, (0, 50))
        return str(rng.randint(mini, maxi))
    if champ.type == "decimal":
        mini, maxi = _plage(nom, PLAGES_DECIMALES, (1.0, 100.0))
        valeur = rng.uniform(mini, maxi)
        return f"{valeur:.1f}" if maxi <= 100 else f"{valeur:.0f}"
    if champ.type == "date":
        jour = date(2026, 10, 1) + timedelta(days=rng.randint(0, 70))
        return jour.isoformat()
    if champ.type == "geopoint":
        return _point(nom, rng, valeurs)
    if champ.type == "image":
        return f"photo_{numero:03d}_{rng.randint(1000, 9999)}.jpg"
    if champ.type == "note" or champ.calculation:
        return ""
    if nom.endswith("_score_note"):
        prefixe = nom[: -len("_score_note")]
        observations = [
            v for cle, v in valeurs.items() if cle.startswith(prefixe + "_obs_")
        ]
        return str(sum(1 for v in observations if v == "oui"))
    return _texte_libre(nom, numero)


def _valeur_choix(
    champ: Champ,
    form: Formulaire,
    rng: random.Random,
    valeurs: dict[str, str],
) -> str:
    candidats = form.choix_filtres(champ, valeurs) or form.codes(champ.liste)
    if not candidats:
        return ""
    if champ.nom == "type_visite":
        population = [code for code, _ in POIDS_TYPES]
        poids = [poids for _, poids in POIDS_TYPES]
        return rng.choices(population, poids)[0]
    if champ.nom == "dps":
        return _dps(rng, valeurs)
    if "_rang" in champ.nom:
        return _valeur_rang(champ, rng, valeurs, candidats)
    poids = _choix_poids(champ.nom, rng)
    if poids:
        codes = [code for code, _ in poids]
        masses = [masse for _, masse in poids]
        if all(code in candidats for code in codes):
            return rng.choices(codes, masses)[0]
    if not champ.required and rng.random() < 0.06:
        return ""
    return rng.choice(candidats)


def _dps(rng: random.Random, valeurs: dict[str, str]) -> str:
    province = rng.choices(
        ["hk", "mn", "kr", "ke", "it", "kc", "tp", "kn", "kl"],
        [14, 10, 12, 11, 12, 10, 10, 12, 9],
    )[0]
    if valeurs.get("type_visite") in ("dps", "entretien") and rng.random() < 0.25:
        return "national"
    return province


def _valeur_rang(
    champ: Champ,
    rng: random.Random,
    valeurs: dict[str, str],
    candidats: list[str],
) -> str:
    prefixe = champ.nom[:-1]
    deja = {v for cle, v in valeurs.items() if cle.startswith(prefixe) and v}
    restants = [c for c in candidats if c not in deja]
    if not restants:
        return ""
    return rng.choice(restants)


def _point(nom: str, rng: random.Random, valeurs: dict[str, str]) -> str:
    centre = CENTRES.get(texte(valeurs.get("dps")), CENTRES["kn"])
    latitude = centre[0] + rng.uniform(-0.35, 0.35)
    longitude = centre[1] + rng.uniform(-0.35, 0.35)
    return f"{latitude:.5f} {longitude:.5f} 0 {rng.randint(3, 25)}"


# ---------------------------------------------------------------------------
# Remplissage d'une soumission
# ---------------------------------------------------------------------------

def _pertinent(expression: str, valeurs: dict[str, str]) -> bool:
    if not expression:
        return True
    try:
        return evaluer(expression, valeurs)
    except ErreurExpression:
        return True


def generer_soumission(form: Formulaire, rng: random.Random, numero: int) -> dict:
    valeurs: dict[str, str] = {}
    repetitions: dict[str, list[dict[str, str]]] = {}
    for champ in form.champs:
        if champ.est_note:
            continue
        if champ.repetition:
            if champ.repetition not in repetitions:
                repetitions[champ.repetition] = _lignes_repetition(
                    form, champ.repetition, rng, valeurs
                )
            for ligne in repetitions[champ.repetition]:
                contexte = {**valeurs, **ligne}
                if not _pertinent(champ.relevant, contexte):
                    continue
                if champ.calculation:
                    continue
                valeur = _valeur(champ, form, rng, contexte, numero)
                if valeur != "":
                    ligne[champ.nom] = valeur
            continue
        if champ.calculation:
            continue
        if not _pertinent(champ.relevant, valeurs):
            continue
        valeur = _valeur(champ, form, rng, valeurs, numero)
        if valeur != "":
            valeurs[champ.nom] = valeur

    for champ in form.champs:
        if not champ.calculation or champ.repetition:
            continue
        if not _pertinent(champ.relevant, valeurs):
            continue
        try:
            resultat = calculer(champ.calculation, valeurs)
        except ErreurExpression:
            continue
        if resultat != "" and resultat is not None:
            valeurs[champ.nom] = _en_texte(resultat)
    return {"principale": valeurs, "repetitions": repetitions}


def _lignes_repetition(
    form: Formulaire,
    nom: str,
    rng: random.Random,
    valeurs: dict[str, str],
) -> list[dict[str, str]]:
    repetition = form.repetitions[nom]
    if not _pertinent(repetition.relevant, valeurs):
        return []
    bornes = {
        "f3_pertes_rep": ([0, 1, 2, 3], [2, 5, 3, 1]),
        "f3_produits_rep": ([4, 5, 6, 7, 8], [2, 4, 4, 3, 1]),
        "f4_produits_rep": ([4, 5, 6, 7, 8], [2, 4, 4, 3, 1]),
        "f2_mapping_rep": ([2, 3, 4, 5, 6, 7, 8], [1, 2, 3, 3, 2, 1, 1]),
        "f5_itin_rep": ([1, 2, 3, 4], [3, 4, 2, 1]),
        "f7_lignes_rep": ([1, 2, 3, 4], [3, 4, 2, 1]),
    }
    nombres, poids = bornes.get(nom, ([0, 1, 2, 3], [1, 4, 3, 1]))
    return [{} for _ in range(rng.choices(nombres, poids)[0])]


def _en_texte(valeur) -> str:
    if isinstance(valeur, float):
        return f"{valeur:.2f}".rstrip("0").rstrip(".")
    return str(valeur)


# ---------------------------------------------------------------------------
# Écriture des fichiers
# ---------------------------------------------------------------------------

def _champs_principaux(form: Formulaire) -> list[str]:
    return [
        c.nom for c in form.champs
        if not c.repetition and not c.est_note
    ]


def _champs_repetition(form: Formulaire, nom: str) -> list[str]:
    return [c.nom for c in form.champs if c.repetition == nom and not c.est_note]


def _entetes_principales(form: Formulaire) -> list[str]:
    return ["_id", "_uuid", "_submission_time", "__version__", "_index"] + _champs_principaux(form)


def _entetes_repetition(form: Formulaire, nom: str) -> list[str]:
    return ["_index", "_parent_index", "_submission__uuid"] + _champs_repetition(form, nom)


def _tableau_principal(form: Formulaire, soumissions: list[dict], libelles: bool) -> pd.DataFrame:
    lignes = []
    for numero, soumission in enumerate(soumissions, start=1):
        valeurs = soumission["principale"]
        ligne = {
            "_id": str(numero),
            "_uuid": f"uuid-test-{numero:04d}",
            "_submission_time": f"2026-10-{(numero % 28) + 1:02d} 09:{(numero * 7) % 60:02d}:00",
            "__version__": form.version,
            "_index": str(numero - 1),
        }
        for nom in _champs_principaux(form):
            champ = form.champ(nom)
            ligne[nom] = _valeur_ecrite(form, champ, valeurs.get(nom, ""), libelles)
        lignes.append(ligne)
    return pd.DataFrame(lignes, columns=_entetes_principales(form))


def _tableau_repetition(
    form: Formulaire,
    nom: str,
    soumissions: list[dict],
    libelles: bool,
) -> pd.DataFrame:
    lignes = []
    for numero, soumission in enumerate(soumissions, start=1):
        for position, valeurs in enumerate(soumission["repetitions"].get(nom, [])):
            ligne = {
                "_index": f"{numero - 1}-{position}",
                "_parent_index": str(numero - 1),
                "_submission__uuid": f"uuid-test-{numero:04d}",
            }
            for champ_nom in _champs_repetition(form, nom):
                champ = form.champ(champ_nom)
                ligne[champ_nom] = _valeur_ecrite(
                    form, champ, valeurs.get(champ_nom, ""), libelles
                )
            lignes.append(ligne)
    return pd.DataFrame(lignes, columns=_entetes_repetition(form, nom))


def _valeur_ecrite(form: Formulaire, champ: Champ, valeur: str, libelles: bool) -> str:
    if not libelles or not valeur or champ is None:
        return valeur
    if champ.est_choix_unique:
        return form.libelle_choix(champ.liste, valeur)
    if champ.est_choix_multiple:
        return " ".join(form.libelle_choix(champ.liste, code) for code in valeur.split())
    return valeur


def _entete(form: Formulaire, champ: Champ, libelles: bool) -> str:
    if not libelles:
        return champ.nom
    chemin = champ.chemin_libelle
    if chemin in ("", "En-tête"):
        return champ.libelle_fr
    return f"{chemin} / {champ.libelle_fr}"


def _ecrire_xlsx(chemin: Path, form: Formulaire, soumissions: list[dict], libelles: bool):
    with pd.ExcelWriter(chemin, engine="openpyxl") as classeur:
        tableau = _eclater_gps(_tableau_principal(form, soumissions, libelles), form)
        _verifier_entetes(tableau.columns, chemin.name)
        tableau.to_excel(classeur, sheet_name="soumissions", index=False)
        for nom in form.repetitions:
            table = _eclater_gps(_tableau_repetition(form, nom, soumissions, libelles), form)
            _verifier_entetes(table.columns, f"{chemin.name} / {nom}")
            table.to_excel(classeur, sheet_name=nom[:31], index=False)


def _eclater_gps(tableau: pd.DataFrame, form: Formulaire) -> pd.DataFrame:
    """Sépare chaque point GPS en latitude, longitude, altitude et précision."""
    colonnes: list[str] = []
    donnees: dict[str, list[str]] = {}
    for colonne in tableau.columns:
        champ = form.champ(colonne)
        if champ is None or champ.type != "geopoint":
            colonnes.append(colonne)
            donnees[colonne] = list(tableau[colonne].astype(str))
            continue
        parties = {"latitude": [], "longitude": [], "altitude": [], "precision": []}
        for valeur in tableau[colonne].astype(str):
            morceaux = valeur.split()
            for position, partie in enumerate(parties):
                parties[partie].append(morceaux[position] if position < len(morceaux) else "")
        for partie, valeurs in parties.items():
            nom = f"{colonne}_{partie}"
            colonnes.append(nom)
            donnees[nom] = valeurs
    return pd.DataFrame(donnees, columns=colonnes)


def _verifier_entetes(colonnes, origine: str):
    vus = set()
    for colonne in colonnes:
        if colonne in vus:
            raise GenerationImpossible(
                f"En-tête en double dans {origine} : « {colonne} ». "
                "Le fichier de test ne serait pas lisible sans ambiguïté."
            )
        vus.add(colonne)


def _ecrire_csv(chemin: Path, form: Formulaire, soumissions: list[dict],
                libelles: bool, separateur: str, eclate: bool, encodage: str = "utf-8-sig"):
    tableau = _eclater_gps(_tableau_principal(form, soumissions, libelles), form)
    if eclate:
        tableau = _eclater_choix_multiples(form, tableau, libelles)
    tableau = tableau.drop(columns=["_id"])
    _verifier_entetes(tableau.columns, chemin.name)
    tableau.to_csv(chemin, sep=separateur, index=False, encoding=encodage,
                   lineterminator="\r\n", quoting=csv.QUOTE_MINIMAL)


def _eclater_choix_multiples(form: Formulaire, tableau: pd.DataFrame, libelles: bool) -> pd.DataFrame:
    colonnes = []
    for colonne in tableau.columns:
        champ = form.champ(colonne)
        if champ is not None and champ.est_choix_multiple:
            codes = form.codes(champ.liste)
            for code in codes:
                etiquette = form.libelle_choix(champ.liste, code) if libelles else code
                nom = f"{colonne}/{etiquette}"
                colonnes.append((nom, code, colonne))
        else:
            colonnes.append((colonne, None, colonne))
    resultat = pd.DataFrame(index=tableau.index)
    for nom, code, source in colonnes:
        if code is None:
            resultat[nom] = tableau[source]
        else:
            resultat[nom] = [
                "1" if code in texte(v).split() else "0" for v in tableau[source]
            ]
    return resultat


def _ecrire_xml(dossier: Path, form: Formulaire, soumissions: list[dict]):
    dossier.mkdir(parents=True, exist_ok=True)
    for numero, soumission in enumerate(soumissions, start=1):
        racine = ElementTree.Element("data", {"id": form.form_id})
        formhub = ElementTree.SubElement(racine, "formhub")
        ElementTree.SubElement(formhub, "uuid").text = f"uuid-test-{numero:04d}"
        meta = ElementTree.SubElement(racine, "meta")
        ElementTree.SubElement(meta, "instanceID").text = f"uuid:uuid-test-{numero:04d}"
        ElementTree.SubElement(racine, "start").text = "2026-10-01 08:00:00"
        ElementTree.SubElement(racine, "__version__").text = form.version
        for champ in form.champs:
            if champ.repetition or champ.est_note or champ.calculation:
                continue
            valeur = soumission["principale"].get(champ.nom, "")
            if valeur:
                ElementTree.SubElement(racine, champ.nom).text = valeur
        for nom in form.repetitions:
            lignes = soumission["repetitions"].get(nom, [])
            for ligne in lignes:
                groupe = ElementTree.SubElement(racine, nom)
                for champ_nom, valeur in ligne.items():
                    if valeur:
                        ElementTree.SubElement(groupe, champ_nom).text = valeur
        contenu = ElementTree.tostring(racine, encoding="utf-8", xml_declaration=True)
        (dossier / f"soumission_{numero:04d}.xml").write_bytes(contenu)


def _ecrire_zip(chemin: Path, dossier: Path):
    with zipfile.ZipFile(chemin, "w", zipfile.ZIP_DEFLATED) as archive:
        for fichier in sorted(dossier.glob("*.xml")):
            archive.write(fichier, fichier.name)


def _ecrire_fichiers_limites(form: Formulaire, soumissions: list[dict]):
    """Fichiers volontairement inutilisables, pour vérifier les messages d'erreur."""
    DOSSIER.mkdir(parents=True, exist_ok=True)
    (DOSSIER / "vide.csv").write_bytes(b"")
    (DOSSIER / "malforme.xml").write_bytes(b"<data><champ>sans fin")
    with pd.ExcelWriter(DOSSIER / "vide.xlsx", engine="openpyxl") as classeur:
        pd.DataFrame(columns=["_uuid", "type_visite"]).to_excel(
            classeur, sheet_name="soumissions", index=False
        )
    with pd.ExcelWriter(DOSSIER / "sans_colonnes.xlsx", engine="openpyxl") as classeur:
        pd.DataFrame({"a": [1, 2], "b": ["x", "y"]}).to_excel(
            classeur, sheet_name="soumissions", index=False
        )
    tableau = _tableau_principal(form, soumissions, libelles=False)
    colonnes = [c for c in ("_uuid", "type_visite", "dps") if c in tableau.columns]
    tableau[colonnes].to_csv(
        DOSSIER / "colonnes_manquantes.csv", sep=";", index=False, encoding="utf-8-sig"
    )


def _attendus(form: Formulaire, soumissions: list[dict]) -> dict:
    types = Counter(s["principale"].get("type_visite", "") for s in soumissions)
    provinces = Counter(s["principale"].get("dps", "") for s in soumissions)
    repetitions = {
        nom: sum(len(s["repetitions"].get(nom, [])) for s in soumissions)
        for nom in form.repetitions
    }
    consentements = sum(
        1 for s in soumissions if s["principale"].get("f1_consentement") == "oui"
    )
    return {
        "soumissions": len(soumissions),
        "types_visite": dict(types),
        "dps": dict(provinces),
        "repetitions": repetitions,
        "f1_consentement_oui": consentements,
        "repartition": {
            nom: dict(Counter(
                s["principale"].get(nom, "") for s in soumissions
                if s["principale"].get(nom, "")
            ))
            for nom in ("type_visite", "dps", "f1_type_etab", "f6_etat")
        },
    }


def main() -> int:
    if not XLSFORM.exists():
        print(f"XLSForm introuvable : {XLSFORM}")
        return 1
    form = Formulaire.depuis_xlsx(XLSFORM)
    rng = random.Random(GRAINE)
    DOSSIER.mkdir(parents=True, exist_ok=True)
    soumissions = [generer_soumission(form, rng, i) for i in range(1, NB_SOUMISSIONS + 1)]

    _ecrire_xlsx(DOSSIER / "export_codes.xlsx", form, soumissions, libelles=False)
    _ecrire_xlsx(DOSSIER / "export_libelles.xlsx", form, soumissions, libelles=True)
    _ecrire_csv(DOSSIER / "export_points_virgules.csv", form, soumissions,
                libelles=False, separateur=";", eclate=True)
    _ecrire_csv(DOSSIER / "export_virgules.csv", form, soumissions,
                libelles=True, separateur=",", eclate=False)
    _ecrire_csv(DOSSIER / "export_encodage_windows.csv", form, soumissions,
                libelles=True, separateur=";", eclate=False, encodage="cp1252")
    _ecrire_xml(DOSSIER / "soumissions_xml", form, soumissions)
    _ecrire_zip(DOSSIER / "soumissions_xml.zip", DOSSIER / "soumissions_xml")
    _ecrire_fichiers_limites(form, soumissions)

    attendus = _attendus(form, soumissions)
    (DOSSIER / "attendus.json").write_text(
        json.dumps(attendus, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    print(f"Soumissions générées : {attendus['soumissions']}")
    print("Types de visite :", attendus["types_visite"])
    print("DPS :", attendus["dps"])
    print("Lignes de répétition :", attendus["repetitions"])
    print(f"Dossier : {DOSSIER}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
