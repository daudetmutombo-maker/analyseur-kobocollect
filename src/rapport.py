# -*- coding: utf-8 -*-
"""Génération du rapport d'analyse (document Word modifiable).

Le rapport contient un narratif automatique factuel (chaque phrase est
construite à partir des chiffres calculés), des tableaux et des graphiques.
Il peut être relu et commenté avant export PDF ou impression : aucun chiffre
n'est inventé, tout vient de :mod:`src.analyse`.
"""
from __future__ import annotations

import tempfile
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from docx import Document  # noqa: E402
from docx.shared import Inches, Pt  # noqa: E402

from .formulaire import Formulaire  # noqa: E402
from .import_donnees import DonneesImportees  # noqa: E402


# ---------------------------------------------------------------------------
# Mise en forme des nombres (français)
# ---------------------------------------------------------------------------

def _fr(valeur, decimales: int = 1) -> str:
    if valeur is None:
        return "—"
    texte = f"{float(valeur):,.{decimales}f}"
    return texte.replace(",", " ").replace(".", ",")


def _court(texte: str, largeur: int = 48) -> str:
    texte = " ".join(str(texte).split())
    return texte if len(texte) <= largeur else texte[: largeur - 1] + "…"


# ---------------------------------------------------------------------------
# Graphiques
# ---------------------------------------------------------------------------

def _graphique_repartition(lignes: list[dict], chemin: Path, titre: str) -> Path:
    """Diagramme en barres horizontales d'une répartition (effectifs)."""
    etiquettes = [_court(l["libelle"]) for l in reversed(lignes)]
    effectifs = [l["n"] for l in reversed(lignes)]
    figure, axe = plt.subplots(figsize=(8.2, max(2.2, 0.52 * len(lignes) + 1.2)))
    barres = axe.barh(etiquettes, effectifs, color="#2F5597")
    for barre, effectif in zip(barres, effectifs):
        axe.text(barre.get_width() + max(effectifs) * 0.01, barre.get_y() + barre.get_height() / 2,
                 str(effectif), va="center", fontsize=9)
    axe.set_xlabel("Nombre de fiches")
    axe.set_title(titre, fontsize=11)
    axe.set_xlim(0, max(effectifs) * 1.15)
    figure.tight_layout()
    figure.savefig(chemin, dpi=160)
    plt.close(figure)
    return chemin


def _tableau(doc: Document, entetes: list[str], lignes: list[list]) -> None:
    table = doc.add_table(rows=1, cols=len(entetes))
    table.style = "Table Grid"
    for colonne, entete in enumerate(entetes):
        cellule = table.rows[0].cells[colonne]
        cellule.text = entete
        for paragraphe in cellule.paragraphs:
            for run in paragraphe.runs:
                run.bold = True
    for ligne in lignes:
        cellules = table.add_row().cells
        for colonne, valeur in enumerate(ligne):
            cellules[colonne].text = "" if valeur is None else str(valeur)


# ---------------------------------------------------------------------------
# Rapport
# ---------------------------------------------------------------------------

def generer_rapport(resultat: dict, donnees: DonneesImportees, form: Formulaire,
                    chemin_sortie: str | Path) -> Path:
    """Écrit le rapport Word et renvoie son chemin."""
    chemin_sortie = Path(chemin_sortie)
    chemin_sortie.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    corr = donnees.correspondance
    effectif = resultat["effectif"]
    qualite = resultat["qualite"]
    indicateurs = resultat["indicateurs"]

    with tempfile.TemporaryDirectory(prefix="rapport_kobo_") as dossier_tmp:
        images = Path(dossier_tmp)

        # -- Page de titre ---------------------------------------------------
        doc.add_heading("Rapport d'analyse des données collectées (KoboCollect)", level=0)
        doc.add_paragraph(
            f"Formulaire de référence : {form.form_id} (version {form.version}). "
            f"Fichier analysé : {Path(donnees.source).name or corr.fichier or 'export Kobo'}. "
            f"L'analyse porte sur {effectif} fiche(s)."
        )
        doc.add_paragraph(
            "Méthode : l'outil lit l'export généré par KoboCollect, reconnaît chaque "
            "colonne à partir du XLSForm du projet (lu en lecture seule, jamais modifié), "
            "convertit les valeurs en codes, puis calcule les effectifs, pourcentages et "
            "indicateurs présentés ci-dessous. Aucune donnée n'est supprimée automatiquement : "
            "les anomalies sont signalées dans la section qualité."
        )

        # -- 1. Résumé de la collecte ----------------------------------------
        doc.add_heading("1. Résumé de la collecte", level=1)
        types = resultat["types_visite"]
        if types:
            premiere = types[0]
            doc.add_paragraph(
                f"Sur les {effectif} fiches analysées, la plus fréquente est "
                f"« {_court(premiere['libelle'], 60)} » avec {premiere['n']} fiche(s), "
                f"soit {_fr(premiere['pct'])} % des fiches renseignées pour ce champ. "
                f"Le fichier couvre {len(types)} type(s) de visite au total."
            )
            _tableau(
                doc,
                ["Type de visite", "Effectif", "Pourcentage"],
                [[l["libelle"], l["n"], f"{_fr(l['pct'])} %"] for l in types],
            )
            doc.add_picture(
                str(_graphique_repartition(types, images / "types.png",
                                           "Fiches par type de visite")),
                width=Inches(6.2),
            )
        else:
            doc.add_paragraph("Aucun champ « type de visite » renseigné dans le fichier.")

        # -- 2. Qualité des données -------------------------------------------
        doc.add_heading("2. Qualité des données", level=1)
        doc.add_paragraph(
            f"Champs reconnus : {len(corr.champs_trouves)} ; champs absents du fichier : "
            f"{len(corr.champs_absents) + len(corr.champs_absents_repetitions)} ; "
            f"colonnes non reconnues : {len(corr.colonnes_inconnues)}. "
            f"Identifiants uniques (_uuid) en doublon : {qualite['uuid_en_doublon']} "
            f"({qualite['doublons_uuid']} ligne(s) en trop) ; identifiants manquants : "
            f"{qualite['uuid_manquants']}."
        )
        obligatoires = [l for l in qualite["obligatoires"] if l["manquants"] > 0]
        if obligatoires:
            doc.add_paragraph(
                "Champs obligatoires restés vides alors que la question était applicable :"
            )
            _tableau(
                doc,
                ["Champ", "Libellé", "Applicable (fiches)", "Manquants"],
                [[l["champ"], l["libelle"], l["concernes"], l["manquants"]]
                 for l in obligatoires],
            )
        else:
            doc.add_paragraph(
                "Aucun champ obligatoire applicable n'est resté vide dans le fichier."
            )
        violations = [l for l in qualite["contraintes"] if l["violations"] > 0]
        if violations:
            doc.add_paragraph(
                "Valeurs contraires aux contraintes déclarées dans le formulaire :"
            )
            _tableau(
                doc,
                ["Champ", "Libellé", "Violations"],
                [[l["champ"], l["libelle"], l["violations"]] for l in violations],
            )
        non_verifiables = sum(l["non_verifiables"] for l in qualite["contraintes"])
        if non_verifiables:
            doc.add_paragraph(
                f"{non_verifiables} valeur(s) n'ont pas pu être vérifiées automatiquement "
                "(expression de contrainte trop complexe pour l'évaluateur)."
            )
        for avertissement in corr.avertissements:
            doc.add_paragraph(f"Attention : {avertissement}", style="Intense Quote")

        # -- 3. Indicateurs clés ----------------------------------------------
        doc.add_heading("3. Indicateurs clés", level=1)
        lignes_indicateurs: list[list] = []
        phrases: list[str] = []

        def _ligne_num(label: str, cle: str, unite: str = "") -> None:
            bloc = indicateurs.get(cle)
            if not bloc:
                lignes_indicateurs.append([label, "non disponible", "", ""])
                return
            lignes_indicateurs.append([
                label, bloc["n"], f"{_fr(bloc['moyenne'])} {unite}".strip(),
                f"{_fr(bloc['mediane'])} {unite}".strip(),
            ])

        _ligne_num("Coût rendu par tonne (USD)", "cout_tonne_usd", "USD")
        _ligne_num("Part du prix d'achat dans le coût rendu (%)", "part_prix_achat_pct", "%")
        _ligne_num("Jours de rupture — entrepôts (3 mois)", "jours_rupture_f3", "jours")
        _ligne_num("Jours de rupture — ESS (3 mois)", "jours_rupture_f4", "jours")
        _ligne_num("Score de conformité du stockage (entrepôts)", "score_stockage_f3")
        _ligne_num("Coût par tonne-kilomètre (USD)", "cout_tonne_km", "USD")
        _tableau(doc, ["Indicateur", "n", "Moyenne", "Médiane"], lignes_indicateurs)

        zone = indicateurs.get("zone_trajet_f4")
        if zone:
            doc.add_paragraph(
                f"Temps de trajet vers les ESS : {zone['n_plus_5h']} fiche(s) déclarent "
                f"un trajet de plus de 5 heures, soit {_fr(zone['pct_plus_5h'])} % des "
                "fiches renseignées."
            )
            _tableau(
                doc,
                ["Temps de trajet calculé", "Effectif", "Pourcentage"],
                [[l["libelle"], l["n"], f"{_fr(l['pct'])} %"] for l in zone["repartition"]],
            )
            phrases.append("zones de trajet")
        cout_tkm = indicateurs.get("cout_tonne_km")
        if cout_tkm:
            phrases.append(
                f"Le coût moyen de transport est de {_fr(cout_tkm['moyenne'])} USD par "
                f"tonne-kilomètre (n = {cout_tkm['n']})."
            )
        for phrase in phrases:
            if isinstance(phrase, str) and not phrase.startswith("zones"):
                doc.add_paragraph(phrase)

        # -- 4. Répartition par province ---------------------------------------
        doc.add_heading("4. Répartition par province (DPS)", level=1)
        provinces = resultat["dps"]
        if provinces:
            premiere = provinces[0]
            doc.add_paragraph(
                f"La province la plus représentée est « {_court(premiere['libelle'], 60)} » "
                f"avec {premiere['n']} fiche(s) ({_fr(premiere['pct'])} %). "
                f"{len(provinces)} province(s) sont couvertes."
            )
            _tableau(
                doc,
                ["Province", "Effectif", "Pourcentage"],
                [[l["libelle"], l["n"], f"{_fr(l['pct'])} %"] for l in provinces],
            )
            doc.add_picture(
                str(_graphique_repartition(provinces, images / "dps.png",
                                           "Fiches par province (DPS)")),
                width=Inches(6.2),
            )
        else:
            doc.add_paragraph("Aucune province renseignée dans le fichier.")

        # -- 5. Croisements ------------------------------------------------------
        doc.add_heading("5. Croisements", level=1)
        croisements = resultat["croisements"]

        def _table_croisee_complete(bloc, titre: str) -> None:
            doc.add_heading(titre, level=2)
            if not bloc:
                doc.add_paragraph("Données non disponibles dans ce fichier.")
                return
            entetes = [""] + [c["libelle"] for c in bloc["colonnes"]] + ["Total"]
            lignes = []
            for ligne in bloc["lignes"]:
                rangee = [ligne["libelle"]]
                for colonne in bloc["colonnes"]:
                    rangee.append(bloc["cellules"].get(f"{ligne['code']}|{colonne['code']}", 0))
                rangee.append(ligne["total"])
                lignes.append(rangee)
            totaux = ["Total"] + [c["total"] for c in bloc["colonnes"]]
            totaux.append(sum(c["total"] for c in bloc["colonnes"]))
            lignes.append(totaux)
            _tableau(doc, entetes, lignes)

        def _table_moyennes(bloc, titre: str, entete_valeur: str) -> None:
            doc.add_heading(titre, level=2)
            if not bloc or not bloc["lignes"]:
                doc.add_paragraph("Données non disponibles dans ce fichier.")
                return
            _tableau(
                doc,
                [bloc["categorie"], "n", f"Moyenne — {entete_valeur}", "Médiane"],
                [[l["libelle"], l["n"], _fr(l["moyenne"]), _fr(l["mediane"])]
                 for l in bloc["lignes"]],
            )

        _table_croisee_complete(croisements["dps_zone_trajet"],
                                "Province × temps de trajet vers les ESS")
        _table_croisee_complete(croisements["dps_etat_f6"],
                                "Province × état du tronçon")
        _table_croisee_complete(croisements["produit_voie_f7"],
                                "Produit × voie d'entrée")
        _table_moyennes(croisements["type_etab_ruptures"],
                        "Jours de rupture selon le type d'établissement",
                        "jours de rupture (3 mois)")
        _table_moyennes(croisements["moyen_tarif_f5"],
                        "Tarif facturé selon le moyen de transport",
                        "tarif facturé (USD)")
        doc.add_heading("Catégorie des entretiens qualitatifs", level=2)
        bloc_f8 = croisements.get("categorie_f8")
        if bloc_f8:
            _tableau(
                doc,
                ["Catégorie", "Effectif", "Pourcentage"],
                [[l["libelle"], l["n"], f"{_fr(l['pct'])} %"] for l in bloc_f8],
            )
        else:
            doc.add_paragraph("Aucun entretien renseigné dans ce fichier.")

        # -- Annexe : couverture des champs --------------------------------------
        doc.add_heading("Annexe — Couverture de tous les champs du formulaire", level=1)
        doc.add_paragraph(
            "Chaque champ du XLSForm de référence est repris ci-dessous : présence dans "
            "le fichier, nombre de réponses et taux de réponse. Un champ absent du fichier "
            "ou sans réponse n'est pas une erreur en soi lorsque la question n'était pas "
            "applicable (conditions « relevant » du formulaire)."
        )
        _tableau(
            doc,
            ["Champ", "Libellé", "Type", "Section", "Présent", "Réponses (n)", "Taux (%)"],
            [[c["nom"], c["libelle"], c["type"], c["section"],
              "oui" if c["present"] else "non", c["n"], _fr(c["taux"])]
             for c in resultat["champs"]],
        )

        doc.add_paragraph("— Fin du rapport —")
        doc.save(chemin_sortie)
    return chemin_sortie
