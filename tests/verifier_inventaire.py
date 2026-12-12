# -*- coding: utf-8 -*-
"""Controle independant de INVENTAIRE.md par rapport au XLSForm.

Le test ne modifie rien : il relit le classeur et verifie que l'inventaire
genere reprend chaque champ et chaque modalite, sans doublon ni oubli.

Usage :
  python Analyseur_KoboCollect/tests/verifier_inventaire.py

Code de sortie : 0 si tout est conforme, 1 sinon.
"""
from __future__ import annotations

import re
import sys
from collections import Counter
from pathlib import Path

import openpyxl

RACINE = Path(__file__).resolve().parents[2]
XLSFORM = RACINE / "XLSForm_KoboToolbox" / "XLSForm_Cartographie_Logistique_RDC_KoboToolbox.xlsx"
INVENTAIRE = RACINE / "Analyseur_KoboCollect" / "INVENTAIRE.md"
SRC = RACINE / "Analyseur_KoboCollect" / "src"

sys.path.insert(0, str(SRC))
import inventaire_xlsform as inv  # noqa: E402


def lignes_feuille(wb, nom):
    brut = list(wb[nom].iter_rows(values_only=True))
    entetes = [str(c).strip() if c is not None else "" for c in brut[0]]
    index = {c: i for i, c in enumerate(entetes) if c}
    return index, [r for r in brut[1:] if any(v is not None and str(v).strip() for v in r)]


def champs_du_classeur(wb):
    index, lignes = lignes_feuille(wb, "survey")
    return [str(r[index["name"]]).strip() for r in lignes
            if str(r[index["type"]] or "").strip().split()[0] not in inv.CONTENEURS
            and str(r[index["name"]] or "").strip()]


def modalites_du_classeur(wb):
    index, lignes = lignes_feuille(wb, "choices")
    return [str(r[index["list_name"]] or "").strip() for r in lignes]


def verifier_contenu(erreurs):
    texte = INVENTAIRE.read_text(encoding="utf-8")
    section1 = texte[texte.index("## 1."):texte.index("## 2.")]
    section3 = texte[texte.index("## 3."):texte.index("## 4.")]
    section5 = texte[texte.index("## 5."):texte.index("## 6.")]

    wb = openpyxl.load_workbook(XLSFORM, read_only=True, data_only=True)
    champs = champs_du_classeur(wb)
    listes = modalites_du_classeur(wb)

    noms_md = re.findall(r"^\| `([A-Za-z_][A-Za-z0-9_]*)` \|", section3, re.M)
    attendus = set(champs)
    presents = set(noms_md)

    if len(champs) != len(attendus):
        erreurs.append("Le classeur contient des noms de champ dupliques.")
    if presents != attendus:
        manquants = sorted(attendus - presents)
        en_trop = sorted(presents - attendus)
        if manquants:
            erreurs.append(f"Champs absents de la section 3 ({len(manquants)}) : {', '.join(manquants[:10])}")
        if en_trop:
            erreurs.append(f"Champs cites dans la section 3 mais absents du classeur ({len(en_trop)}) : "
                           f"{', '.join(en_trop[:10])}")
    doubles = [n for n, k in Counter(noms_md).items() if k > 1]
    if doubles:
        erreurs.append(f"Champs ecrits plusieurs fois dans la section 3 : {', '.join(doubles[:10])}")

    lignes_choix = [l for l in section5.splitlines() if re.match(r"^\| `[^`]+` \| .* \| .* \|", l)]
    if len(lignes_choix) != len(listes):
        erreurs.append(f"Modalites : {len(lignes_choix)} lignes dans l'inventaire pour "
                       f"{len(listes)} modalites dans le classeur.")

    comptes_md = {nom: int(n) for nom, n in
                  re.findall(r"^### `([^`]+)` — (\d+) modalités$", section5, re.M)}
    comptes_reels = Counter(listes)
    if set(comptes_md) != set(comptes_reels):
        erreurs.append("Les listes de choix de l'inventaire ne correspondent pas au classeur.")
    for nom, nombre in comptes_reels.items():
        if comptes_md.get(nom) != nombre:
            erreurs.append(f"Liste `{nom}` : {comptes_md.get(nom)} annoncee(s), {nombre} reelle(s).")

    annonce = re.search(r"^\| Listes de choix / modalités \| (\d+) / (\d+) \|$", texte, re.M)
    if annonce and (int(annonce.group(1)) != len(comptes_reels)
                    or int(annonce.group(2)) != len(listes)):
        erreurs.append("La synthese annonce un nombre de listes ou de modalites different du classeur.")

    types_md = {t: int(n) for t, n in re.findall(r"^\| `([a-zA-Z_]+)` \| (\d+) \| [^|]+ \|$", section1, re.M)}
    if sum(types_md.values()) != len(champs):
        erreurs.append(f"La repartition par type totalise {sum(types_md.values())} champs au lieu de {len(champs)}.")

    total = re.search(r"^\| \*\*Total des champs\*\* \| \*\*(\d+)\*\* \|", texte, re.M)
    if total and int(total.group(1)) != len(champs):
        erreurs.append(f"La section 8 annonce {total.group(1)} champs au lieu de {len(champs)}.")

    pii_md = set(re.findall(r"^\| `([A-Za-z_][A-Za-z0-9_]*)` \| [^|]+ \| Donnée personnelle \|$", texte, re.M))
    pii_reel = {c for c in champs if inv.PII.search(c)}
    if pii_md != pii_reel:
        erreurs.append(f"Donnees personnelles : {sorted(pii_reel - pii_md)} non listees, "
                       f"{sorted(pii_md - pii_reel)} en trop.")
    return len(champs), len(comptes_reels), len(listes)


def verifier_erreurs(erreurs):
    """Le generateur doit refuser un classeur incomplet avec un message clair."""
    from openpyxl import Workbook

    wb = Workbook()
    wb.active.title = "survey"
    wb["survey"].append(["type", "name"])
    for nom, attendu in (("choices", "list_name"), ("settings", "settings")):
        try:
            inv.lire_feuille(wb, nom)
        except ValueError as erreur:
            if "absente" not in str(erreur):
                erreurs.append(f"Feuille « {nom} » absente : message inattendu ({erreur}).")
        else:
            erreurs.append(f"Feuille « {nom} » absente : aucune erreur levee.")

    wb.create_sheet("choices")
    wb["choices"].append(["name"])
    wb.create_sheet("settings")
    wb["settings"].append(["form_title"])
    try:
        inv.lire_feuille(wb, "choices", ("list_name", "name"))
    except ValueError as erreur:
        if "list_name" not in str(erreur):
            erreurs.append(f"Colonne obligatoire absente : message inattendu ({erreur}).")
    else:
        erreurs.append("Colonne « list_name » absente : aucune erreur levee.")

    vide = Workbook()
    try:
        inv.lire_feuille(vide, "Sheet")
    except ValueError as erreur:
        if "vide" not in str(erreur):
            erreurs.append(f"Feuille vide : message inattendu ({erreur}).")
    else:
        erreurs.append("Feuille vide : aucune erreur levee.")


def main():
    if not XLSFORM.exists():
        print(f"XLSForm introuvable : {XLSFORM}")
        return 2
    if not INVENTAIRE.exists():
        print(f"Inventaire introuvable : {INVENTAIRE}")
        return 2

    erreurs = []
    n_champs, n_listes, n_modalites = verifier_contenu(erreurs)
    verifier_erreurs(erreurs)

    if erreurs:
        print(f"ECHEC : {len(erreurs)} anomalie(s).")
        for e in erreurs:
            print(f"  - {e}")
        return 1

    print(f"OK : {n_champs} champs, {n_listes} listes et {n_modalites} modalites verifies, aucun ecart.")
    print("OK : un classeur incomplet est refuse avec un message clair.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
