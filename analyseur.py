# -*- coding: utf-8 -*-
"""Analyseur KoboCollect — point d'entrée en ligne de commande.

Lit un fichier généré par KoboCollect (Excel, CSV, XML ou ZIP), le reconnaît
à l'aide du XLSForm du projet (lu en lecture seule, jamais modifié), analyse
les données et produit un rapport Word modifiable avec graphiques et
narratif.

Usage :
    python analyseur.py [export_kobo] [rapport_sortie.docx]

Sans argument, l'outil analyse l'export de test
``tests/donnees/export_codes.xlsx`` et écrit ``tests/donnees/rapport_test.docx``.
"""
from __future__ import annotations

import sys
from pathlib import Path

RACINE = Path(__file__).resolve().parent
sys.path.insert(0, str(RACINE))

from src.analyse import analyser  # noqa: E402
from src.formulaire import Formulaire  # noqa: E402
from src.import_donnees import ErreurImport, importer  # noqa: E402
from src.rapport import generer_rapport  # noqa: E402

XLSFORM_DEFAUT = (
    RACINE.parent / "XLSForm_KoboToolbox"
    / "XLSForm_Cartographie_Logistique_RDC_KoboToolbox.xlsx"
)


def main(argv: list[str]) -> int:
    if not XLSFORM_DEFAUT.exists():
        print(f"XLSForm de référence introuvable : {XLSFORM_DEFAUT}")
        return 1
    export = Path(argv[1]) if len(argv) > 1 else RACINE / "tests" / "donnees" / "export_codes.xlsx"
    sortie = Path(argv[2]) if len(argv) > 2 else RACINE / "tests" / "donnees" / "rapport_test.docx"

    form = Formulaire.depuis_xlsx(XLSFORM_DEFAUT)
    try:
        donnees = importer(export, form)
    except ErreurImport as erreur:
        print(f"Import impossible : {erreur}")
        return 1

    print(donnees.correspondance.resume())
    print(donnees.resume())
    resultat = analyser(donnees, form)
    chemin = generer_rapport(resultat, donnees, form, sortie)
    print(f"Rapport écrit : {chemin} ({chemin.stat().st_size / 1024:.0f} Ko)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
