# -*- coding: utf-8 -*-
"""Lecture du XLSForm : champs, listes de choix, sections et répétitions.

Ce module est la seule porte d'entrée vers le classeur. Les autres modules
(import, qualité, analyse, rapport) ne lisent jamais l'Excel directement : ils
reçoivent un objet `Formulaire`. Ainsi un libellé ou une modalité n'est jamais
écrit en dur et le remplacement du XLSForm suffit à adapter tout l'outil.

Usage :
    from formulaire import Formulaire
    form = Formulaire.depuis_xlsx("chemin/vers/XLSForm.xlsx")
"""
from __future__ import annotations

import html
import re
import unicodedata
from collections import OrderedDict
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl

CONTENEURS = {"begin_group", "begin_repeat", "end_group", "end_repeat"}


class ErreurFormulaire(Exception):
    """Classeur absent, incomplet ou incohérent."""


def texte(valeur) -> str:
    return "" if valeur is None else str(valeur).strip()


def sans_accents(valeur: str) -> str:
    decompose = unicodedata.normalize("NFKD", valeur)
    return "".join(c for c in decompose if not unicodedata.combining(c))


def normaliser_libelle(valeur) -> str:
    """Forme comparable d'un libellé : balises retirées, casse et accents ignorés."""
    t = html.unescape(texte(valeur))
    t = re.sub(r"<[^>]+>", " ", t)
    t = t.replace("\u00a0", " ")
    t = re.sub(r"\s+", " ", t).strip().casefold()
    t = sans_accents(t)
    return re.sub(r"[«»\"'’]", "", t).strip(" .;:!?")


@dataclass
class Champ:
    nom: str
    type: str
    liste: str = ""
    libelle_fr: str = ""
    libelle_en: str = ""
    chemin: str = ""
    chemin_libelle: str = ""
    section: str = ""
    section_libelle: str = ""
    repetition: str = ""
    required: bool = False
    relevant: str = ""
    constraint: str = ""
    calculation: str = ""
    choice_filter: str = ""
    ordre: int = 0

    @property
    def est_note(self) -> bool:
        return self.type == "note"

    @property
    def est_choix_multiple(self) -> bool:
        return self.type == "select_multiple"

    @property
    def est_choix_unique(self) -> bool:
        return self.type == "select_one"


@dataclass
class Repetition:
    nom: str
    libelle: str
    chemin: str
    parent: str
    relevant: str = ""
    champs: list[str] = field(default_factory=list)


@dataclass
class Formulaire:
    titre: str
    form_id: str
    version: str
    langue_defaut: str
    langues: list[str]
    champs: list[Champ]
    listes: "OrderedDict[str, OrderedDict[str, dict]]"
    repetitions: "OrderedDict[str, Repetition]"
    ambiguites_libelles: list[str] = field(default_factory=list)

    # --- accès -------------------------------------------------------------
    @property
    def par_nom(self) -> dict[str, Champ]:
        return {c.nom: c for c in self.champs}

    @property
    def champs_exportables(self) -> list[Champ]:
        """Champs réellement présents dans un export (les notes ne le sont pas)."""
        return [c for c in self.champs if not c.est_note]

    def champ(self, nom: str) -> Champ | None:
        return self.par_nom.get(nom)

    def libelle(self, nom: str) -> str:
        c = self.champ(nom)
        return c.libelle_fr if c else nom

    def codes(self, liste: str) -> list[str]:
        return list(self.listes.get(liste, {}))

    def code_depuis_libelle(self, liste: str, libelle) -> str | None:
        cible = normaliser_libelle(libelle)
        for code, infos in self.listes.get(liste, {}).items():
            if normaliser_libelle(infos["fr"]) == cible:
                return code
        return None

    def libelle_choix(self, liste: str, code: str) -> str:
        infos = self.listes.get(liste, {}).get(code)
        return infos["fr"] if infos else code

    def sections(self) -> "OrderedDict[str, list[Champ]]":
        sections: "OrderedDict[str, list[Champ]]" = OrderedDict()
        for c in self.champs:
            sections.setdefault(c.chemin, []).append(c)
        return sections

    def choix_filtres(self, champ: Champ | str, valeurs: dict[str, str]) -> list[str]:
        """Modalités d'un select_one après application du filtre en cascade connu.

        Seul le filtre de la forme `attribut=${champ}` est interprété ; tout autre
        filtre renvoie la liste complète, sans invention.
        """
        c = self.champ(champ) if isinstance(champ, str) else champ
        if c is None or not c.liste:
            return []
        codes = self.codes(c.liste)
        filtre = (c.choice_filter or "").strip()
        m = re.fullmatch(r"([A-Za-z_][A-Za-z0-9_]*)\s*=\s*\$\{([A-Za-z_][A-Za-z0-9_]*)\}", filtre)
        if not m:
            return codes
        attribut, source = m.group(1), m.group(2)
        attendu = texte(valeurs.get(source))
        if not attendu:
            return codes
        retenus = [code for code in codes
                   if texte(self.listes[c.liste][code].get(attribut)) == attendu]
        return retenus or codes

    # --- construction ------------------------------------------------------
    @classmethod
    def depuis_xlsx(cls, chemin: str | Path) -> "Formulaire":
        chemin = Path(chemin)
        if not chemin.exists():
            raise ErreurFormulaire(f"XLSForm introuvable : {chemin}")
        try:
            wb = openpyxl.load_workbook(chemin, read_only=True, data_only=True)
        except Exception as erreur:  # classeur protégé ou corrompu
            raise ErreurFormulaire(f"Classeur illisible : {erreur}") from erreur
        try:
            survey, entetes = cls._lire_feuille(wb, "survey", ("type", "name"))
            choices, _ = cls._lire_feuille(wb, "choices", ("list_name", "name"))
            settings, _ = cls._lire_feuille(wb, "settings")
        finally:
            wb.close()

        langues = [e.split("::", 1)[1] for e in entetes if e.startswith("label::")]
        champs, repetitions = cls._construire_champs(survey)
        listes, ambiguites = cls._construire_listes(choices)
        reglage = settings[0] if settings else {}
        return cls(
            titre=texte(reglage.get("form_title")),
            form_id=texte(reglage.get("form_id")),
            version=texte(reglage.get("form_version")),
            langue_defaut=texte(reglage.get("default_language")),
            langues=langues,
            champs=champs,
            listes=listes,
            repetitions=repetitions,
            ambiguites_libelles=ambiguites,
        )

    @staticmethod
    def _lire_feuille(wb, nom: str, colonnes=()) -> tuple[list[dict], list[str]]:
        if nom not in wb.sheetnames:
            raise ErreurFormulaire(f"Feuille « {nom} » absente du classeur.")
        lignes = list(wb[nom].iter_rows(values_only=True))
        if not lignes:
            raise ErreurFormulaire(f"Feuille « {nom} » vide.")
        entetes = [str(c).strip() if c is not None else "" for c in lignes[0]]
        index = {c: i for i, c in enumerate(entetes) if c}
        absentes = [c for c in colonnes if c not in index]
        if absentes:
            raise ErreurFormulaire(f"Colonne(s) absente(s) dans « {nom} » : " + ", ".join(absentes))
        resultat = []
        for brut in lignes[1:]:
            if not any(v is not None and str(v).strip() for v in brut):
                continue
            resultat.append({c: (brut[i] if i < len(brut) else None) for c, i in index.items()})
        return resultat, entetes

    @staticmethod
    def _construire_champs(survey: list[dict]) -> tuple[list[Champ], "OrderedDict[str, Repetition]"]:
        champs: list[Champ] = []
        repetitions: "OrderedDict[str, Repetition]" = OrderedDict()
        pile: list[tuple[str, str, str]] = []
        for ordre, ligne in enumerate(survey, start=1):
            morceaux = texte(ligne.get("type")).split()
            base = morceaux[0] if morceaux else ""
            liste = morceaux[1] if len(morceaux) > 1 else ""
            nom = texte(ligne.get("name"))
            libelle = texte(ligne.get("label::Français (fr)")) or texte(ligne.get("label"))
            if base in ("begin_group", "begin_repeat"):
                pile.append((nom, libelle, base))
                if base == "begin_repeat":
                    parent = pile[-2][0] if len(pile) > 1 else ""
                    repetitions[nom] = Repetition(
                        nom=nom,
                        libelle=libelle,
                        chemin=" → ".join(p[0] for p in pile),
                        parent=parent,
                        relevant=texte(ligne.get("relevant")),
                    )
                continue
            if base in ("end_group", "end_repeat"):
                if pile:
                    pile.pop()
                continue
            if not nom:
                continue
            repetitions_ouvertes = [p[0] for p in pile if p[2] == "begin_repeat"]
            chemin = " → ".join(p[0] for p in pile) if pile else "En-tête (commun à toutes les fiches)"
            chemin_libelle = " / ".join(p[1] or p[0] for p in pile) if pile else "En-tête"
            champ = Champ(
                nom=nom,
                type=base,
                liste=liste,
                libelle_fr=libelle,
                libelle_en=texte(ligne.get("label::English (en)")),
                chemin=chemin,
                chemin_libelle=chemin_libelle,
                section=pile[-1][0] if pile else "",
                section_libelle=(pile[-1][1] or pile[-1][0]) if pile else "",
                repetition=repetitions_ouvertes[-1] if repetitions_ouvertes else "",
                required=texte(ligne.get("required")).lower() in ("yes", "true", "1"),
                relevant=texte(ligne.get("relevant")),
                constraint=texte(ligne.get("constraint")),
                calculation=texte(ligne.get("calculation")),
                choice_filter=texte(ligne.get("choice_filter")),
                ordre=ordre,
            )
            champs.append(champ)
            if champ.repetition and champ.repetition in repetitions:
                repetitions[champ.repetition].champs.append(nom)
        return champs, repetitions

    @staticmethod
    def _construire_listes(choices: list[dict]) -> tuple["OrderedDict[str, OrderedDict[str, dict]]", list[str]]:
        listes: "OrderedDict[str, OrderedDict[str, dict]]" = OrderedDict()
        ambiguites: list[str] = []
        vus: dict[str, dict[str, str]] = {}
        for ligne in choices:
            nom_liste = texte(ligne.get("list_name"))
            code = texte(ligne.get("name"))
            if not nom_liste or not code:
                continue
            libelle_fr = texte(ligne.get("label::Français (fr)")) or texte(ligne.get("label"))
            listes.setdefault(nom_liste, OrderedDict())[code] = {
                "fr": libelle_fr,
                "en": texte(ligne.get("label::English (en)")),
                "dps": texte(ligne.get("dps")),
            }
            cle = normaliser_libelle(libelle_fr)
            if cle:
                vus.setdefault(nom_liste, {})
                if cle in vus[nom_liste] and vus[nom_liste][cle] != code:
                    ambiguites.append(
                        f"{nom_liste} : « {libelle_fr} » désigne {vus[nom_liste][cle]} et {code}"
                    )
                else:
                    vus[nom_liste][cle] = code
        return listes, ambiguites
