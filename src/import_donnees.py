# -*- coding: utf-8 -*-
"""Import des exports KoboCollect et contrôle de correspondance avec le XLSForm.

Formats reconnus
----------------
- export KoboToolbox ``.xlsx`` : première feuille = soumissions principales,
  une feuille par groupe répété, reliée par ``_parent_index`` ↔ ``_index`` ;
- export ``.csv`` : séparateur ``;`` (Kobo) ou ``,``, encodage UTF-8 avec ou
  sans BOM, repli Windows-1252 ; les groupes répétés n'y figurent pas (limite
  de Kobo) ;
- soumissions KoboCollect ``.xml`` : fichier seul, dossier ou ``.zip`` ;
- valeurs avec codes ou avec libellés, en-têtes avec ou sans noms de groupes,
  une colonne ou plusieurs colonnes par choix multiple.

Rien n'est modifié dans les fichiers lus. Aucun libellé n'est écrit en dur :
tout vient de l'objet :class:`src.formulaire.Formulaire`.

Usage :
    from src.formulaire import Formulaire
    from src.import_donnees import importer
    form = Formulaire.depuis_xlsx("XLSForm.xlsx")
    donnees = importer("export.xlsx", form)
    print(donnees.correspondance.resume())
"""
from __future__ import annotations

import csv
import io
import math
import re
import tempfile
import zipfile
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from xml.etree import ElementTree

import pandas as pd

from .formulaire import Champ, Formulaire, sans_accents, texte

# Colonnes produites par Kobo, l'application ou le matériel.
CHAMPS_TECHNIQUES = {
    "_id", "_index", "_parent_index", "_uuid", "_submission_time",
    "_submission__uuid", "_validation_status", "_validation_status_timestamp",
    "_submitted_by", "_tags", "_notes", "_status", "_geolocation",
    "_attachments", "_xform_id_string", "_bamboo_dataset_id",
    "__version__", "formhub/uuid", "meta/instanceid", "meta/instancename",
    "meta/deprecatedid", "start", "end", "today", "deviceid", "username",
    "phonenumber", "simserial", "subscriberid", "audit", "caseid",
    "instanceid", "instancename", "deprecatedid", "submitted_by",
}

SUFFIXES_GPS = {
    "latitude": "latitude", "lat": "latitude",
    "longitude": "longitude", "lon": "longitude", "long": "longitude",
    "lng": "longitude",
    "altitude": "altitude", "alt": "altitude",
    "precision": "precision", "précision": "precision", "accuracy": "precision",
}

SEPARATEURS = ("/", "\\", " - ", " – ", " — ", "|", ">", "_")


class ErreurImport(Exception):
    """Fichier absent, vide, illisible ou sans rapport avec le formulaire."""


def _cle(valeur) -> str:
    """Forme comparable d'un nom technique : minuscules, sans accent ni espace."""
    return re.sub(r"\s+", " ", sans_accents(texte(valeur)).casefold()).strip()


def _norm(valeur) -> str:
    """Forme comparable d'un libellé (réutilise la normalisation du formulaire)."""
    from .formulaire import normaliser_libelle
    return normaliser_libelle(valeur)


def _vide(valeur) -> bool:
    if valeur is None:
        return True
    if isinstance(valeur, float) and math.isnan(valeur):
        return True
    return texte(valeur) == ""


def _cellule(valeur) -> str:
    """Écrit une cellule en texte propre, sans perdre la valeur d'origine."""
    if _vide(valeur):
        return ""
    if isinstance(valeur, datetime):
        return valeur.strftime("%Y-%m-%d %H:%M:%S") if (valeur.hour or valeur.minute or valeur.second) else valeur.strftime("%Y-%m-%d")
    if isinstance(valeur, date):
        return valeur.isoformat()
    if isinstance(valeur, bool):
        return "1" if valeur else "0"
    if isinstance(valeur, float) and valeur.is_integer():
        return str(int(valeur))
    return str(valeur).replace("\u00a0", " ").strip()


# ---------------------------------------------------------------------------
# Correspondance entre colonnes de l'export et champs du formulaire
# ---------------------------------------------------------------------------

@dataclass
class Correspondance:
    """Ce que l'import a reconnu, et ce qui pose question."""

    fichier: str = ""
    format: str = ""
    champs_trouves: list[str] = field(default_factory=list)
    champs_absents: list[str] = field(default_factory=list)
    champs_absents_repetitions: list[str] = field(default_factory=list)
    colonnes_inconnues: list[str] = field(default_factory=list)
    colonnes_techniques: list[str] = field(default_factory=list)
    colonnes_ambigues: list[str] = field(default_factory=list)
    doublons: dict[str, list[str]] = field(default_factory=dict)
    versions: list[str] = field(default_factory=list)
    version_reference: str = ""
    format_valeurs: str = "sans objet"
    choix_multiples: dict[str, str] = field(default_factory=dict)
    valeurs_non_reconnues: dict[str, Counter] = field(default_factory=dict)
    valeurs_ambigues: dict[str, Counter] = field(default_factory=dict)
    avertissements: list[str] = field(default_factory=list)
    repetitions: dict[str, int] = field(default_factory=dict)

    def resume(self, largeur: int = 12) -> str:
        """Texte court, prêt à afficher dans l'interface."""
        lignes = []
        if self.fichier:
            lignes.append(f"Fichier : {self.fichier} ({self.format})")
        lignes.append(
            f"Champs reconnus : {len(self.champs_trouves)} ; absents : "
            f"{len(self.champs_absents) + len(self.champs_absents_repetitions)} ; "
            f"colonnes inconnues : {len(self.colonnes_inconnues)}"
        )
        if self.format_valeurs != "sans objet":
            lignes.append(f"Format des valeurs : {self.format_valeurs}.")
        if self.versions:
            lignes.append(f"Version(s) du formulaire dans l'export : {', '.join(self.versions)}.")
        if self.version_reference and any(v != self.version_reference for v in self.versions):
            lignes.append(
                f"Formulaire de référence : {self.version_reference} — "
                "vérifier les champs modifiés entre les versions."
            )
        if self.repetitions:
            lignes.append(
                "Groupes répétés : " + ", ".join(f"{k} ({v} ligne(s))" for k, v in self.repetitions.items())
            )
        for libelle, valeurs in (
            ("Champs absents", self.champs_absents),
            ("Champs de répétition absents", self.champs_absents_repetitions),
            ("Colonnes inconnues", self.colonnes_inconnues),
            ("Colonnes ambiguës", self.colonnes_ambigues),
        ):
            if valeurs:
                liste = ", ".join(valeurs[:largeur])
                suite = f" (+{len(valeurs) - largeur})" if len(valeurs) > largeur else ""
                lignes.append(f"{libelle} : {liste}{suite}")
        for message in self.avertissements:
            lignes.append(f"Attention : {message}")
        return "\n".join(lignes)


@dataclass
class DonneesImportees:
    principale: pd.DataFrame
    repetitions: dict[str, pd.DataFrame] = field(default_factory=dict)
    correspondance: Correspondance = field(default_factory=Correspondance)
    source: str = ""
    format: str = ""

    def resume(self) -> str:
        parties = [f"{len(self.principale)} soumission(s)"]
        if self.repetitions:
            parties.append(
                ", ".join(f"{nom} : {len(table)} ligne(s)" for nom, table in self.repetitions.items())
            )
        return " ; ".join(parties)


class _IndexColonnes:
    """Index de reconnaissance des en-têtes, construit uniquement depuis le formulaire."""

    def __init__(self, form: Formulaire):
        self.form = form
        self.par_nom: dict[str, str] = {}
        self.par_libelle: dict[str, list[str]] = defaultdict(list)
        self.par_chemin: dict[str, list[str]] = defaultdict(list)
        self.sections: dict[str, str] = {}
        self.multi: list[tuple[str, str]] = []          # (libellé/nom, nom du champ)
        self.multi_choix: dict[str, dict[str, str]] = {}  # champ -> libellé choix normalisé -> code
        self.gps: dict[str, list[str]] = {}

        for champ in form.champs_exportables:
            nom = champ.nom
            self.par_nom[_cle(nom)] = nom
            for libelle in (champ.libelle_fr, champ.libelle_en):
                if libelle:
                    self.par_libelle[_norm(libelle)].append(nom)
            if champ.section:
                self.sections[_norm(champ.section)] = champ.section
                if champ.section_libelle:
                    self.sections[_norm(champ.section_libelle)] = champ.section
            # Toutes les combinaisons plausibles de chemin : noms ou libellés,
            # avec « / » comme séparateur (option « inclure les groupes »).
            groupes_noms = champ.chemin.split(" → ") if champ.chemin and not champ.chemin.startswith("En-tête") else []
            groupes_libelles = champ.chemin_libelle.split(" / ") if champ.chemin_libelle and champ.chemin_libelle != "En-tête" else []
            for groupes in (groupes_noms, groupes_libelles):
                if not groupes:
                    continue
                for etiquette in (nom, champ.libelle_fr):
                    if etiquette:
                        self.par_chemin[_norm(" / ".join(groupes + [etiquette]))].append(nom)
            if champ.est_choix_multiple and champ.liste:
                self.multi.append((champ.libelle_fr, nom))
                self.multi.append((nom, nom))
                libelles = {}
                for code, infos in form.listes.get(champ.liste, {}).items():
                    for libelle in (infos.get("fr"), infos.get("en")):
                        if libelle:
                            libelles[_norm(libelle)] = code
                self.multi_choix[nom] = libelles
            if champ.type == "geopoint":
                self.gps[nom] = [nom, champ.libelle_fr]
        self.multi.sort(key=lambda x: len(_norm(x[0])), reverse=True)

    def resoudre(self, entete) -> tuple[str, str | None, str | None, str]:
        """Renvoie (genre, champ, détail, message).

        genre : champ, multi_enfant, gps, technique, ambigu, inconnu.
        """
        brut = _cellule(entete)
        if not brut:
            return "inconnu", None, None, ""
        cle = _cle(brut)
        if cle in self.par_nom:
            return "champ", self.par_nom[cle], None, ""
        norm = _norm(brut)
        if norm in self.par_chemin:
            candidats = self.par_chemin[norm]
            if len(candidats) == 1:
                return "champ", candidats[0], None, ""
        libelles = self.par_libelle.get(norm, [])
        if len(libelles) == 1:
            return "champ", libelles[0], None, ""

        # Chemin « groupe / question » avec un séparateur quelconque.
        segments = [s for s in re.split(r"\s*/\s*", brut) if s]
        if len(segments) > 1:
            derniere, avant = segments[-1], segments[:-1]
            candidats = self.par_libelle.get(_norm(derniere), [])
            if candidats:
                retenus = self._filtrer_par_section(candidats, avant)
                if len(retenus) == 1:
                    return "champ", retenus[0], None, ""
            if _cle(derniere) in self.par_nom:
                nom = self.par_nom[_cle(derniere)]
                section = self.sections.get(_norm(" / ".join(avant)))
                if not section or self.form.champ(nom) and self.form.champ(nom).section == section:
                    return "champ", nom, None, ""

        # En-tête terminé par un libellé connu (séparateur variable).
        candidats = self._par_suffixe(norm)
        if candidats:
            retenus = self._filtrer_par_section(candidats, [brut[: brut.rfind(segments[-1])].strip(" /-–—:.")] if segments else [])
            if len(retenus) != 1:
                retenus = candidats
            if len(retenus) == 1:
                return "champ", retenus[0], None, ""

        # Colonne enfant d'un choix multiple : « libellé de la question/choix ».
        for etiquette, nom in self.multi:
            prefixe = _norm(etiquette)
            if not prefixe:
                continue
            if norm.startswith(prefixe + "/") or norm.startswith(prefixe + " - "):
                reste = norm[len(prefixe):].lstrip(" /-–—")
                code = self.multi_choix.get(nom, {}).get(reste)
                if code:
                    return "multi_enfant", nom, code, ""
                # Le reste peut être le code lui-même.
                if reste in self.form.codes(self.form.champ(nom).liste):
                    return "multi_enfant", nom, reste, ""
                return "inconnu", None, None, f"choix non reconnu « {brut} »"

        # Colonne GPS : latitude, longitude, altitude, précision.
        for nom, etiquettes in self.gps.items():
            for etiquette in etiquettes:
                base = _norm(etiquette)
                if not base:
                    continue
                for suffixe, partie in SUFFIXES_GPS.items():
                    for separateur in ("/", " - ", "_", " "):
                        if norm == base + separateur + _norm(suffixe) or cle == _cle(nom + "_" + suffixe):
                            return "gps", nom, partie, ""
                if cle.startswith(_cle(nom) + "_"):
                    reste = cle[len(_cle(nom)) + 1:]
                    if reste in SUFFIXES_GPS:
                        return "gps", nom, SUFFIXES_GPS[reste], ""

        if cle in CHAMPS_TECHNIQUES or cle.split("/")[-1] in CHAMPS_TECHNIQUES:
            return "technique", None, None, ""
        if re.fullmatch(r"_?index|_?parent_?index", cle):
            return "technique", None, None, ""
        return "inconnu", None, None, ""

    def _filtrer_par_section(self, candidats: list[str], morceaux: list[str]) -> list[str]:
        if not morceaux:
            return candidats
        prefixe = _norm(" / ".join(morceaux))
        sections = set()
        for morceau in morceaux:
            section = self.sections.get(_norm(morceau))
            if section:
                sections.add(section)
        if not sections:
            # Chercher une section dont le nom ou le libellé est contenu dans le préfixe.
            for etiquette, section in self.sections.items():
                if etiquette and etiquette in prefixe:
                    sections.add(section)
        if not sections:
            return candidats
        return [nom for nom in candidats
                if self.form.champ(nom) and self.form.champ(nom).section in sections]

    def _par_suffixe(self, norm: str) -> list[str]:
        trouves: list[str] = []
        for etiquette, noms in self.par_libelle.items():
            if etiquette and norm.endswith(etiquette):
                prefixe = norm[: -len(etiquette)].rstrip(" /-–—:.")
                if prefixe or len(noms) == 1:
                    trouves.extend(noms)
        return list(dict.fromkeys(trouves))


# ---------------------------------------------------------------------------
# Lecture des fichiers
# ---------------------------------------------------------------------------

def importer(chemin: str | Path, form: Formulaire) -> DonneesImportees:
    """Lit un export Kobo et renvoie les données reliées au formulaire."""
    chemin = Path(chemin)
    if not chemin.exists():
        raise ErreurImport(f"Fichier ou dossier introuvable : {chemin}")
    if chemin.is_dir():
        return _importer_xml(chemin, form)
    suffixe = chemin.suffix.lower()
    if suffixe in (".xlsx", ".xlsm"):
        return _importer_xlsx(chemin, form)
    if suffixe in (".csv", ".txt"):
        return _importer_csv(chemin, form)
    if suffixe == ".xml":
        return _importer_xml([chemin], form)
    if suffixe == ".zip":
        return _importer_zip(chemin, form)
    raise ErreurImport(
        f"Format non reconnu « {suffixe or chemin.name} ». "
        "Formats acceptés : .xlsx, .csv, .xml, .zip."
    )


def _verifier_taille(chemin: Path, maximum: int = 80 * 1024 * 1024):
    taille = chemin.stat().st_size
    if taille == 0:
        raise ErreurImport(f"Fichier vide : {chemin.name}")
    if taille > maximum:
        raise ErreurImport(
            f"Fichier trop volumineux ({taille / 1024 / 1024:.1f} Mo) : {chemin.name}"
        )


def _importer_zip(chemin: Path, form: Formulaire) -> DonneesImportees:
    _verifier_taille(chemin)
    try:
        with zipfile.ZipFile(chemin) as archive:
            noms = [n for n in archive.namelist() if not n.endswith("/")]
            if not noms:
                raise ErreurImport(f"Archive vide : {chemin.name}")
            xml = [n for n in noms if n.lower().endswith(".xml")]
            tableurs = [n for n in noms if n.lower().endswith((".xlsx", ".csv"))]
            with tempfile.TemporaryDirectory(prefix="kobo_import_") as dossier:
                if xml and not tableurs:
                    for nom in xml:
                        # Éviter toute traversée de chemin dans l'archive.
                        propre = Path(nom).name
                        (Path(dossier) / propre).write_bytes(archive.read(nom))
                    return _importer_xml(Path(dossier), form, source=chemin.name)
                if len(tableurs) == 1:
                    nom = tableurs[0]
                    propre = Path(nom).name
                    cible = Path(dossier) / propre
                    cible.write_bytes(archive.read(nom))
                    resultat = importer(cible, form)
                    resultat.source = f"{chemin.name} → {propre}"
                    return resultat
                if tableurs:
                    raise ErreurImport(
                        "L'archive contient plusieurs tableurs ; extrayez celui à analyser."
                    )
                raise ErreurImport("Aucun fichier .xml, .xlsx ou .csv dans l'archive.")
    except zipfile.BadZipFile as erreur:
        raise ErreurImport(f"Archive ZIP illisible : {erreur}") from erreur


def _importer_xlsx(chemin: Path, form: Formulaire) -> DonneesImportees:
    _verifier_taille(chemin)
    try:
        feuilles = pd.read_excel(
            chemin, sheet_name=None, header=0, dtype=str,
            keep_default_na=False, na_filter=False,
        )
    except Exception as erreur:
        raise ErreurImport(f"Classeur illisible : {chemin.name} — {erreur}") from erreur
    if not feuilles:
        raise ErreurImport(f"Classeur sans feuille : {chemin.name}")
    noms = list(feuilles)
    principale_nom = noms[0]
    principale_brute = feuilles[principale_nom]
    if principale_brute.empty and len(principale_brute.columns) <= 1:
        raise ErreurImport(f"Feuille principale vide : {principale_nom}")

    corr = Correspondance(fichier=chemin.name, format="Excel (.xlsx)",
                          version_reference=form.version)
    principale, index = _construire_table(principale_brute, form, corr, principale=True)
    repetitions: dict[str, pd.DataFrame] = {}
    feuilles_utilisees = {principale_nom}

    for nom_repetition in form.repetitions:
        feuille = _trouver_feuille_repetition(noms, nom_repetition, feuilles_utilisees)
        if feuille is None:
            continue
        feuilles_utilisees.add(feuille)
        table, _ = _construire_table(feuilles[feuille], form, corr, principale=False,
                                     repetition=nom_repetition)
        table = _relier_repetition(table, principale, index, corr, nom_repetition)
        if table is not None and len(table):
            repetitions[nom_repetition] = table
    corr.repetitions = {nom: len(table) for nom, table in repetitions.items()}
    # Recalculer les absents maintenant que les répétitions sont lues :
    # le premier calcul (table principale seule) les déclarait absents à tort.
    _verifier_absents(form, corr)

    if len(noms) > len(feuilles_utilisees):
        for nom in noms:
            if nom not in feuilles_utilisees:
                corr.avertissements.append(
                    f"Feuille « {nom} » non utilisée : elle ne correspond à aucun groupe répété du formulaire."
                )
    return DonneesImportees(principale, repetitions, corr, source=str(chemin), format="xlsx")


def _trouver_feuille_repetition(noms: list[str], repetition: str, utilisees: set[str]) -> str | None:
    cible = _cle(repetition)
    for nom in noms:
        if nom in utilisees:
            continue
        cle = _cle(nom)
        if cle == cible or cle.endswith("-" + cible) or cle.endswith("_" + cible):
            return nom
    for nom in noms:
        if nom not in utilisees and cible in _cle(nom):
            return nom
    return None


def _construire_table(
    brute: pd.DataFrame,
    form: Formulaire,
    corr: Correspondance,
    principale: bool,
    repetition: str = "",
) -> tuple[pd.DataFrame, pd.Series]:
    """Convertit une feuille ou un CSV en tableau aux noms de champs du formulaire."""
    entetes = [str(c) for c in brute.columns]
    index_colonnes = _IndexColonnes(form)
    resolutions: dict[str, tuple[str, str | None, str | None, str]] = {}
    for entete in entetes:
        resolutions[entete] = index_colonnes.resoudre(entete)

    techniques = {h: r for h, r in resolutions.items() if r[0] == "technique"}
    valeurs_techniques = {}
    for entete in techniques:
        valeurs_techniques[entete] = [_cellule(v) for v in brute[entete].tolist()]

    if principale:
        _index = _extraire_index(valeurs_techniques, len(brute))
    else:
        _index = pd.Series([str(i) for i in range(len(brute))])

    index = _index
    donnees: dict[str, list[str]] = {}
    ordre: list[str] = []
    multi_enfants: dict[str, dict[str, str]] = defaultdict(dict)
    gps_parts: dict[str, dict[str, str]] = defaultdict(dict)
    multi_simple: dict[str, str] = {}
    doublons: dict[str, list[str]] = defaultdict(list)

    for entete in entetes:
        genre, champ, detail, message = resolutions[entete]
        if genre == "champ" and champ:
            if champ in donnees:
                doublons[champ].append(entete)
                continue
            if not _champ_attendu(form, champ, repetition, principale):
                continue
            donnees[champ] = [_cellule(v) for v in brute[entete].tolist()]
            ordre.append(champ)
        elif genre == "multi_enfant" and champ and detail:
            multi_enfants[champ][entete] = detail
        elif genre == "gps" and champ and detail:
            gps_parts[champ][detail] = entete
        elif genre == "ambigu":
            corr.colonnes_ambigues.append(f"{entete} — {message}")
        elif genre == "inconnu":
            corr.colonnes_inconnues.append(entete)

    # Choix multiples : colonne unique, colonnes séparées, ou les deux.
    for champ in list(donnees):
        c = form.champ(champ)
        if c is None or not c.est_choix_multiple:
            continue
        multi_simple[champ] = (
            "colonne unique et colonnes séparées"
            if champ in multi_enfants else "colonne unique"
        )
    for champ in multi_enfants:
        multi_simple.setdefault(champ, "colonnes séparées")

    # GPS : reconstituer le point à partir des colonnes latitude/longitude.
    for champ, parties in gps_parts.items():
        if "latitude" in parties and "longitude" in parties:
            latitudes = [_cellule(v) for v in brute[parties["latitude"]].tolist()]
            longitudes = [_cellule(v) for v in brute[parties["longitude"]].tolist()]
            altitudes = (parties.get("altitude") and [_cellule(v) for v in brute[parties["altitude"]].tolist()]) or [""] * len(brute)
            precisions = (parties.get("precision") and [_cellule(v) for v in brute[parties["precision"]].tolist()]) or [""] * len(brute)
            combinees = []
            for lat, lon, alt, prec in zip(latitudes, longitudes, altitudes, precisions):
                if lat and lon:
                    combinees.append(" ".join(x for x in (lat, lon, alt, prec) if x))
                else:
                    combinees.append("")
            if champ in donnees and any(donnees[champ]):
                # La colonne combinée existe déjà : elle fait foi.
                continue
            donnees[champ] = combinees
            if champ not in ordre:
                ordre.append(champ)

    # Appliquer la conversion des valeurs (codes/libellés, nombres, dates…).
    contexte: dict[str, list[str]] = {nom: list(valeurs) for nom, valeurs in donnees.items()}
    for nom in list(donnees):
        c = form.champ(nom)
        if c is None:
            continue
        donnees[nom] = _normaliser_champ(c, donnees[nom], contexte, form, corr)

    # Colonnes enfant d'un choix multiple absentes du tableau simple.
    for champ, enfants in multi_enfants.items():
        if champ in donnees and any(donnees[champ]):
            continue
        codes = []
        for i in range(len(brute)):
            retenus = []
            for entete, code in enfants.items():
                valeur = _cellule(brute[entete].iloc[i]).lower()
                if valeur in ("1", "1.0", "true", "oui", "x"):
                    retenus.append(code)
            codes.append(" ".join(retenus))
        donnees[champ] = codes
        if champ not in ordre:
            ordre.append(champ)

    # Conserver les colonnes techniques utiles.
    for entete, valeurs in valeurs_techniques.items():
        cle = _cle(entete)
        nom = None
        for candidat in ("_index", "_parent_index", "_uuid", "_submission_time",
                         "__version__", "start", "end", "today", "deviceid",
                         "username", "audit", "_validation_status"):
            if cle == _cle(candidat) or cle.endswith("/" + _cle(candidat)):
                nom = candidat
                break
        if nom and nom not in donnees:
            donnees[nom] = valeurs
            ordre.append(nom)

    if "_index" not in donnees:
        donnees["_index"] = [str(i) for i in range(len(brute))]
        ordre.append("_index")
    if principale and "_uuid" in donnees:
        donnees["_uuid"] = [_uuid_propre(v) for v in donnees["_uuid"]]

    resultat = pd.DataFrame(donnees, index=range(len(brute)))
    resultat = resultat[[c for c in ordre if c in resultat.columns]]

    # Champs trouvés / absents, une seule fois pour tout l'import.
    trouves = set(resultat.columns)
    for nom in trouves:
        if nom not in corr.champs_trouves and form.champ(nom):
            corr.champs_trouves.append(nom)
    if doublons:
        for champ, colonnes in doublons.items():
            corr.doublons.setdefault(champ, []).extend(colonnes)
    corr.choix_multiples.update(multi_simple)
    for entete in techniques:
        if entete not in corr.colonnes_techniques:
            corr.colonnes_techniques.append(entete)

    if principale:
        corr.versions = sorted({v for v in resultat.get("__version__", []) if v})
        _verifier_absents(form, corr)
    return resultat, index


def _champ_attendu(form: Formulaire, nom: str, repetition: str, principale: bool) -> bool:
    c = form.champ(nom)
    if c is None:
        return False
    if repetition:
        return c.repetition == repetition
    return not c.repetition


def _extraire_index(techniques: dict[str, list[str]], n: int) -> pd.Series:
    for entete, valeurs in techniques.items():
        if _cle(entete).split("/")[-1] == "_index":
            return pd.Series([str(v) if v != "" else str(i) for i, v in enumerate(valeurs)])
    return pd.Series([str(i) for i in range(n)])


def _uuid_propre(valeur: str) -> str:
    t = texte(valeur)
    if t.lower().startswith("uuid:"):
        return t[5:]
    return t


def _relier_repetition(
    table: pd.DataFrame,
    principale: pd.DataFrame,
    index: pd.Series,
    corr: Correspondance,
    nom_repetition: str,
) -> pd.DataFrame | None:
    if table is None or not len(table):
        return None
    if "_parent_index" in table.columns:
        table["_parent_index"] = table["_parent_index"].map(_cellule)
        return table
    if "_submission__uuid" in table.columns and "_uuid" in principale.columns:
        correspondance = dict(zip(principale["_uuid"].astype(str), index.astype(str)))
        table["_parent_index"] = table["_submission__uuid"].map(
            lambda u: correspondance.get(_uuid_propre(str(u)), "")
        )
        manquants = int((table["_parent_index"] == "").sum())
        if manquants:
            corr.avertissements.append(
                f"{nom_repetition} : {manquants} ligne(s) sans soumission parente reconnue."
            )
        return table
    corr.avertissements.append(
        f"{nom_repetition} : aucune colonne _parent_index ; les lignes ne peuvent pas être "
        "reliées à leur fiche."
    )
    table["_parent_index"] = ""
    return table


def _verifier_absents(form: Formulaire, corr: Correspondance):
    presents = set(corr.champs_trouves)
    absents = [c.nom for c in form.champs_exportables if c.nom not in presents]
    corr.champs_absents = [n for n in absents if not (form.champ(n) and form.champ(n).repetition)]
    corr.champs_absents_repetitions = [n for n in absents if form.champ(n) and form.champ(n).repetition]


# ---------------------------------------------------------------------------
# Conversion des valeurs
# ---------------------------------------------------------------------------

def _normaliser_champ(
    champ: Champ,
    valeurs: list[str],
    contexte: dict[str, list[str]],
    form: Formulaire,
    corr: Correspondance,
) -> list[str]:
    if champ.est_choix_unique:
        return _codes_select_one(champ, valeurs, contexte, form, corr)
    if champ.est_choix_multiple:
        return _codes_select_multiple(champ, valeurs, form, corr)
    if champ.type in ("integer", "decimal"):
        return [_nombre_propre(v) for v in valeurs]
    if champ.type == "date":
        return [_date_propre(v, avec_heure=False) for v in valeurs]
    if champ.type == "dateTime":
        return [_date_propre(v, avec_heure=True) for v in valeurs]
    return [texte(v).replace("\r\n", "\n") for v in valeurs]


def _codes_select_one(
    champ: Champ,
    valeurs: list[str],
    contexte: dict[str, list[str]],
    form: Formulaire,
    corr: Correspondance,
) -> list[str]:
    codes = form.codes(champ.liste)
    if not codes:
        return valeurs
    labels: dict[str, list[str]] = defaultdict(list)
    for code, infos in form.listes.get(champ.liste, {}).items():
        for libelle in (infos.get("fr"), infos.get("en")):
            if libelle:
                labels[_norm(libelle)].append(code)
    resultat = []
    for i, brut in enumerate(valeurs):
        valeur = texte(brut)
        if valeur == "":
            resultat.append("")
            continue
        if valeur in codes:
            resultat.append(valeur)
            continue
        candidats = labels.get(_norm(valeur), [])
        if len(candidats) == 1:
            resultat.append(candidats[0])
            continue
        if len(candidats) > 1:
            retenus = candidats
            if champ.choice_filter:
                ligne = {nom: (liste[i] if i < len(liste) else "") for nom, liste in contexte.items()}
                autorises = set(form.choix_filtres(champ, ligne))
                retenus = [c for c in candidats if c in autorises]
            if len(retenus) == 1:
                resultat.append(retenus[0])
                continue
            corr.valeurs_ambigues.setdefault(champ.nom, Counter())[valeur] += 1
        else:
            corr.valeurs_non_reconnues.setdefault(champ.nom, Counter())[valeur] += 1
        resultat.append(valeur)
    return resultat


def _codes_select_multiple(
    champ: Champ,
    valeurs: list[str],
    form: Formulaire,
    corr: Correspondance,
) -> list[str]:
    codes = form.codes(champ.liste)
    if not codes:
        return valeurs
    libelles = []
    for code, infos in form.listes.get(champ.liste, {}).items():
        for libelle in (infos.get("fr"), infos.get("en")):
            if libelle:
                libelles.append((libelle, code))
    libelles.sort(key=lambda x: len(x[0]), reverse=True)
    resultat = []
    for brut in valeurs:
        valeur = texte(brut)
        if valeur == "":
            resultat.append("")
            continue
        jetons = valeur.split()
        if all(j in codes for j in jetons):
            resultat.append(" ".join(dict.fromkeys(jetons)))
            continue
        # Libellés collés : on reconnaît le plus long libellé à chaque position.
        reste = valeur
        retenus: list[str] = []
        inconnu = False
        while reste.strip():
            reste = reste.lstrip()
            for libelle, code in libelles:
                if reste.casefold().startswith(libelle.casefold()):
                    retenus.append(code)
                    reste = reste[len(libelle):]
                    break
            else:
                morceau, _, reste = reste.partition(" ")
                inconnu = True
                corr.valeurs_non_reconnues.setdefault(champ.nom, Counter())[morceau] += 1
                retenus.append(morceau)
        resultat.append(" ".join(dict.fromkeys(r for r in retenus if r)))
        if inconnu:
            corr.avertissements.append(
                f"{champ.nom} : certaines réponses libres n'ont pas pu être converties en codes."
            )
    return resultat


def _nombre_propre(valeur: str) -> str:
    from .logique import formater_nombre, _nombre
    t = texte(valeur)
    if t == "":
        return ""
    nombre = _nombre(t)
    return t if nombre is None else formater_nombre(nombre)


def _date_propre(valeur: str, avec_heure: bool) -> str:
    t = texte(valeur)
    if not t:
        return ""
    t = t.replace("T", " ")
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", t[:10]):
        if avec_heure and len(t) >= 19:
            return t[:19]
        return t[:10]
    for format_ in ("%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y"):
        try:
            moment = datetime.strptime(t, format_)
            return moment.strftime("%Y-%m-%d %H:%M:%S" if avec_heure else "%Y-%m-%d")
        except ValueError:
            continue
    return t


# ---------------------------------------------------------------------------
# CSV
# ---------------------------------------------------------------------------

def _importer_csv(chemin: Path, form: Formulaire) -> DonneesImportees:
    _verifier_taille(chemin)
    brut = chemin.read_bytes()
    if b"\x00" in brut[:4096]:
        raise ErreurImport(f"Fichier CSV binaire ou corrompu : {chemin.name}")
    texte_csv = None
    for encodage in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            texte_csv = brut.decode(encodage)
            break
        except UnicodeDecodeError:
            continue
    if texte_csv is None or not texte_csv.strip():
        raise ErreurImport(f"Fichier CSV vide ou illisible : {chemin.name}")

    premiere = next((ligne for ligne in texte_csv.splitlines() if ligne.strip()), "")
    separateur = _deviner_separateur(premiere)
    try:
        brute = pd.read_csv(
            io.StringIO(texte_csv), sep=separateur, dtype=str,
            keep_default_na=False, na_filter=False, quoting=csv.QUOTE_MINIMAL,
            engine="python",
        )
    except Exception as erreur:
        raise ErreurImport(f"CSV illisible : {chemin.name} — {erreur}") from erreur
    if brute.empty and len(brute.columns) == 0:
        raise ErreurImport(f"CSV sans données : {chemin.name}")

    corr = Correspondance(fichier=chemin.name, format=f"CSV (séparateur « {separateur} »)",
                          version_reference=form.version)
    if len(brute.columns) == 1 and separateur != ",":
        corr.avertissements.append(
            "Une seule colonne détectée : le séparateur est peut-être différent ; "
            "vérifiez l'export."
        )
    principale, _ = _construire_table(brute, form, corr, principale=True)
    if form.repetitions:
        corr.avertissements.append(
            "Un export CSV Kobo ne contient pas les groupes répétés ; "
            "utilisez l'export Excel pour les analyser."
        )
    if len(principale) == 0:
        raise ErreurImport(f"Aucune soumission dans : {chemin.name}")
    return DonneesImportees(principale, {}, corr, source=str(chemin), format="csv")


def _deviner_separateur(premiere_ligne: str) -> str:
    try:
        return csv.Sniffer().sniff(premiere_ligne, delimiters=";,\t").delimiter
    except csv.Error:
        scores = {sep: premiere_ligne.count(sep) for sep in (";", ",", "\t")}
        meilleur = max(scores, key=scores.get)
        return meilleur if scores[meilleur] else ","


# ---------------------------------------------------------------------------
# XML KoboCollect
# ---------------------------------------------------------------------------

def _importer_xml(chemin, form: Formulaire, source: str = "") -> DonneesImportees:
    chemins: list[Path] = []
    if isinstance(chemin, (str, Path)):
        chemin = Path(chemin)
        if chemin.is_dir():
            chemins = sorted(chemin.rglob("*.xml"))
        else:
            chemins = [chemin]
    else:
        chemins = [Path(p) for p in chemin]
    if not chemins:
        raise ErreurImport("Aucun fichier .xml trouvé.")

    corr = Correspondance(
        fichier=source or (chemins[0].name if len(chemins) == 1 else f"{len(chemins)} fichiers XML"),
        format="XML KoboCollect",
        version_reference=form.version,
    )
    principales: list[dict] = []
    repetitions: dict[str, list[dict]] = defaultdict(list)

    for fichier in chemins:
        _verifier_taille(fichier)
        try:
            contenu = fichier.read_bytes()
            if b"<!DOCTYPE" in contenu.upper():
                raise ErreurImport(
                    f"XML avec déclaration DOCTYPE refusé (sécurité) : {fichier.name}"
                )
            racine = ElementTree.fromstring(contenu)
        except ElementTree.ParseError as erreur:
            raise ErreurImport(f"XML illisible : {fichier.name} — {erreur}") from erreur
        soumissions = _soumissions_xml(racine)
        if not soumissions:
            raise ErreurImport(f"Aucune soumission <data> dans : {fichier.name}")
        for soumission in soumissions:
            principale: dict[str, str] = {}
            index_parent = str(len(principales))
            _parcourir_xml(soumission, principale, form, repetitions, index_parent, corr)
            principale["_index"] = index_parent
            principales.append(principale)

    if not principales:
        raise ErreurImport("Aucune soumission lue dans les fichiers XML.")
    brute = pd.DataFrame(principales)
    corr.versions = sorted({v for v in brute.get("__version__", []) if v})
    _verifier_absents(form, corr)
    for nom, lignes in repetitions.items():
        table = pd.DataFrame(lignes)
        if "_index" not in table.columns:
            table["_index"] = [str(i) for i in range(len(table))]
        if "_parent_index" not in table.columns:
            table["_parent_index"] = ""
        repetitions[nom] = table
    corr.repetitions = {nom: len(table) for nom, table in repetitions.items()}
    # Les champs présents dans les répétitions XML comptent comme trouvés ;
    # seuls les champs réellement absents de toutes les soumissions restent listés.
    presents = set(brute.columns)
    for table in repetitions.values():
        presents.update(table.columns)
    for nom in presents:
        if nom not in corr.champs_trouves and form.champ(nom):
            corr.champs_trouves.append(nom)
    _verifier_absents(form, corr)
    donnees = DonneesImportees(
        brute, dict(repetitions), corr,
        source=source or str(chemin), format="xml",
    )
    return donnees


def _soumissions_xml(racine):
    etiquette = _sans_namespace(racine.tag)
    if etiquette in ("data", "submission"):
        return [racine]
    return [e for e in racine.iter() if _sans_namespace(e.tag) in ("data", "submission")]


def _sans_namespace(etiquette: str) -> str:
    return etiquette.rsplit("}", 1)[-1]


def _parcourir_xml(
    element,
    table_courante: dict[str, str],
    form: Formulaire,
    repetitions: dict[str, list[dict]],
    index_parent: str,
    corr: Correspondance,
):
    for enfant in list(element):
        etiquette = _sans_namespace(enfant.tag)
        if etiquette in form.repetitions:
            ligne: dict[str, str] = {}
            index = str(len(repetitions[etiquette]))
            ligne["_index"] = index
            ligne["_parent_index"] = index_parent
            _parcourir_xml(enfant, ligne, form, repetitions, index, corr)
            repetitions[etiquette].append(ligne)
            continue
        if len(list(enfant)):
            _parcourir_xml(enfant, table_courante, form, repetitions, index_parent, corr)
            continue
        valeur = _cellule(enfant.text)
        if etiquette in ("instanceID", "instanceId"):
            table_courante["_uuid"] = _uuid_propre(valeur)
            table_courante["instanceID"] = valeur
        elif etiquette in ("submissionTime", "submissiontime"):
            table_courante["_submission_time"] = valeur
        elif etiquette in ("version", "__version__"):
            table_courante["__version__"] = valeur
        else:
            table_courante[etiquette] = valeur
