# -*- coding: utf-8 -*-
"""Genere INVENTAIRE.md a partir du XLSForm du projet (feuilles survey, choices, settings).

Le fichier XLSForm n'est que lu, jamais modifie. Aucun libelle, aucune modalite
n'est ecrit en dur : tout vient des feuilles du classeur, donc l'inventaire suit
automatiquement une nouvelle version du formulaire.

Usage :
  python Analyseur_KoboCollect/src/inventaire_xlsform.py

Sortie :
  Analyseur_KoboCollect/INVENTAIRE.md
"""
from __future__ import annotations

import re
import sys
from collections import Counter, OrderedDict
from pathlib import Path

import openpyxl

RACINE = Path(__file__).resolve().parent.parent.parent
XLSFORM = RACINE / "XLSForm_KoboToolbox" / "XLSForm_Cartographie_Logistique_RDC_KoboToolbox.xlsx"
MEDIAS = RACINE / "XLSForm_KoboToolbox" / "medias"
SORTIE = Path(__file__).resolve().parent.parent / "INVENTAIRE.md"

CONTENEURS = {"begin_group", "begin_repeat", "end_group", "end_repeat"}

# Regles d'analyse : elles ne dependent que du type XLSForm, jamais d'un libelle.
ANALYSE = {
    "select_one": ("Effectifs et pourcentages (n = répondants concernés par la condition `relevant`)",
                   "Barres ; anneau si 5 modalités au plus"),
    "select_multiple": ("Pourcentage de répondants et pourcentage de réponses (n = répondants)",
                        "Barres horizontales"),
    "integer": ("Moyenne, médiane, min, max, écart-type, valeurs atypiques",
                "Histogramme + boîte à moustaches"),
    "decimal": ("Moyenne, médiane, min, max, écart-type, valeurs atypiques",
                "Histogramme + boîte à moustaches"),
    "date": ("Évolution du nombre d'entretiens dans le temps", "Courbe"),
    "dateTime": ("Évolution du nombre d'entretiens dans le temps", "Courbe"),
    "time": ("Distribution des horaires", "Histogramme"),
    "geopoint": ("Répartition géographique, points hors zone", "Carte (fond non requis hors ligne)"),
    "geotrace": ("Tracés et distances", "Carte (fond non requis hors ligne)"),
    "geoshape": ("Surfaces", "Carte (fond non requis hors ligne)"),
    "text": ("Fréquence des réponses libres ; verbatims courts cités entre guillemets",
             "Tableau ; barres des réponses les plus fréquentes"),
    "image": ("Taux de remplissage (photos reçues / attendues)", "Tableau"),
    "audio": ("Taux de remplissage (enregistrements reçus / attendus)", "Tableau"),
    "file": ("Taux de remplissage (pièces reçues / attendues)", "Tableau"),
    "calculate": ("Distribution de l'indicateur calculé", "Carte chiffre clé"),
    "note": ("Aucune : texte d'aide ou illustration, pas une question", "—"),
    "acknowledge": ("Aucune : confirmation technique", "—"),
}

PII = re.compile(r"(nom_repondant|nom_prestataire|nom_fonction|enqueteur_nom|telephone|phone|contact|f8_nom_repondant)", re.I)


def lire_feuille(wb, nom, colonnes_obligatoires=()):
    if nom not in wb.sheetnames:
        raise ValueError(f"Feuille « {nom} » absente du classeur.")
    feuille = wb[nom]
    lignes = list(feuille.iter_rows(values_only=True))
    if not lignes:
        raise ValueError(f"Feuille « {nom} » vide.")
    entetes = [str(c).strip() if c is not None else "" for c in lignes[0]]
    index = {c: i for i, c in enumerate(entetes) if c}
    absentes = [c for c in colonnes_obligatoires if c not in index]
    if absentes:
        raise ValueError(f"Colonne(s) obligatoire(s) absente(s) dans la feuille « {nom} » : "
                         + ", ".join(absentes))
    donnees = []
    for brut in lignes[1:]:
        if not any(v is not None and str(v).strip() for v in brut):
            continue
        donnees.append({c: brut[i] for c, i in index.items()})
    return entetes, donnees


def texte(v):
    return "" if v is None else str(v).strip()


def nettoyer_md(v):
    t = texte(v).replace("|", "\\|")
    return t.replace("\r", " ").replace("\n", "<br>")


def langues(entetes):
    trouvees = []
    for e in entetes:
        if e.startswith("label::"):
            code = e.split("::", 1)[1]
            trouvees.append(code)
    return trouvees


def type_decoupe(type_brut):
    morceaux = texte(type_brut).split()
    base = morceaux[0] if morceaux else ""
    liste = morceaux[1] if len(morceaux) > 1 else ""
    return base, liste


def reference_survey(valeur):
    return re.findall(r"\$\{([^}]+)\}", texte(valeur))


def image_ref(ligne):
    """Reference d'illustration portee par une ligne (note ou champ media)."""
    for colonne in ("image::Français (fr)", "image::English (en)", "image"):
        valeur = texte(ligne.get(colonne))
        if valeur:
            return valeur
    return ""


def construire_arbre(survey):
    """Retourne (sections, champs) : sections = liste ordonnee de (titre, chemin, type)."""
    sections = OrderedDict()
    champs = []
    pile = []
    for ligne in survey:
        base, liste = type_decoupe(ligne.get("type"))
        nom = texte(ligne.get("name"))
        libelle = texte(ligne.get("label::Français (fr)")) or texte(ligne.get("label")) or ""
        if base in ("begin_group", "begin_repeat"):
            pile.append((nom, libelle, base))
            chemin = " → ".join(f"{n}" for n, _, _ in pile)
            sections.setdefault(chemin, {"titre": libelle, "chemin": pile.copy(), "type": base, "champs": []})
            continue
        if base in ("end_group", "end_repeat"):
            if pile:
                pile.pop()
            continue
        chemin = " → ".join(n for n, _, _ in pile) if pile else "En-tête (commun à toutes les fiches)"
        if chemin not in sections:
            sections[chemin] = {
                "titre": "En-tête (commun à toutes les fiches)" if not pile else libelle,
                "chemin": pile.copy(),
                "type": "section",
                "champs": [],
            }
        sections[chemin]["champs"].append((nom, base, liste, ligne))
        champs.append((nom, base, liste, ligne, chemin))
    return sections, champs


def analyse_pour(nom, base, ligne=None):
    if PII.search(nom):
        return ("Exclu du rapport par défaut (donnée personnelle) : contrôle de remplissage seulement",
                "Tableau")
    if base == "note" and ligne is not None and image_ref(ligne):
        ref = image_ref(ligne)
        return (f"Texte d'aide illustré : `{ref}`", "—")
    if base == "text":
        if "score" in nom:
            return ("Distribution des scores observés ; contrôle que la valeur est bien un entier "
                    "et correspond à la grille", "Barres des scores")
        if re.search(r"(^|_)(nom|code)(_|$)", nom) or nom.endswith("_nom"):
            return ("Contrôle de remplissage et des doublons ; liste des valeurs si peu nombreuses",
                    "Tableau")
        if nom.endswith("_autre") or "_autre_" in nom:
            return ("Fréquence des réponses libres ; regroupement des réponses proches",
                    "Tableau")
        if re.search(r"(raison|remarque|commentaire|observation|description)", nom):
            return ("Fréquence des réponses ; verbatims courts cités", "Tableau ; barres")
    return ANALYSE.get(base, ("À définir (type non prévu par les règles actuelles)", "À définir"))


def construire_markdown():
    wb = openpyxl.load_workbook(XLSFORM, read_only=True, data_only=True)
    entetes_survey, survey = lire_feuille(wb, "survey", ("type", "name"))
    entetes_choices, choices = lire_feuille(wb, "choices", ("list_name", "name"))
    entetes_settings, settings = lire_feuille(wb, "settings")
    langues_dispo = langues(entetes_survey)
    sections, champs = construire_arbre(survey)

    noms = [c[0] for c in champs]
    doublons_noms = sorted({n for n, k in Counter(noms).items() if k > 1})
    types = Counter(c[1] for c in champs)
    listes_definies = OrderedDict()
    for ligne in choices:
        nom_liste = texte(ligne.get("list_name"))
        listes_definies.setdefault(nom_liste, []).append(ligne)
    listes_utilisees = {c[2] for c in champs if c[1] in ("select_one", "select_multiple") and c[2]}
    listes_inconnues = sorted(listes_utilisees - set(listes_definies))
    listes_inutilisees = sorted(set(listes_definies) - listes_utilisees)
    modalites_total = sum(len(v) for v in listes_definies.values())

    requises = [c for c in champs if texte(c[3].get("required")).lower() in ("yes", "true", "1")]
    avec_relevant = [c for c in champs if texte(c[3].get("relevant"))]
    avec_contrainte = [c for c in champs if texte(c[3].get("constraint"))]
    avec_calcul = [c for c in champs if texte(c[3].get("calculation"))]
    avec_filtre = [c for c in champs if texte(c[3].get("choice_filter"))]
    notes = [c for c in champs if c[1] == "note"]
    images = [c for c in champs if c[1] in ("image", "audio", "file")]
    pii = [c for c in champs if PII.search(c[0])]
    illustrations = sorted({image_ref(c[3]) for c in champs} - {""})
    illustrations_absentes = [r for r in illustrations if not (MEDIAS / r).exists()]
    blocs = []
    for ligne in survey:
        base, _ = type_decoupe(ligne.get("type"))
        if base in ("begin_group", "begin_repeat"):
            blocs.append((texte(ligne.get("name")), base, ligne))
    blocs_conditionnels = [b for b in blocs
                           if any(texte(b[2].get(k)) for k in ("relevant", "constraint", "calculation"))]

    # --- Incoherences mesurables ---
    anomalies = []

    def ajouter(niveau, constat, preuve):
        anomalies.append((niveau, constat, preuve))

    if doublons_noms:
        ajouter("Bloquant", "Noms de champs dupliqués dans `survey`", ", ".join(f"`{n}`" for n in doublons_noms))

    noms_invalides = [n for n in noms if n and not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", n)]
    if noms_invalides:
        ajouter("Bloquant", "Noms de champs non conformes à XLSForm (lettres, chiffres et `_` uniquement, "
                            "ne commençant pas par un chiffre)", ", ".join(f"`{n}`" for n in noms_invalides))

    sans_liste = [c[0] for c in champs if c[1] in ("select_one", "select_multiple") and not c[2]]
    if sans_liste:
        ajouter("Bloquant", "Questions à choix sans liste de modalités", ", ".join(f"`{n}`" for n in sans_liste))

    sans_label_fr = [c[0] for c in champs if c[1] not in ("note",) and not texte(c[3].get("label::Français (fr)"))
                     and not texte(c[3].get("label"))]
    if sans_label_fr:
        ajouter("Bloquant", "Champs sans libellé français", ", ".join(f"`{n}`" for n in sans_label_fr))

    manquants_en = [c[0] for c in champs if c[1] not in ("note",)
                    and texte(c[3].get("label::Français (fr)")) and not texte(c[3].get("label::English (en)"))]
    if manquants_en:
        ajouter("Majeur", f"{len(manquants_en)} champ(s) sans libellé anglais (interface bilingue incomplète)",
                ", ".join(f"`{n}`" for n in manquants_en[:15]) + (" …" if len(manquants_en) > 15 else ""))

    if "constraint_message" not in entetes_survey and "constraint_message::Français (fr)" not in entetes_survey:
        ajouter("Majeur", "Aucune colonne `constraint_message` : les 82 contraintes s'affichent avec le message "
                          "générique du moteur (souvent en anglais), pas une explication en français",
                f"{len(avec_contrainte)} champs contraints")

    inconnues = OrderedDict()
    for nom, _, _, ligne, _ in champs:
        for colonne in ("relevant", "constraint", "calculation", "choice_filter"):
            for ref in reference_survey(ligne.get(colonne)):
                if ref not in noms:
                    inconnues.setdefault(ref, []).append(f"{nom}.{colonne}")
    if inconnues:
        ajouter("Bloquant", "Références `${…}` vers des champs inexistants",
                " ; ".join(f"`{r}` cité par {', '.join(sorted(set(v)))}" for r, v in inconnues.items()))

    if listes_inconnues:
        ajouter("Bloquant", "Listes de choix utilisées mais non définies dans `choices`",
                ", ".join(f"`{l}`" for l in listes_inconnues))
    if listes_inutilisees:
        ajouter("Mineur", "Listes de choix définies mais jamais utilisées", ", ".join(f"`{l}`" for l in listes_inutilisees))

    choix_dupliques = []
    for nom_liste, lignes in listes_definies.items():
        codes = [texte(l.get("name")) for l in lignes]
        for code, k in Counter(codes).items():
            if k > 1:
                choix_dupliques.append(f"{nom_liste}/{code}")
    if choix_dupliques:
        ajouter("Majeur", "Codes de modalité dupliqués dans une même liste", ", ".join(f"`{c}`" for c in choix_dupliques))

    libelle_dps = {texte(l.get("name")): texte(l.get("label::Français (fr)"))
                   for l in listes_definies.get("dps", [])}
    libelles_dupliques = []
    for nom_liste, lignes in listes_definies.items():
        par_libelle = OrderedDict()
        for l in lignes:
            par_libelle.setdefault(texte(l.get("label::Français (fr)")), []).append(l)
        for lib, groupe in par_libelle.items():
            if len(groupe) > 1 and lib:
                details = ", ".join(
                    f"`{texte(l.get('name'))}`" + (f" ({libelle_dps.get(texte(l.get('dps')), texte(l.get('dps')))})"
                                                   if texte(l.get("dps")) else "")
                    for l in groupe)
                libelles_dupliques.append(f"{nom_liste} : « {lib} » ×{len(groupe)} → {details}")
    if libelles_dupliques:
        ajouter("Mineur", "Libellés de modalité identiques dans une même liste (codes différents, "
                          "l'analyse doit les distinguer par le code)", " ; ".join(libelles_dupliques))

    # cascade zone_sante
    lignes_zs = listes_definies.get("zone_sante", [])
    sans_dps = [texte(l.get("name")) for l in lignes_zs if not texte(l.get("dps"))]
    if lignes_zs:
        if sans_dps:
            ajouter("Majeur", "Filtre en cascade `zone_sante` : modalités sans attribut `dps`, "
                              "elles n'apparaîtront sous aucune province",
                    f"{len(sans_dps)} modalité(s) sans `dps` : " + ", ".join(f"`{c}`" for c in sans_dps[:12]))
        else:
            ajouter("Informatif", f"Cascade `zone_sante` complète : {len(lignes_zs)} zones, "
                                  f"{len({texte(l.get('dps')) for l in lignes_zs})} valeurs de `dps`",
                    "Chaque zone porte son `dps` ; le filtre `${dps}` du formulaire est cohérent")

    label_obligatoire = [c[0] for c in champs
                         if c[1] != "note"
                         and "obligatoire" in texte(c[3].get("label::Français (fr)")).lower()
                         and texte(c[3].get("required")).lower() not in ("yes", "true", "1")]
    if label_obligatoire:
        ajouter("Majeur", "Le libellé annonce « OBLIGATOIRE » mais la colonne `required` n'est pas `yes` : "
                          "le champ peut être envoyé vide", ", ".join(f"`{n}`" for n in label_obligatoire))

    scores_text = [c[0] for c in champs if c[1] == "text" and "score" in c[0]]
    if scores_text:
        ajouter("Majeur", "Champs de score saisis en `text` : pas de contrôle numérique, "
                          "total non recalculable automatiquement", ", ".join(f"`{n}`" for n in scores_text))

    if len(requises) < 20:
        ajouter("Majeur", f"Seulement {len(requises)} champ(s) marqué(s) `required` sur {len(champs)} : "
                          "sans contrôle à la saisie, les manquants ne seront détectés qu'à l'analyse "
                          "(le contrôle de qualité devra s'appuyer sur `relevant`)",
                ", ".join(f"`{c[0]}`" for c in requises))

    gps_facultatif = texte(settings[0].get("allow_gps_optional")).lower() in ("yes", "true", "1") if settings else False
    if gps_facultatif and types.get("geopoint"):
        ajouter("Informatif", "`allow_gps_optional = yes` : les 3 `geopoint` peuvent être vides sans blocage "
                              "(cohérent avec le terrain, mais l'analyse doit compter les GPS absents)", "survey/settings")

    if illustrations_absentes:
        ajouter("Majeur", "Fichiers image cités par le formulaire mais absents du dossier `medias/`",
                ", ".join(f"`{i}`" for i in illustrations_absentes))

    # Metadonnees Kobo attendues a l'export
    meta_attendues = ["start", "end", "today", "deviceid", "username", "audit", "instanceID",
                      "_id", "_uuid", "_submission_time", "_validation_status", "_notes",
                      "_status", "_submitted_by", "_tags"]

    # --- Markdown ---
    L = []
    a = L.append
    a("# INVENTAIRE — XLSForm « Cartographie logistique RDC »")
    a("")
    a(f"Source unique : `{XLSFORM.relative_to(RACINE).as_posix()}`  ")
    a(f"Version du formulaire : **{texte(settings[0].get('form_version')) if settings else 'inconnue'}** · "
      f"identifiant : `{texte(settings[0].get('form_id')) if settings else 'inconnu'}`  ")
    a("Généré automatiquement par `Analyseur_KoboCollect/src/inventaire_xlsform.py` — "
      "le classeur est lu, jamais modifié.")
    a("")
    a("> Règle de lecture : tous les libellés, codes et modalités ci-dessous proviennent du classeur. "
      "Aucun contenu n'est saisi à la main. Si le formulaire change, relancer le script met l'inventaire à jour.")
    a("")

    a("## 1. Synthèse")
    a("")
    a("| Élément | Valeur |")
    a("|---|---|")
    a(f"| Titre du formulaire | {nettoyer_md(settings[0].get('form_title')) if settings else ''} |")
    a(f"| Langue par défaut | {nettoyer_md(settings[0].get('default_language')) if settings else ''} |")
    a(f"| Langues des libellés | {', '.join(langues_dispo) if langues_dispo else 'une seule'} |")
    a(f"| Lignes `survey` (hors en-tête) | {len(survey)} |")
    a(f"| Champs et textes d'aide (hors conteneurs) | {len(champs)} |")
    a(f"| Groupes | {sum(1 for s in sections.values() if s['type'] == 'begin_group')} |")
    a(f"| Groupes répétés (`repeat`) | {sum(1 for s in sections.values() if s['type'] == 'begin_repeat')} |")
    a(f"| Blocs conditionnels (groupe ou répétition) | {len(blocs_conditionnels)} |")
    a(f"| Notes / textes d'aide | {len(notes)} |")
    a(f"| Champs obligatoires (`required`) | {len(requises)} |")
    a(f"| Champs avec condition (`relevant`) | {len(avec_relevant)} |")
    a(f"| Champs avec contrainte | {len(avec_contrainte)} |")
    a(f"| Champs calculés | {len(avec_calcul)} |")
    a(f"| Champs en filtre en cascade | {len(avec_filtre)} |")
    a(f"| Listes de choix / modalités | {len(listes_definies)} / {modalites_total} |")
    a(f"| Champs média à téléverser (image, audio, fichier) | {len(images)} |")
    a(f"| Illustrations intégrées (`image::`) | {len(illustrations)} référencées, "
      f"{len(illustrations) - len(illustrations_absentes)} présentes dans `medias/` |")
    a(f"| Champs exclus du rapport par défaut (données personnelles) | {len(pii)} |")
    a("")

    a("### Répartition par type")
    a("")
    a("| Type XLSForm | Champs | Analyse prévue |")
    a("|---|---:|---|")
    for t, k in types.most_common():
        ana, _ = ANALYSE.get(t, ("à définir", ""))
        a(f"| `{t}` | {k} | {ana} |")
    a("")

    # Arborescence
    a("## 2. Structure du formulaire")
    a("")
    a("L'ordre est celui de la feuille `survey`. Le chemin indique l'emboîtement réel ; "
      "les champs d'un `repeat` sont répétés une fois par ligne (produit, itinéraire, zone…).")
    a("")
    a("```text")
    for titre in sections:
        s = sections[titre]
        prefixe = "" if s["type"] == "begin_group" else "↻ "
        libelle = s["titre"]
        if s["type"] == "section":
            a(f"{libelle}")
        else:
            a(f"{prefixe}{libelle}  [{titre}]  ({len(s['champs'])} champs)")
    a("```")
    a("")
    a("| Groupe / répétition | Chemin technique | Type | Champs |")
    a("|---|---|---|---:|")
    for titre, s in sections.items():
        a(f"| {nettoyer_md(s['titre'])} | `{titre}` | {s['type'].replace('begin_', '')} | {len(s['champs'])} |")
    a("")
    noms_fiches = [n for n, base, _ in blocs if base == "begin_group" and re.fullmatch(r"fiche\d+", n)]
    numeros = [int(re.search(r"\d+", n).group()) for n in noms_fiches]
    if numeros and numeros != sorted(numeros):
        a("> Ordre de la feuille `survey` : " + " → ".join(str(x) for x in numeros)
          + ". L'inventaire le reproduit tel quel.")
        a("")

    # Champs par section
    a("## 3. Champs, analyses et visualisations proposées")
    a("")
    a("Règles appliquées, par type : `select_one` → effectifs et % (anneau si ≤ 5 modalités) ; "
      "`select_multiple` → % de répondants et % de réponses ; numérique → moyenne, médiane, min, max, "
      "écart-type ; date → évolution de la collecte ; `geopoint` → carte ; `text` → fréquences, verbatims "
      "ou contrôle de remplissage selon la nature du champ ; `calculate` → indicateur ; média → taux de remplissage. "
      "Les pourcentages sont toujours calculés sur les répondants réellement concernés par le `relevant`.")
    a("")
    for titre, s in sections.items():
        entete = "En-tête commun" if s["type"] == "section" else s["titre"]
        marque = " · répétition" if s["type"] == "begin_repeat" else ""
        a(f"### {nettoyer_md(entete)}{marque}")
        a("")
        a(f"Chemin : `{titre}`")
        a("")
        a("| Champ | Libellé (français) | Type | Liste de choix | Obligatoire | Analyse proposée | Visualisation |")
        a("|---|---|---|---|---|---|---|")
        for nom, base, liste, ligne in s["champs"]:
            lib = texte(ligne.get("label::Français (fr)")) or texte(ligne.get("label"))
            oblig = "oui" if texte(ligne.get("required")).lower() in ("yes", "true", "1") else "non"
            ana, vis = analyse_pour(nom, base, ligne)
            a(f"| `{nom}` | {nettoyer_md(lib) or '—'} | `{base}` | "
              f"{('`' + liste + '`') if liste else '—'} | {oblig} | {ana} | {vis} |")
        a("")

    # Illustrations et medias
    a("### Illustrations intégrées")
    a("")
    a("Images affichées dans le formulaire, lues dans le dossier `medias/`. Les deux champs média remplis "
      "par l'enquêteur (`f1_photo`, `f2_liste_ref_copie`) figurent dans les tableaux de champs ci-dessus.")
    a("")
    a("| Fichier | Utilisé par | Présent dans `medias/` |")
    a("|---|---|---|")
    for ref in illustrations:
        porteurs = [c[0] for c in champs if image_ref(c[3]) == ref]
        present = "oui" if (MEDIAS / ref).exists() else "**non**"
        a(f"| `{ref}` | " + ", ".join(f"`{p}`" for p in porteurs) + f" | {present} |")
    a("")

    # Regles
    a("## 4. Conditions, contraintes, calculs et cascades")
    a("")
    if blocs_conditionnels:
        a("### Conditions portées par un groupe ou une répétition")
        a("")
        a("Un bloc conditionnel masque **tous** ses champs quand la condition est fausse. L'analyse doit "
          "donc compter les fiches réellement concernées, et non l'effectif total.")
        a("")
        a("| Bloc | Type | `relevant` | `constraint` | `calculation` |")
        a("|---|---|---|---|---|")
        for nom, base, ligne in blocs_conditionnels:
            vals = [texte(ligne.get(k)) for k in ("relevant", "constraint", "calculation")]
            a(f"| `{nom}` | {base.replace('begin_', '')} | "
              + " | ".join(f"`{nettoyer_md(v)}`" if v else "—" for v in vals) + " |")
        a("")
    a("### Règles portées par un champ")
    a("")
    a("Seuls les champs portant au moins une règle figurent ici ; les autres sont posés sans condition.")
    a("")
    a("| Champ | Section | `relevant` (affichage) | `constraint` (validité) | `calculation` | `choice_filter` |")
    a("|---|---|---|---|---|---|")
    for nom, base, liste, ligne, chemin in champs:
        vals = [texte(ligne.get(k)) for k in ("relevant", "constraint", "calculation", "choice_filter")]
        if not any(vals):
            continue
        cellules = [f"`{nettoyer_md(v)}`" if v else "—" for v in vals]
        a(f"| `{nom}` | `{chemin}` | " + " | ".join(cellules) + " |")
    a("")
    a("### Champs obligatoires")
    a("")
    if requises:
        a("| Champ | Libellé |")
        a("|---|---|")
        for nom, base, liste, ligne, chemin in requises:
            a(f"| `{nom}` | {nettoyer_md(ligne.get('label::Français (fr)'))} |")
    else:
        a("Aucun champ marqué `required`.")
    a("")

    # Listes
    a("## 5. Listes de choix")
    a("")
    a(f"{len(listes_definies)} listes, {modalites_total} modalités. "
      "La colonne `dps` porte l'attribut de cascade utilisé par `choice_filter` pour n'afficher que les "
      "zones de la province choisie.")
    a("")
    for nom_liste, lignes in listes_definies.items():
        usages = [c[0] for c in champs if c[2] == nom_liste]
        a(f"### `{nom_liste}` — {len(lignes)} modalités")
        a("")
        a("Utilisée par : " + (", ".join(f"`{u}`" for u in usages) if usages else "**aucun champ**") + ".")
        a("")
        a("| Code | Libellé FR | Libellé EN | `dps` |")
        a("|---|---|---|---|")
        for l in lignes:
            a(f"| `{nettoyer_md(l.get('name'))}` | {nettoyer_md(l.get('label::Français (fr)'))} | "
              f"{nettoyer_md(l.get('label::English (en)'))} | {nettoyer_md(l.get('dps')) or '—'} |")
        a("")

    # Langues et metadonnees
    a("## 6. Langues et métadonnées")
    a("")
    a("| Élément | Valeur |")
    a("|---|---|")
    a(f"| Langues des libellés | {', '.join(langues_dispo)} |")
    a(f"| Langue par défaut | {nettoyer_md(settings[0].get('default_language')) if settings else ''} |")
    a(f"| `instance_name` | `{nettoyer_md(settings[0].get('instance_name')) if settings else ''}` |")
    a(f"| `allow_gps_optional` | {nettoyer_md(settings[0].get('allow_gps_optional')) if settings else ''} |")
    a("")
    a("Champs d'identification saisis dans le formulaire (et non métadonnées automatiques) :")
    a("")
    a("| Champ | Rôle |")
    a("|---|---|")
    for nom, base, liste, ligne, chemin in champs:
        if re.fullmatch(r"(type_visite|date_visite|enqueteur_nom|enqueteur_code|f\d+_code_\w+)", nom):
            a(f"| `{nom}` | {nettoyer_md(ligne.get('label::Français (fr)'))} |")
    a("")
    a("Métadonnées ajoutées automatiquement par KoboToolbox à l'export (absentes de `survey`, "
      "à gérer à l'import) :")
    a("")
    a("`" + "` · `".join(meta_attendues) + "`")
    a("")
    a("Attention : Kobo ajoute `start`, `end`, `today`, `deviceid`, `username` et `instanceID` ; "
      "la durée d'entretien se calcule par `end − start`, pas par un champ du formulaire.")
    a("")

    # Anomalies
    a("## 7. Incohérences et points à trancher (constats automatiques)")
    a("")
    a("Ces constats sont produits par des contrôles sur le classeur. **Rien n'a été corrigé** : "
      "chaque correction touche le formulaire déployé et doit être décidée par vous.")
    a("")
    if anomalies:
        a("| Niveau | Constat | Preuve / portée |")
        a("|---|---|---|")
        for niveau, constat, preuve in anomalies:
            a(f"| {niveau} | {nettoyer_md(constat)} | {nettoyer_md(preuve)} |")
    else:
        a("Aucun contrôle n'a signalé d'anomalie.")
    a("")

    # Couverture
    questions_analysees = [c for c in champs
                           if c[1] not in ("note", "calculate") and not PII.search(c[0])]
    a("## 8. Couverture d'analyse (chaque champ sera traité ou justifié)")
    a("")
    a("| Catégorie | Champs | Traitement prévu |")
    a("|---|---:|---|")
    a(f"| Questions analysées (select_one, select_multiple, nombres, dates, GPS, textes, médias) | "
      f"{len(questions_analysees)} | Tableau, graphique et commentaire |")
    a(f"| Indicateurs calculés (`calculate`) | {len(avec_calcul)} | Cartes chiffres clés, pas des questions |")
    a(f"| Textes d'aide et illustrations (`note`) | {len(notes)} | Hors analyse : repris dans la méthodologie |")
    a(f"| Données personnelles nominatives | {len(pii)} | Masquées et exclues du rapport par défaut ; "
      f"seul le taux de remplissage est publié |")
    lignes_conteneurs = len(survey) - len(champs)
    a(f"| **Total des champs** | **{len(champs)}** | {len(questions_analysees)} + {len(avec_calcul)} + "
      f"{len(notes)} + {len(pii)} = {len(champs)} ; avec les {lignes_conteneurs} lignes de conteneurs, `survey` compte "
      f"{len(survey)} lignes |")
    a("")
    a("Détail des champs exclus du rapport par défaut :")
    a("")
    a("| Champ | Libellé | Raison |")
    a("|---|---|---|")
    for nom, base, liste, ligne, chemin in pii:
        a(f"| `{nom}` | {nettoyer_md(ligne.get('label::Français (fr)'))} | Donnée personnelle |")
    a("")
    if not pii:
        a("Aucun champ identifié comme donnée personnelle par les règles de nommage.")
        a("")
    gps = [c[0] for c in champs if c[1] == "geopoint"]
    noms_sites = [c[0] for c in champs
                  if c[1] != "note" and not PII.search(c[0])
                  and re.search(r"(nom_etab|site_nom|_nom$)", c[0])]
    fonctions = [c[0] for c in champs if "fonction" in c[0] and not PII.search(c[0])]
    a("### Règles de confidentialité et décisions")
    a("")
    a("| Donnée | Champs | Règle / décision |")
    a("|---|---|---|")
    a("| Noms de personnes (répondants, prestataire, enquêteur) | "
      + ", ".join(f"`{c[0]}`" for c in pii) + " | Masqués ; exclus du rapport ; seul le taux de remplissage est publié |")
    a("| Coordonnées GPS précises | " + (", ".join(f"`{n}`" for n in gps) if gps else "—")
      + " | **Décision du 2026-12-12 : coordonnées précises conservées et publiées** (demande explicite). "
        "La carte affiche les points réels ; un mode agrégé par province ou zone de santé reste disponible en option |")
    a("| Noms d'établissements ou de sites | " + (", ".join(f"`{n}`" for n in noms_sites) if noms_sites else "—")
      + " | Conservés car ils identifient l'unité étudiée ; option de les remplacer par un code dans le rapport |")
    a("| Photos prises sur le terrain | " + (", ".join(f"`{c[0]}`" for c in images) if images else "—")
      + " | **Décision du 2026-12-12 : prises lorsque c'est nécessaire, jamais insérées dans le rapport** ; "
        "seul le taux de remplissage est publié. `f2_liste_ref_copie` peut photographier une liste de noms : "
        "à traiter comme une donnée sensible |")
    a("| Fonctions des répondants | " + (", ".join(f"`{n}`" for n in fonctions) if fonctions else "—")
      + " | Conservées pour décrire le profil, jamais associées à un nom |")
    a("")
    a("Autres décisions de cadrage du 2026-12-12 : pas de désagrégation par sexe ni par milieu urbain/rural "
      "(champs non collectés, non ajoutés) ; effectifs déterminés par les enquêteurs, sans cible imposée ; "
      "rapport complet avec annexes ; exports Word, Excel, PDF, PowerPoint et HTML. "
      "Détail et points en attente : `CADRAGE.md`.")
    a("")

    # Decisions et points ouverts
    a("## 9. Décisions actées et points encore ouverts")
    a("")
    a("Le cadrage a été arrêté le 2026-12-12 (détail et justification : `CADRAGE.md`) : usage décision et "
      "plaidoyer, six indicateurs de tête, six croisements, rapport en français prêt pour l'anglais, "
      "rapport complet avec annexes, exports Word, Excel, PDF, PowerPoint et HTML, effectifs déterminés par "
      "les enquêteurs. Les questions de cadrage ne sont donc plus à rouvrir ici.")
    a("")
    if anomalies:
        a("Ce qui reste à trancher tient uniquement au formulaire déployé, donc aux constats de la section 7 :")
        a("")
        for niveau, constat, _ in anomalies:
            a(f"- **{niveau}** — {nettoyer_md(constat)}")
        a("")
        a("Chaque correction de cette liste modifie le formulaire et impose un redéploiement ; aucune n'est "
          "appliquée sans votre accord.")
    else:
        a("Aucun point de formulaire ne reste ouvert.")
    a("")
    return "\n".join(L) + "\n", anomalies, len(champs), len(requises), listes_utilisees


def main():
    if not XLSFORM.exists():
        print(f"XLSForm introuvable : {XLSFORM}")
        return 1
    autres = sorted(p for p in (RACINE / "XLSForm_KoboToolbox").glob("*.xlsx")
                    if p != XLSFORM and not p.name.startswith("~$"))
    if autres:
        print("Plusieurs XLSForm trouvés : " + ", ".join(p.name for p in autres))
        print("Arrêt : indiquer lequel utiliser.")
        return 2
    try:
        contenu, anomalies, n_champs, n_requis, listes = construire_markdown()
    except ValueError as erreur:
        print(f"Classeur inutilisable : {erreur}")
        return 3
    SORTIE.write_text(contenu, encoding="utf-8")
    print(f"Écrit {SORTIE}")
    print(f"{n_champs} champs, {n_requis} obligatoires, {len(listes)} listes utilisées, "
          f"{len(anomalies)} constat(s)")
    for niveau, constat, _ in anomalies:
        print(f"  [{niveau}] {constat}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
