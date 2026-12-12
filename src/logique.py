# -*- coding: utf-8 -*-
"""Évaluation des expressions XLSForm (relevant, constraint, calculation).

XLSForm utilise un sous-ensemble de XPath. Ce module en implémente les
opérateurs réellement présents dans le formulaire de référence et refuse
explicitement ce qu'il ne sait pas évaluer, plutôt que de renvoyer un résultat
faux. Il sert à trois choses :

- savoir si une question est pertinente (`relevant`) avant de la contrôler ;
- vérifier une contrainte (`constraint`) sur une valeur ;
- recalculer un champ `calculate` absent de l'export.

Usage :
    from logique import evaluer, calculer, champs_cites
    evaluer("${dps}='hk' and ${f1_consentement}='oui'", valeurs)
"""
from __future__ import annotations

import math
import re

VARIABLE = re.compile(r"\$\{([^}]+)\}")


class ErreurExpression(Exception):
    """Expression non reconnue ou fonction non prise en charge."""


def champs_cites(expression: str) -> list[str]:
    """Noms des champs référencés par une expression, dans l'ordre d'apparition."""
    vus: list[str] = []
    for nom in VARIABLE.findall(expression or ""):
        nom = nom.strip()
        if nom and nom not in vus:
            vus.append(nom)
    return vus


def _texte(valeur) -> str:
    if valeur is None:
        return ""
    if isinstance(valeur, float) and math.isnan(valeur):
        return ""
    return str(valeur).strip()


def _nombre(valeur):
    """Convertit en float si possible ; None sinon (ou si vide)."""
    if isinstance(valeur, bool):
        return float(valeur)
    if isinstance(valeur, (int, float)):
        return None if (isinstance(valeur, float) and math.isnan(valeur)) else float(valeur)
    t = _texte(valeur).replace("\u00a0", " ").replace(" ", "")
    if not t:
        return None
    if t.count(",") == 1 and "." not in t:
        t = t.replace(",", ".")
    try:
        return float(t)
    except ValueError:
        return None


def booleen(valeur) -> bool:
    """Vérité XPath simplifiée : vide et zéro sont faux, tout le reste est vrai."""
    if isinstance(valeur, bool):
        return valeur
    if valeur is None:
        return False
    if isinstance(valeur, (int, float)):
        return not (valeur == 0 or (isinstance(valeur, float) and math.isnan(valeur)))
    return _texte(valeur) != ""


class _Donnees:
    __slots__ = ("valeurs", "courant", "formulaire")

    def __init__(self, valeurs, courant=None, formulaire=None):
        self.valeurs = valeurs or {}
        self.courant = "" if courant is None else courant
        self.formulaire = formulaire

    def champ(self, nom: str):
        return self.valeurs.get(nom, "")


# --- jetons ----------------------------------------------------------------

_JETON = re.compile(
    r"""
    (?P<espace>\s+)
  | (?P<variable>\$\{[^}]+\})
  | (?P<chaine>'(?:[^'\\]|\\.)*'|"(?:[^"\\]|\\.)*")
  | (?P<nombre>\d+(?:\.\d+)?)
  | (?P<operateur>>=|<=|!=|=|>|<|\+|-|\*|/|\(|\)|,)
  | (?P<ident>[A-Za-z_][A-Za-z0-9_:.\-]*)
  | (?P<point>\.)
    """,
    re.X,
)


def _jetons(expression: str) -> list[tuple[str, str]]:
    resultat: list[tuple[str, str]] = []
    position = 0
    while position < len(expression):
        m = _JETON.match(expression, position)
        if not m:
            raise ErreurExpression(
                f"Caractère inattendu à la position {position + 1} : "
                f"« {expression[position:position + 15]} »"
            )
        genre = m.lastgroup
        valeur = m.group()
        if genre != "espace":
            resultat.append((genre, valeur))
        position = m.end()
    resultat.append(("fin", ""))
    return resultat


# --- analyse et évaluation -------------------------------------------------

class _Analyseur:
    def __init__(self, expression: str, donnees: _Donnees):
        if not expression or not expression.strip():
            raise ErreurExpression("Expression vide.")
        self.expression = expression
        self.donnees = donnees
        self.jetons = _jetons(expression)
        self.position = 0
        self.noeud = self._ou()
        if self._courant()[0] != "fin":
            raise ErreurExpression(
                f"Élément inattendu « {self._courant()[1]} » dans : {expression}"
            )

    def _courant(self):
        return self.jetons[self.position]

    def _avancer(self):
        jeton = self.jetons[self.position]
        self.position += 1
        return jeton

    def _attendre(self, valeur: str):
        if self._courant()[1] != valeur:
            raise ErreurExpression(f"« {valeur} » attendu dans : {self.expression}")
        self._avancer()

    def _ou(self):
        gauche = self._et()
        while self._courant()[1].lower() == "or":
            self._avancer()
            droite = self._et()
            gauche = (lambda g, d: lambda env: booleen(g(env)) or booleen(d(env)))(gauche, droite)
        return gauche

    def _et(self):
        gauche = self._non()
        while self._courant()[1].lower() == "and":
            self._avancer()
            droite = self._non()
            gauche = (lambda g, d: lambda env: booleen(g(env)) and booleen(d(env)))(gauche, droite)
        return gauche

    def _non(self):
        if self._courant()[1].lower() == "not":
            self._avancer()
            noeud = self._non()
            return lambda env: not booleen(noeud(env))
        return self._comparaison()

    def _comparaison(self):
        gauche = self._somme()
        jeton = self._courant()
        if jeton[1] in ("=", "!=", ">", ">=", "<", "<="):
            self._avancer()
            droite = self._somme()
            return lambda env: _comparer(gauche(env), droite(env), jeton[1])
        return gauche

    def _somme(self):
        gauche = self._produit()
        while self._courant()[1] in ("+", "-"):
            operateur = self._avancer()[1]
            droite = self._produit()
            gauche = _arithmetique(gauche, droite, operateur)
        return gauche

    def _produit(self):
        gauche = self._facteur()
        while self._courant()[1].lower() in ("*", "div", "mod"):
            operateur = self._avancer()[1].lower()
            droite = self._facteur()
            gauche = _arithmetique(gauche, droite, operateur)
        return gauche

    def _facteur(self):
        if self._courant()[1] == "-":
            self._avancer()
            noeud = self._facteur()
            return lambda env: -_en_nombre(noeud(env))
        if self._courant()[1] == "+":
            self._avancer()
            return self._facteur()
        return self._primaire()

    def _primaire(self):
        genre, valeur = self._avancer()
        if genre == "nombre":
            if "." in valeur:
                return lambda env: float(valeur)
            return lambda env: int(valeur)
        if genre == "chaine":
            texte = valeur[1:-1]
            texte = re.sub(r"\\(.)", r"\1", texte)
            return lambda env: texte
        if genre == "variable":
            nom = valeur[2:-1].strip()
            return lambda env: env.champ(nom)
        if genre == "point":
            return lambda env: env.courant
        if valeur == "(":
            noeud = self._ou()
            self._attendre(")")
            return noeud
        if genre == "ident":
            if valeur.lower() == "true":
                return lambda env: True
            if valeur.lower() == "false":
                return lambda env: False
            if self._courant()[1] == "(":
                return self._fonction(valeur)
            raise ErreurExpression(f"Nom inconnu « {valeur} » dans : {self.expression}")
        raise ErreurExpression(
            f"Élément inattendu « {valeur} » dans : {self.expression}"
        )

    def _fonction(self, nom: str):
        nom = nom.lower()
        self._attendre("(")
        arguments = []
        if self._courant()[1] != ")":
            arguments.append(self._ou())
            while self._courant()[1] == ",":
                self._avancer()
                arguments.append(self._ou())
        self._attendre(")")
        return _fonction(nom, arguments, self.expression)


def _comparer(gauche, droite, operateur: str) -> bool:
    if operateur in ("=", "!="):
        g, d = _nombre(gauche), _nombre(droite)
        if g is not None and d is not None:
            egal = g == d
        else:
            egal = _texte(gauche) == _texte(droite)
        return egal if operateur == "=" else not egal
    g, d = _nombre(gauche), _nombre(droite)
    if g is None or d is None:
        g, d = _texte(gauche), _texte(droite)
        if g == "" or d == "":
            return False
    if operateur == ">":
        return g > d
    if operateur == ">=":
        return g >= d
    if operateur == "<":
        return g < d
    return g <= d


def _en_nombre(valeur) -> float:
    nombre = _nombre(valeur)
    return 0.0 if nombre is None else nombre


def _arithmetique(gauche, droite, operateur: str):
    def calcul(env):
        g, d = _en_nombre(gauche(env)), _en_nombre(droite(env))
        if operateur == "+":
            return g + d
        if operateur == "-":
            return g - d
        if operateur == "*":
            return g * d
        if operateur == "div":
            return "" if d == 0 else g / d
        if d == 0:
            return ""
        return g % d
    return calcul


def _decouper(valeur) -> list[str]:
    return _texte(valeur).split()


def _fonction(nom: str, arguments: list, expression: str):
    attendus = {
        "selected": 2, "count-selected": 1, "regex": 2, "contains": 2,
        "starts-with": 2, "ends-with": 2, "string-length": 1, "number": 1,
        "int": 1, "round": (1, 2), "concat": (0, 99), "coalesce": (0, 99),
        "if": 3, "selected-at": 2, "jr:choice-name": 2,
    }
    if nom not in attendus:
        raise ErreurExpression(
            f"Fonction non prise en charge « {nom} » dans : {expression}. "
            "Cette expression sera signalée comme non évaluable."
        )
    attendu = attendus[nom]
    mini, maxi = (attendu, attendu) if isinstance(attendu, int) else attendu
    if not (mini <= len(arguments) <= maxi):
        raise ErreurExpression(
            f"Nombre d'arguments incorrect pour « {nom} » dans : {expression}"
        )

    if nom == "if":
        return lambda env: (
            arguments[1](env) if booleen(arguments[0](env)) else arguments[2](env)
        )
    if nom == "coalesce":
        def coalesce(env):
            for argument in arguments:
                valeur = argument(env)
                if _texte(valeur) != "":
                    return valeur
            return ""
        return coalesce
    if nom == "selected":
        return lambda env: _texte(arguments[1](env)) in _decouper(arguments[0](env))
    if nom == "count-selected":
        return lambda env: len(_decouper(arguments[0](env)))
    if nom == "selected-at":
        def selected_at(env):
            morceaux = _decouper(arguments[0](env))
            index = int(_en_nombre(arguments[1](env)))
            return morceaux[index] if 0 <= index < len(morceaux) else ""
        return selected_at
    if nom == "regex":
        def regex(env):
            motif = _texte(arguments[1](env))
            try:
                return re.search(motif, _texte(arguments[0](env))) is not None
            except re.error as erreur:
                raise ErreurExpression(f"Expression régulière invalide « {motif} » : {erreur}") from erreur
        return regex
    if nom == "contains":
        return lambda env: _texte(arguments[1](env)) in _texte(arguments[0](env))
    if nom == "starts-with":
        return lambda env: _texte(arguments[0](env)).startswith(_texte(arguments[1](env)))
    if nom == "ends-with":
        return lambda env: _texte(arguments[0](env)).endswith(_texte(arguments[1](env)))
    if nom == "string-length":
        return lambda env: len(_texte(arguments[0](env)))
    if nom == "number":
        return lambda env: "" if _nombre(arguments[0](env)) is None else _nombre(arguments[0](env))
    if nom == "int":
        def entier(env):
            nombre = _nombre(arguments[0](env))
            return "" if nombre is None else int(nombre)
        return entier
    if nom == "round":
        def arrondi(env):
            nombre = _nombre(arguments[0](env))
            if nombre is None:
                return ""
            decimales = int(_en_nombre(arguments[1](env))) if len(arguments) > 1 else 0
            return round(nombre, decimales)
        return arrondi
    if nom == "concat":
        return lambda env: "".join(_texte(argument(env)) for argument in arguments)
    # jr:choice-name
    def choix_nom(env):
        valeur = arguments[0](env)
        nom_liste = _texte(arguments[1](env))
        formulaire = env.formulaire
        if formulaire is not None and nom_liste:
            return formulaire.libelle_choix(nom_liste, _texte(valeur))
        return valeur
    return choix_nom


# --- interface publique ----------------------------------------------------

def calculer(expression: str, valeurs: dict, courant=None, formulaire=None):
    """Valeur brute d'une expression (calcul). Lève ErreurExpression si non évaluable."""
    donnees = _Donnees(valeurs, courant, formulaire)
    return _Analyseur(expression, donnees).noeud(donnees)


def evaluer(expression: str, valeurs: dict, courant=None, formulaire=None) -> bool:
    """Résultat booléen (relevant / constraint). Lève ErreurExpression si non évaluable."""
    return booleen(calculer(expression, valeurs, courant, formulaire))


def evaluer_souple(expression: str, valeurs: dict, courant=None, formulaire=None):
    """Renvoie (booléen ou None, message d'erreur ou '')."""
    try:
        return evaluer(expression, valeurs, courant, formulaire), ""
    except ErreurExpression as erreur:
        return None, str(erreur)


def formater_nombre(valeur) -> str:
    """Écrit un nombre sans zéro inutile, pour les cellules texte de l'export."""
    nombre = _nombre(valeur)
    if nombre is None:
        return _texte(valeur)
    if nombre == int(nombre):
        return str(int(nombre))
    return repr(nombre)
