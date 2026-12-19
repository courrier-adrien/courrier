# -*- coding: utf-8 -*-
"""Langue de COURRIER ADRIEN (19/12/2026) : français ou anglais, un seul code.

Le code reste écrit en français. traduire.py entoure les textes affichés de la
copie diffusée (_T, _TF, _TE, _TV, _TN) ; ici, on rend le texte français tel quel, ou
sa traduction (langue_en.py). Un texte sans traduction reste en français.

La langue est choisie une fois au démarrage :
- langue.json du dossier de données ({"langue": "fr" ou "en"}), écrit par le bouton
  FR / EN de la barre du bas ;
- sinon, installation existante (comptes.json présent) : français, rien ne change ;
- sinon, première installation : français si Windows est en français, anglais ailleurs.
"""
import json
import os
import sys

LANGUES = ("fr", "en")
_DOSSIER = os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "COURRIER")
_FICHIER = os.path.join(_DOSSIER, "langue.json")


def _systeme_en_francais():
    try:
        if sys.platform == "win32":
            import ctypes
            # 10 bits de poids faible = langue principale ; 0x0C = français
            return (ctypes.windll.kernel32.GetUserDefaultUILanguage() & 0x3FF) == 0x0C
        return (os.environ.get("LC_ALL") or os.environ.get("LANG") or "").lower().startswith("fr")
    except Exception:
        return True


def _choisir():
    try:
        with open(_FICHIER, encoding="utf-8") as f:
            choix = json.load(f).get("langue")
        if choix in LANGUES:
            return choix
    except Exception:
        pass
    if os.path.exists(os.path.join(_DOSSIER, "comptes.json")):
        choix = "fr"
    else:
        choix = "fr" if _systeme_en_francais() else "en"
    enregistrer(choix)      # fixé : il ne change plus tout seul ensuite
    return choix


def enregistrer(choix):
    """Langue du prochain démarrage. Rend False si le fichier n'a pas pu être écrit."""
    try:
        os.makedirs(_DOSSIER, exist_ok=True)
        provisoire = _FICHIER + ".tmp"
        with open(provisoire, "w", encoding="utf-8") as f:
            json.dump({"langue": choix}, f)
        os.replace(provisoire, _FICHIER)
        return True
    except OSError as e:
        print(f"[LANGUE] Choix non enregistré : {e}")
        return False


langue = _choisir()
_D = {}
if langue == "en":
    try:
        from langue_en import TEXTES as _D
    except Exception as e:
        print(f"[LANGUE] Traduction anglaise introuvable, retour au français : {e}")
        langue = "fr"
print(f"[LANGUE] {langue}, {len(_D)} textes traduits")


class _DeuxLangues(str):
    """Texte affiché qui se reconnaît aussi en français (valeur enregistrée avant le
    changement de langue, fichier .xlsx ou .csv français...)."""
    __slots__ = ("_fr",)

    def __new__(cls, traduit, francais):
        s = str.__new__(cls, traduit)
        s._fr = francais
        return s

    def __eq__(self, autre):
        return str.__eq__(self, autre) is True or self._fr == autre

    def __ne__(self, autre):
        return not self.__eq__(autre)

    __hash__ = str.__hash__

    def __reduce__(self):
        return (str, (str.__str__(self),))


class _Nom(_DeuxLangues):
    """Jour ou mois, reconnu dans l'autre langue et sans tenir compte des majuscules
    (agenda .xlsx enregistré avant un changement de langue)."""
    __slots__ = ()

    def __eq__(self, autre):
        return isinstance(autre, str) and str.lower(autre) in (str.lower(self), str.lower(self._fr))

    def __ne__(self, autre):
        return not self.__eq__(autre)

    __hash__ = str.__hash__


class _NomAnglais(_Nom):
    """En anglais, toujours une majuscule (« Monday », « March »), même là où le code
    écrit .lower()."""
    __slots__ = ()

    def lower(self):
        return str.capitalize(self)


def _T(texte, anglais=None):
    """Texte affiché. anglais : traduction propre à cet endroit (mots ambigus)."""
    if langue == "fr":
        return texte
    return anglais if anglais is not None else _D.get(texte, texte)


def _TF(modele, *valeurs):
    """Texte à trous : « {0} mail(s) »."""
    return (_D.get(modele) or modele).format(*valeurs)


def _TE(texte, anglais=None):
    """Texte comparé à ce qui est affiché ou enregistré : accepté dans les deux langues."""
    return texte if langue == "fr" else _DeuxLangues(_T(texte, anglais), texte)


def _TV(texte):
    """Début ou fin de texte (startswith / endswith) : les deux langues."""
    return texte if langue == "fr" else (_T(texte), texte)


def _TN(texte, anglais):
    """Nom de jour ou de mois de l'agenda."""
    return _Nom(texte, anglais) if langue == "fr" else _NomAnglais(anglais, texte)


def _TM(cles):
    """Mois lus dans un .xlsx : noms anglais reconnus en plus des français."""
    for i, nom in enumerate(("JANUARY", "FEBRUARY", "MARCH", "APRIL", "MAY", "JUNE", "JULY", "AUGUST",
                             "SEPTEMBER", "OCTOBER", "NOVEMBER", "DECEMBER"), 1):
        cles[nom] = i
    return cles
