# -*- coding: utf-8 -*-
"""AGENDA de COURRIER.

Vues JOUR, SEMAINE, SEMAINES, MOIS, ANNÉE et PLANNING, compteurs, tâches et notes.
Données : un fichier .json par agenda dans DOSSIER_APP/AGENDAS (AGENDA.json), copies
datées dans AGENDAS/SAUVEGARDES. Une fiche par jour : voir la classe Rangement. Les
agendas d'avant le 22/12/2026 sont convertis à l'ouverture (convertir_en_fiches).
"""
from langue import _T, _TF, _TE, _TV, _TN, _TM, langue as _LANGUE  # [LANGUE] traduire.py
import bisect
import calendar
from html import escape as ech_html
import copy
import functools
import importlib
import json
import math
import os
import re
import shutil
import sys
import threading
import time
from collections import Counter
from datetime import date, datetime, timedelta

from PySide6.QtCore import Qt, Signal, QObject, QRectF, QTimer, QPointF, QPoint, QRect, QEvent
from PySide6.QtGui import (QColor, QFont, QPainter, QPen, QPixmap, QIcon,
                           QKeySequence, QShortcut, QFontMetrics,
                           QTextLayout, QTextOption)
from PySide6.QtWidgets import (QDialog, QWidget, QVBoxLayout, QHBoxLayout,
                               QPushButton, QLabel, QTableWidget,
                               QTableWidgetItem, QStackedWidget, QMenu,
                               QMessageBox, QAbstractItemView, QScrollBar, QScrollArea,
                               QFrame, QLineEdit,
                               QColorDialog, QSizePolicy, QCalendarWidget, QApplication,
                               QToolButton, QComboBox, QCheckBox, QDateEdit,
                               QPlainTextEdit, QGridLayout, QHeaderView)
from PySide6.QtCore import QDate

# [AGENDA-NOTES-CATEGORIES] COURRIER recharge ce module à chaque ouverture de l'AGENDA :
# notes_ag suit, sinon l'ancien resterait en mémoire jusqu'au redémarrage
# [AGENDA-DANS-LA-BUILD] 18/12 : pas dans l'exe (modules embarqués, rien à relire)
if "notes_ag" in sys.modules and not getattr(sys, "frozen", False):
    importlib.reload(sys.modules["notes_ag"])

FICHIER = "agenda_complet.json"
FICHIER_FENETRE = "agenda_complet_fenetre.json"
DOSSIER_SAUVEGARDES = "agenda_complet_sauvegardes"      # ancien emplacement (avant le 09/12)
DOSSIER_AGENDAS = "AGENDAS"
SOUS_SAUVEGARDES = _T('SAUVEGARDES')
NOM_DEFAUT = "AGENDA.json"
VERSION_FICHIER = 3                  # 2 : fiches ; 3 : compteurs autonomes
MARQUE_XLSX = "AGENDA COURRIER"       # titre des .xlsx enregistrés par l'agenda
NB_SAUVEGARDES = 20                   # copies datées gardées dans SAUVEGARDES
NB_SAUVEGARDES_MENU = 10              # proposées par REVENIR À UNE SAUVEGARDE (RÉGLAGES AGENDA)
COPIE_TOUTES_LES_S = 3600             # au plus une copie par heure pendant le travail
DUREE_MESSAGE_SAUVEGARDE_MS = 2500    # « ✓ Agenda sauvegardé », comme TABLEUR et TEXTE
DUREE_MESSAGE_REGLAGES_MS = 1500      # « ✓ Réglages enregistrés »

_FERIES = {}


def jours_feries(an):
    """[AGENDA-REPOS-FERIES] 17/12 (demandé) : les 11 jours fériés français de
    l'année (Pâques par l'algorithme de Meeus) ; ces jours-là, pas de repos."""
    if an not in _FERIES:
        a, b, c = an % 19, an // 100, an % 100
        d, e = b // 4, b % 4
        g = (8 * b + 13) // 25
        h = (19 * a + b - d - g + 15) % 30
        i, k = c // 4, c % 4
        l = (32 + 2 * e + 2 * i - h - k) % 7
        m = (a + 11 * h + 19 * l) // 433
        mois = (h + l - 7 * m + 90) // 25
        paques = date(an, mois, (h + l - 7 * m + 33 * mois + 19) % 32)
        _FERIES[an] = {date(an, 1, 1), paques + timedelta(1), date(an, 5, 1), date(an, 5, 8),
                       paques + timedelta(39), paques + timedelta(50), date(an, 7, 14),
                       date(an, 8, 15), date(an, 11, 1), date(an, 11, 11), date(an, 12, 25)}
    return _FERIES[an]


def _date_sauvegarde(chemin):
    """datetime d'une copie, d'après son nom (AAAA-MM-JJ_HH-MM-SS ou ancien AAAAMMJJ[_HHMMSS])."""
    nom = os.path.splitext(os.path.basename(chemin))[0]
    for motif, fmt in ((r"(\d{4}-\d\d-\d\d_\d\d-\d\d-\d\d)$", "%Y-%m-%d_%H-%M-%S"),
                       (r"(\d{8}_\d{6})$", "%Y%m%d_%H%M%S"), (r"(\d{8})$", "%Y%m%d")):
        m = re.search(motif, nom)
        if m:
            try:
                return datetime.strptime(m.group(1), fmt)
            except ValueError:
                pass
    return datetime.fromtimestamp(os.path.getmtime(chemin))


def libelle_sauvegarde(chemin):
    d = _date_sauvegarde(chemin)
    return _TF('{0} à {1}', f"""{d:%d/%m/%Y}""", f"""{d:%H:%M}""") if (d.hour, d.minute, d.second) != (0, 0, 0) else f"{d:%d/%m/%Y}"


def dossier_agendas(dossier_app):
    return os.path.join(dossier_app, DOSSIER_AGENDAS)


def preparer_dossier_agendas(dossier_app):
    """Crée AGENDAS ; la première fois, y recopie agenda_complet.json (→ AGENDA.json)
    et ses sauvegardes. L'ancien fichier est seulement renommé, jamais supprimé."""
    d = dossier_agendas(dossier_app)
    os.makedirs(os.path.join(d, SOUS_SAUVEGARDES), exist_ok=True)
    ancien = os.path.join(dossier_app, FICHIER)
    nouveau = os.path.join(d, NOM_DEFAUT)
    if os.path.exists(ancien) and not os.path.exists(nouveau):
        shutil.copy2(ancien, nouveau)
        anc_s = os.path.join(dossier_app, DOSSIER_SAUVEGARDES)
        if os.path.isdir(anc_s):
            for f in os.listdir(anc_s):
                if f.startswith("agenda_complet_") and f.endswith(".json"):
                    cible = os.path.join(d, SOUS_SAUVEGARDES, "AGENDA_" + f[len("agenda_complet_"):])
                    if not os.path.exists(cible):
                        shutil.copy2(os.path.join(anc_s, f), cible)
        os.replace(ancien, ancien + ".avant_AGENDAS")
    return d


# [VERSION-SANS-TABLEUR] 18/12/2026 (demandé) : True dans la version des utilisateurs
# (mis par COURRIER, AGENDA_TABLEUR_DISPONIBLE False) : agenda neuf sans les compteurs
# de l'auteur, années créées sans question
VERSION_UTILISATEURS = False


def planning_disponible():
    """[AGENDA-PLANNING] 22/12/2026 (demandé) : pour tous les utilisateurs."""
    return True


COMPTEURS = []                       # [(identifiant, nom)] de l'agenda ouvert (appliquer_compteurs)
COLS_COMPTEURS = []
JOURS = [_TN('lundi', 'Monday'), _TN('mardi', 'Tuesday'), _TN('mercredi', 'Wednesday'), _TN('jeudi', 'Thursday'), _TN('vendredi', 'Friday'), _TN('samedi', 'Saturday'), _TN('dimanche', 'Sunday')]
MOIS = [_TN('JANVIER', 'JANUARY'), _TN('FÉVRIER', 'FEBRUARY'), _TN('MARS', 'MARCH'), _TN('AVRIL', 'APRIL'), _TN('MAI', 'MAY'), _TN('JUIN', 'JUNE'), _TN('JUILLET', 'JULY'), _TN('AOÛT', 'AUGUST'),
        _TN('SEPTEMBRE', 'SEPTEMBER'), _TN('OCTOBRE', 'OCTOBER'), _TN('NOVEMBRE', 'NOVEMBER'), _TN('DÉCEMBRE', 'DECEMBER')]
ABREV = (_T(["Ja", "Fé", "Ma", "Av", "Ma", "Jn", "Jl", "Ao", "Se", "Oc", "No", "Dé"], ['Ja', 'Fe', 'Mr', 'Ap', 'My', 'Jn', 'Jl', 'Au', 'Se', 'Oc', 'No', 'De']))
COULEURS_COMPTEURS = {}              # {identifiant: (fond, texte)}
OR, BLE, MARRON = "#DAA520", "#F5DEB3", "#CD853F"
# [AGENDA-REPOS] 09/12 : demi-journées de repos de la semaine (fenêtre RÉGLAGES)
COULEUR_REPOS_DEFAUT = "#C0C0C0"
COULEUR_FOND_AUJ_DEFAUT = "#4A3A10"     # [AGENDA-JOUR-ACTUEL] brun doré foncé
# [AGENDA-LIGNE-JOURNEE] bleus, pour ne pas confondre avec l'or du jour actuel
COULEUR_CADRE_JOURNEE_DEFAUT, COULEUR_FOND_JOURNEE_DEFAUT = "#4682B4", "#16324A"
COULEUR_MINICAL_DEFAUT = "#CC2222"      # [AGENDA-MINICAL-REPOS] le rouge d'avant
# [SANS-COULEUR] 19/12/2026 (demandé) : « SANS COULEUR » dans tous les choix de couleurs. Une
# catégorie garde quand même un code (c'est lui qui la reconnaît, ici comme sur le téléphone) :
# un gris presque identique au fond sombre, différent pour chaque catégorie de l'agenda.
SANS_COULEUR = _T('SANS COULEUR')
SANS_COULEUR_LIGNE = "#2E2E2E"          # tâches, notes, produits, compteurs : le fond ordinaire des lignes
SANS_COULEUR_REPOS = "#202020"
SANS_COULEUR_AGENDA = [f"#2{a}2{b}2{c}" for a in "123" for b in "123" for c in "123"]
_CODES_SANS_COULEUR = frozenset([SANS_COULEUR_LIGNE, SANS_COULEUR_REPOS] + SANS_COULEUR_AGENDA)


def _code_couleur(v):
    """Vrai pour un code « #RRGGBB »."""
    return isinstance(v, str) and re.fullmatch(r"#[0-9A-Fa-f]{6}", v) is not None


def est_sans_couleur(bg):
    return str(bg or "").upper() in _CODES_SANS_COULEUR


# ── [AGENDA-COMPTEURS-REGLABLES] 15/12/2026 (demandé) : la rubrique CONGÉS des
# RÉGLAGES devient COMPTEURS. Chaque compteur : nom, couleur de carte, total par
# période facultatif (avec un total = décompteur), carte affichée ou non.
# donnees["compteurs"] = [{"col", "nom", "titre"?, "bg", "fg", "total"?, "carte"?, "periode"?,
# "unite"?, "tel"?}]. « col » : simple étiquette (J, K, S1…), la même sur le téléphone ; elle ne
# veut rien dire. « titre » : seulement s'il diffère du nom ; « tel » : étiquette provisoire
# donnée par le téléphone. COMPTEURS, COLS_COMPTEURS et COULEURS_COMPTEURS sont mis à jour sur
# place (appliquer_compteurs).
COULEURS_NOUVEAUX = ["#99CCFF", "#FF99CC", "#CCFFCC", "#FFCC99", "#C0C0C0", "#99CC00", "#FF8080"]


def texte_sur(bg):
    """Noir ou blanc, selon que le fond est clair ou foncé."""
    try:
        r, g, b = int(bg[1:3], 16), int(bg[3:5], 16), int(bg[5:7], 16)
    except (TypeError, ValueError):
        return "#000000"
    return "#000000" if (r * 299 + g * 587 + b * 114) / 1000 >= 140 else "#FFFFFF"


def texte_sur_carte(bg):
    """Cartes de compteurs : noir, sauf sur un fond foncé (luminosité < 90)."""
    c = QColor(bg or "")
    if not c.isValid():
        return "#000000"
    return "#000000" if c.lightness() >= 90 else "#FFFFFF"


def lire_total(v):
    """Total par an : nombre ≥ 0 (virgule acceptée) ou None."""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    try:
        v = float(str(v).replace(",", ".").strip())
    except (TypeError, ValueError):
        return None
    if v < 0:
        return None
    return int(v) if v.is_integer() else v


def compteurs_de(donnees):
    """Liste des compteurs de l'agenda (voir [AGENDA-COMPTEURS-REGLABLES])."""
    res = []
    for e in (donnees or {}).get("compteurs") or []:
        col = e.get("col")
        if not col:
            continue
        e = dict(e)
        e["nom"] = e.get("nom") or e.get("titre") or col
        if not e.get("bg"):
            e["bg"] = "#C0C0C0"
        # 17/12 (demandé) : texte noir sur l'orange de HEURES (cartes du haut, fiche du
        # jour, liste) ; blanc seulement sur un fond vraiment foncé (bleu marine)
        e["fg"] = texte_sur_carte(e["bg"])
        t = lire_total(e.get("total"))
        if t is None:
            e.pop("total", None)
        else:
            e["total"] = t
        res.append(e)
    return res


def retirer_nombres_compteur(lignes, col):
    """[AGENDA-SUPPRIMER-TOUS-COMPTEURS] 19/12/2026 (demandé) : tout compteur se supprime, avec ses nombres de
    toutes les années. La liste donnees["compteurs"] est à mettre à jour par l'appelant."""
    for l in lignes:
        Rangement.retirer_compteur(l, col)


def evenements_recus(base, col):
    """[COMPTEUR-RECU-EVENEMENTS] 26/12/2026 (signalé) : les évènements créés à la réception de ce compteur
    partagé, [(ligne, demi)] ; jamais ceux de l'utilisateur, même s'ils portent un nombre de ce compteur."""
    res = []
    for l in base.lignes:
        demis = Rangement.recus(l, col)
        res += [(l, "J")] if len(demis) == 2 and not _partagee(l) else [(l, x) for x in demis]
    return res


def supprimer_evenements_recus(base, col):
    """Les retire comme la croix de l'agenda ; une ligne ajoutée restée sans texte part aussi."""
    for l, demi in evenements_recus(base, col):
        _retirer_evenement(base, {"ligne": l["id"], "demi": demi})
        if Rangement.vide(l):
            Rangement.effacer_nombres(l, list(COLS_COMPTEURS))
            if not Rangement.du_jour(l):
                base.supprimer(l)


def etiquette_neuve(liste):
    """Étiquette d'un compteur ajouté : la première libre de S1, S2…"""
    prises, n = {e["col"] for e in liste}, 1
    while f"S{n}" in prises:
        n += 1
    return f"S{n}"


def appliquer_compteurs(donnees):
    """Met COMPTEURS, COLS_COMPTEURS et COULEURS_COMPTEURS à jour pour cet agenda."""
    liste = compteurs_de(donnees)
    COMPTEURS[:] = [(e["col"], e["nom"]) for e in liste]
    COLS_COMPTEURS[:] = [e["col"] for e in liste]
    COULEURS_COMPTEURS.clear()
    COULEURS_COMPTEURS.update({e["col"]: (e["bg"], e["fg"]) for e in liste})


def titre_compteur(donnees, col):
    """Titre du compteur dans la fiche du jour, la fenêtre Évènement et l'export .xlsx."""
    e = next((e for e in (donnees or {}).get("compteurs") or [] if e.get("col") == col), {})
    return e.get("titre") or e.get("nom") or col


# ───────────────────────────── outils ─────────────────────────────

def _flag(f):
    return f.value if hasattr(f, "value") else int(f)


def _separateur_decimal():
    """[AGENDA-DECIMALE-WINDOWS] 22/12/2026 (demandé) : virgule ou point, comme dans les
    paramètres régionaux de Windows ; la virgule si on ne peut pas les lire."""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Control Panel\International") as k:
            return str(winreg.QueryValueEx(k, "sDecimal")[0]).strip() or ","
    except (ImportError, OSError):
        return ","


SEP_DECIMAL = _separateur_decimal()


def fmt_nombre(v):
    """0.5 → « 0,5 » (ou « 0.5 », selon Windows), 23.0 → « 23 »."""
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        return "" if v is None else str(v)
    v = round(float(v), 2)
    if v.is_integer():
        return str(int(v))
    return (f"{v:.2f}".rstrip("0").rstrip(".")).replace(".", SEP_DECIMAL)


# [AGENDA-KM-SANS-VIRGULE] 19/12/2026 (demandé) : les kilomètres s'affichent sans décimales (« 1700 / 1365 ») ;
# la valeur tapée reste exacte, et se revoit entière dans la fenêtre de saisie.
def est_km(e):
    """Compteur en km : son unité, ou « KM » dans son nom s'il n'a pas d'unité."""
    u = e.get("unite") or ""
    return u == "km" or (not u and re.search(r"\bkms?\b", e.get("nom") or "", re.I) is not None)


def fmt_compteur(v, e):
    """fmt_nombre pour le compteur e (entrée de compteurs_de)."""
    if est_km(e) and isinstance(v, (int, float)) and not isinstance(v, bool):
        v = round(v)
    t = fmt_nombre(v)
    if (e.get("unite") or "") == "€" and re.search(re.escape(SEP_DECIMAL) + r"\d$", t):     # [AGENDA-EURO-CARTES] 21,5 → 21,50
        t += "0"
    return t


def avec_euro(texte, e):
    """[AGENDA-EURO-CARTES] 21/12/2026 (demandé) : un compteur en € montre son € sur sa carte ;
    les autres unités n'y figurent toujours pas (demandé le 17/12)."""
    return f"{texte} €" if (e.get("unite") or "") == "€" and texte not in ("", None) else texte


def lire_nombre(texte):
    """« 0,5 » → 0.5 ; texte non numérique gardé tel quel ; vide → None."""
    t = (texte or "").strip()
    if not t:
        return None
    try:
        n = float(t.replace(",", ".").replace(" ", ""))
        return int(n) if n.is_integer() else n
    except ValueError:
        return t


def fmt_valeur(v, col):
    if v is None:
        return ""
    if col in COLS_COMPTEURS:
        return fmt_nombre(v)
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


_RE_HEURES = re.compile(r"^\s*(\d{1,2})(?:\s*[.,:hH]\s*(\d{1,2}))?\s*"
                        r"(?:[-–à]\s*(\d{1,2})(?:\s*[.,:hH]\s*(\d{1,2}))?)?\s*$")


def lire_heures(texte):
    """« 9.30 -10.30 » → (570, 630) ; « 14 » → (840, None) ; « H » → (None, None).
    « 9.3 » vaut 9 h 30 (comme dans le .xlsx)."""
    m = _RE_HEURES.match(str(texte or ""))
    if not m:
        # [AGENDA-HEURE-TAPEE] 10/12 : l'heure est gardée telle que tapée
        # (« 1800 », « 18h », « 09:00 – 10h30 »…) : on la relit comme à la saisie
        morceaux = re.split(r"\s*[-–à]\s*", str(texte or "").strip(), maxsplit=1)
        deb = lire_heure_saisie(morceaux[0])
        fin = lire_heure_saisie(morceaux[1]) if len(morceaux) > 1 else None
        if deb is None or (len(morceaux) > 1 and fin is None):
            return None, None
        return deb, (fin if fin is not None and fin > deb else None)

    def _min(h, mn):
        if h is None:
            return None
        h = int(h)
        mn = (mn or "0")
        mn = int(mn) * (10 if len(mn) == 1 else 1)
        if h > 23 or mn > 59:
            return None
        return h * 60 + mn
    deb = _min(m.group(1), m.group(2))
    fin = _min(m.group(3), m.group(4))
    if fin is not None and deb is not None and fin <= deb:
        fin = None
    return deb, fin


def sans_html(texte):
    """[SECURITE-TEXTE-QT] 18/12/2026 (audit) : texte libre pour une info-bulle ou un message. Qt
    prend pour du HTML un texte qui contient une balise (une image pourrait faire lire un chemin
    réseau). Sans « < » : inchangé."""
    texte = str(texte or "")
    if "<" not in texte:
        return texte
    return "<span>" + ech_html(texte).replace("\n", "<br>") + "</span>"


def fmt_heure(mn):
    if mn is None:
        return ""
    return f"{mn // 60}.{mn % 60:02d}" if mn % 60 else f"{mn // 60}"


def nuances_vue(fond):
    """[AGENDA-COULEURS-VUES] (bandeau des jours, traits) assortis au fond choisi d'une vue."""
    if fond.lower() == "#1e1e1e":
        return "#1a1a1a", "#333333"
    return fond, "#8A8A8A" if couleur_texte_auto(fond) == "#000000" else "#5A5A5A"


def couleur_texte_auto(bg):
    """[TEXTE-AUTO-CONTRASTE] 13/12 (demandé) : noir sur les teintes claires, blanc
    sur les sombres, en gardant celui des deux qui contraste le plus (calcul des
    normes d'accessibilité). Avant : blanc sur l'orange #FF6600, le rouge, le rose."""
    c = QColor(bg or "#FFFFFF")

    def lin(v):
        v /= 255
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    lum = 0.2126 * lin(c.red()) + 0.7152 * lin(c.green()) + 0.0722 * lin(c.blue())
    return "#000000" if (lum + 0.05) / 0.05 >= 1.05 / (lum + 0.05) else "#FFFFFF"


# ───────────────────────────── rangement ─────────────────────────────

class _AncienFormat:
    """Agendas d'avant le 22/12/2026 (« lignes » et cases D à I) : lecture seule, pour
    convertir_en_fiches (mise à jour des utilisateurs, sauvegardes datées d'avant)."""

    DEMIS = {"M": ("D", "E", "F"), "A": ("G", "H", "I")}      # heure, titre, lieu
    # compteurs d'un agenda qui n'a jamais eu de liste
    COMPTEURS = (("J", _T('HEURES', 'HOURS'), "#FF6600"), ("K", "C", "#FFFF00"), ("L", _T('FRAIS', 'EXPENSES'), "#000080"),
                 ("M", _T('COMPTEUR 4', 'COUNTER 4'), "#FFCC00"), ("N", _T('COMPTEUR 5', 'COUNTER 5'), "#CC99FF"), ("O", "KM", "#FF9900"))
    # colonnes : ce que les compteurs autonomes remplacent, et des restes de présentation
    CLES = ("colonnes_sup", "ordre_colonnes", "colonnes_cachees", "titres_colonnes", "conges",
            "largeurs", "largeurs_auto", "formats", "types", "source", "importe_le")

    @classmethod
    def compteurs(cls, d):
        """Liste autonome des compteurs, d'après la liste et les réglages de colonnes."""
        titres = {c: n for c, n, _bg in cls.COMPTEURS}
        sup = {c["id"]: c for c in d.get("colonnes_sup") or [] if c.get("compteur")}
        titres.update({i: c.get("titre", "") for i, c in sup.items()})
        titres.update({c: t for c, t in (d.get("titres_colonnes") or {}).items() if c in titres})
        liste = d.get("compteurs")
        if liste is None:
            quota = lire_total((d.get("conges") or {}).get("annuel"))
            liste = [{"col": c, "nom": titres[c], "bg": bg} for c, _n, bg in cls.COMPTEURS]
            if quota is not None:
                liste[1].update(nom=_T('Congés'), total=quota)
        res = []
        for e in liste:
            col = e.get("col")
            if col not in titres:
                continue                      # colonne supprimée entre-temps
            e = dict(e)
            e["nom"] = e.get("nom") or titres[col] or col
            e["bg"] = e.get("bg") or next((bg for c, _n, bg in cls.COMPTEURS if c == col), "#C0C0C0")
            if titres[col] and titres[col] != e["nom"]:
                e["titre"] = titres[col]
            if sup.get(col, {}).get("tel"):
                e["tel"] = sup[col]["tel"]
            res.append(e)
        return compteurs_de({"compteurs": res})

    @staticmethod
    def _case(l, col):
        return (l.get("c") or {}).get(col) or {}

    @classmethod
    def _texte(cls, l, col):
        v = cls._case(l, col).get("v")
        return "" if v is None else fmt_valeur(v, col).strip()

    @classmethod
    def textes(cls, l, demi):
        """(heure, titre, lieu) écrits, "" si rien."""
        return tuple(cls._texte(l, col) for col in cls.DEMIS[demi])

    @classmethod
    def ecrite(cls, l, demi):
        return any(cls.textes(l, demi)[1:])

    @classmethod
    def fond(cls, l, demi):
        _h, t, lieu = (cls._case(l, col) for col in cls.DEMIS[demi])
        return t.get("bg") or lieu.get("bg")

    @classmethod
    def couleur_texte(cls, l, demi):
        _h, t, lieu = (cls._case(l, col) for col in cls.DEMIS[demi])
        return t.get("fg") or lieu.get("fg")

    @classmethod
    def gras(cls, l, demi):
        _h, ct, cl = cls.DEMIS[demi]
        return bool(cls._case(l, ct if cls._texte(l, ct) else cl).get("b"))

    @classmethod
    def fonds(cls, l, demi):
        return [cls._case(l, col).get("bg") for col in cls.DEMIS[demi]]

    @staticmethod
    def infos(l, demi):
        return (l.get("ev") or {}).get(demi) or {}

    @staticmethod
    def parts(l):
        p = l.get("parts")
        return p if isinstance(p, dict) else None


class Rangement:
    """[AGENDA-NOUVEAU-RANGEMENT] 22/12/2026 (demandé). SEUL endroit qui sait comment une
    fiche du jour est écrite dans AGENDA.json : vues, compteurs, rappels, synchro et export passent
    par ici. demi : "M" matin, "A" après-midi. col : identifiant d'un compteur.
      {"id": 12, "date": "2026-12-14", "jour": 1,
       "matin": {"heure": "9-12", "titre": "…", "lieu": "…", "fond": "#FF6600", "texte": "#FFFFFF",
                 "gras": 1, "infos": {série, rappel, son, description, taille…}},
       "aprem": {…}, "compteurs": {"J": 1}, "parts": {…}}
    Ce qui est vide n'est pas écrit. « J », « S1 »… : identifiants des compteurs, connus du téléphone."""

    CLE = "fiches"                                            # la liste, dans AGENDA.json
    DEMIS = {"M": "matin", "A": "aprem"}

    # ── lecture ──
    @staticmethod
    def demis(demi):
        """« J » (journée) = les deux demi-journées."""
        return ("M", "A") if demi == "J" else (demi,)

    @classmethod
    def fiches(cls, donnees):
        """Toutes les fiches d'un fichier d'agenda ; un ancien fichier est converti en mémoire."""
        if cls.CLE not in donnees and donnees.get("lignes"):
            donnees = convertir_en_fiches(donnees)[0]
        cls.reparer_matins(donnees)
        return donnees.get(cls.CLE) or []

    @classmethod
    def reparer_matins(cls, donnees):
        """[AGENDA-MATIN-ANGLAIS] 22/12/2026 : la version 1.122 en anglais rangeait le matin sous
        « morning » (clé traduite par erreur). Remis sous « matin », sans rien perdre."""
        liste = donnees.get(cls.CLE)
        if not isinstance(liste, list) or not any("morning" in l for l in liste):
            return
        ident = max((l.get("id") or 0 for l in liste), default=0)
        neuve = []
        for l in liste:
            neuve.append(l)
            if "morning" not in l:
                continue
            ev, la = l.pop("morning"), l.get(cls.DEMIS["M"]) or {}
            if not (la.get("titre") or la.get("lieu") or la.get("heure")):
                l[cls.DEMIS["M"]] = ev
            elif ev.get("titre") or ev.get("lieu") or ev.get("heure"):
                ident += 1          # les deux sont remplis : une fiche de plus le même jour
                neuve.append({**cls.neuve_ajoutee(ident, l["date"], None, None), cls.DEMIS["M"]: ev})
        liste[:] = neuve

    @staticmethod
    def du_jour(l):
        """La fiche qui porte la date (une par jour) ; les autres sont ajoutées dessous."""
        return bool(l.get("jour"))

    @classmethod
    def _ev(cls, l, demi):
        return l.get(cls.DEMIS[demi]) or {}

    @classmethod
    def _ev_ecrit(cls, l, demi):
        return l.setdefault(cls.DEMIS[demi], {})

    @staticmethod
    def _mettre(ev, cle, v):
        if v:
            ev[cle] = v
        else:
            ev.pop(cle, None)

    @classmethod
    def textes(cls, l, demi):
        """(heure, titre, lieu) écrits, "" si rien."""
        ev = cls._ev(l, demi)
        return ev.get("heure", ""), ev.get("titre", ""), ev.get("lieu", "")

    @classmethod
    def heure(cls, l, demi):
        return cls._ev(l, demi).get("heure", "")

    @classmethod
    def ecrite(cls, l, demi):
        """Un titre ou un lieu est écrit (une heure seule ne compte pas)."""
        return any(cls.textes(l, demi)[1:])

    @classmethod
    def vide(cls, l):
        """Ni titre ni lieu, matin et après-midi."""
        return not (cls.ecrite(l, "M") or cls.ecrite(l, "A"))

    @classmethod
    def sans_rien(cls, l):
        """Aucun texte, aucune heure, aucun nombre, aucune information d'évènement."""
        return not (l.get("compteurs") or any(any(cls.textes(l, x)) or cls.infos(l, x) for x in cls.DEMIS))

    @classmethod
    def couleurs(cls, l, demi):
        """(fond du titre, texte du titre, fond du lieu, texte du lieu) : un évènement n'a qu'une couleur."""
        ev = cls._ev(l, demi)
        return (ev.get("fond"), ev.get("texte")) * 2

    @classmethod
    def fond(cls, l, demi):
        return cls._ev(l, demi).get("fond")

    @classmethod
    def couleur_texte(cls, l, demi):
        return cls._ev(l, demi).get("texte")

    @classmethod
    def gras(cls, l, demi):
        return bool(cls._ev(l, demi).get("gras"))

    @classmethod
    def fonds(cls, l, demi=None):
        """Fond de la demi-journée, ou des deux."""
        return [cls.fond(l, x) for x in (demi or "MA")]

    @classmethod
    def couleur_carte(cls, l):
        """Liseré de la carte (fiche du jour) : la couleur du premier évènement écrit."""
        for k in (1, 0):                                      # un titre, sinon une heure
            for x in cls.DEMIS:
                if cls.textes(l, x)[k]:
                    return cls.fond(l, x) or cls.fond(l, "M")
        return cls.fond(l, "M")

    @classmethod
    def infos(cls, l, demi):
        """Informations de l'évènement (série, rappel, son, description, taille…) ; lecture seule."""
        return cls._ev(l, demi).get("infos") or {}

    @classmethod
    def toutes_infos(cls, l):
        """{demi: informations} des évènements qui en ont ; lecture seule."""
        return {x: cls.infos(l, x) for x in cls.DEMIS if cls.infos(l, x)}

    @staticmethod
    def nombre(l, col):
        """Nombre d'un compteur sur cette fiche, None s'il n'y en a pas."""
        v = (l.get("compteurs") or {}).get(col)
        return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None

    @staticmethod
    def parts(l):
        """[AGENDA-NOMBRES-PAR-EVENEMENT] {col: part de l'après-midi}, None si jamais fixées."""
        p = l.get("parts")
        return p if isinstance(p, dict) else None

    @classmethod
    def ligne_export(cls, l, compteurs, couleur_jour):
        """Une ligne du .xlsx exporté : mois, jour, numéro, matin (3), après-midi (3), compteurs.
        Chaque case : (valeur, fond, couleur du texte, gras, centrée ?)."""
        d = date.fromisoformat(l["date"])
        dates = (ABREV[d.month - 1], JOURS[d.weekday()], d.day) if cls.du_jour(l) else (None,) * 3
        res = [(v, couleur_jour or "#339966", None, True, True) for v in dates]
        for x in cls.DEMIS:
            res += [(v or None, cls.fond(l, x), cls.couleur_texte(l, x), cls.gras(l, x), k == 0)
                    for k, v in enumerate(cls.textes(l, x))]
        return res + [((l.get("compteurs") or {}).get(e["col"]), e["bg"], None, True, True) for e in compteurs]

    # ── écriture ──
    @classmethod
    def ecrire(cls, l, demi, heure, ev, infos):
        """Écrit un évènement sur une demi-journée : textes, gras, couleurs, informations."""
        e = cls._ev_ecrit(l, demi)
        for cle, v in zip(("heure", "titre", "lieu"), (heure, ev["titre"], ev["lieu"])):
            cls._mettre(e, cle, str(v or "").strip())
        if "gras" in ev:                                      # [AGENDA-GRAS]
            cls._mettre(e, "gras", 1 if ev["gras"] else 0)
        if ev.get("bg"):
            e["fond"] = ev["bg"]
        if ev.get("fg"):                                      # [AGENDA-COULEUR-TEXTE] choisie à la saisie
            e["texte"] = ev["fg"]
        elif ev.get("bg"):
            cls._mettre(e, "texte", "#FFFFFF" if couleur_texte_auto(ev["bg"]) == "#FFFFFF" else None)
        if infos:
            cls.poser_infos(l, demi, infos)

    @classmethod
    def effacer(cls, l, demi, fond=None):
        """Efface textes et couleur de texte ; fond : la couleur que prend la demi-journée (None = la sienne)."""
        e = cls._ev_ecrit(l, demi)
        for cle in ("heure", "titre", "lieu", "texte"):
            e.pop(cle, None)
        if fond:
            e["fond"] = fond

    @classmethod
    def effacer_contenu(cls, l):
        """Plus aucun texte ni nombre (couleurs gardées)."""
        for x in cls.DEMIS:
            for cle in ("heure", "titre", "lieu"):
                cls._ev(l, x).pop(cle, None)
        l.pop("compteurs", None)

    @classmethod
    def habiller(cls, l, demi, fg=None, gras=None):
        """Couleur du texte ("" = automatique : retirée) et gras ; None = inchangé."""
        e = cls._ev_ecrit(l, demi)
        if fg is not None:
            cls._mettre(e, "texte", fg)
        if gras is not None:
            cls._mettre(e, "gras", 1 if gras else 0)

    @classmethod
    def poser_infos(cls, l, demi, infos):
        """Remplace les informations de l'évènement ; vides = retirées."""
        cls._mettre(cls._ev_ecrit(l, demi), "infos", dict(infos or {}))

    @classmethod
    def retirer_info(cls, l, demi, cle):
        cls.infos(l, demi).pop(cle, None)

    @staticmethod
    def poser_parts(l, parts):
        if parts is None:
            l.pop("parts", None)
        else:
            l["parts"] = parts

    @classmethod
    def poser_nombre(cls, l, col, v):
        """Écrit le nombre d'un compteur ; None l'efface."""
        if v is None:
            cls.effacer_nombres(l, (col,))
        else:
            l.setdefault("compteurs", {})[col] = v

    @staticmethod
    def effacer_nombres(l, cols):
        for col in cols:
            (l.get("compteurs") or {}).pop(col, None)
        if not l.get("compteurs"):
            l.pop("compteurs", None)

    @classmethod
    def retirer_compteur(cls, l, col):
        """Le compteur est supprimé : son nombre part. Un évènement reçu avec lui et gardé devient ordinaire
        (son étiquette peut resservir à un autre compteur)."""
        cls.effacer_nombres(l, (col,))
        for x in cls.recus(l, col):
            cls.retirer_info(l, x, "recu")

    @classmethod
    def recus(cls, l, col):
        """[COMPTEUR-RECU-EVENEMENTS] demi-journées dont l'évènement est arrivé avec ce compteur partagé."""
        return [x for x in cls.DEMIS if cls.infos(l, x).get("recu") == col]

    @classmethod
    def recolorer(cls, l, ancien, nouveau):
        """La couleur d'une catégorie change : les demi-journées qui l'avaient la suivent."""
        for x in cls.DEMIS:
            e = cls._ev(l, x)
            if e.get("fond") == ancien:
                e["fond"] = nouveau
                if couleur_texte_auto(nouveau) == "#FFFFFF":
                    e["texte"] = "#FFFFFF"
                elif e.get("texte") == "#FFFFFF":
                    e.pop("texte")

    # ── nom provisoire des jours comptés sans texte (synchro, voir _nommer_jours_comptes) ──
    @classmethod
    def nommer(cls, l, demi, nom):
        cls._ev_ecrit(l, demi)["titre"] = nom

    @classmethod
    def denommer(cls, l, avant):
        """Retire les noms provisoires, si rien d'autre que des nombres n'a changé depuis la copie « avant »."""
        apres = copy.deepcopy(l)
        for x in cls.DEMIS:
            if not cls.textes(avant, x)[1]:
                cls._ev(apres, x).pop("titre", None)
        def sans_nombres(f):
            return {k: v for k, v in f.items() if k != "compteurs" and v != {}}
        if sans_nombres(apres) == sans_nombres(avant):
            for x in cls.DEMIS.values():
                if x in apres:
                    l[x] = apres[x]

    # ── fiches neuves ──
    @classmethod
    def neuve_du_jour(cls, ident, d, modele, couleur_jour):
        """Fiche datée et vide, aux couleurs de la fiche « modele » (même jour de la semaine, l'année d'avant)."""
        l = {"id": ident, "date": d.isoformat(), "jour": 1}
        for x, nom in cls.DEMIS.items():
            e = {k: v for k, v in cls._ev(modele or {}, x).items() if k in ("fond", "texte", "gras")}
            if e:
                l[nom] = e
        return l

    @classmethod
    def neuve_ajoutee(cls, ident, d_iso, modele, couleur_jour):
        """Fiche ajoutée sous celle du jour : matin et après-midi en vert neutre."""
        return {"id": ident, "date": d_iso, **{nom: {"fond": VERT_NEUTRE, "gras": 1} for nom in cls.DEMIS.values()}}


def compteurs_autonomes(donnees):
    """[AGENDA-COMPTEURS-AUTONOMES] 22/12/2026 (demandé) : plus de colonnes, chaque compteur se suffit.
    « donnees » n'est pas modifié ; un fichier déjà à jour est rendu tel quel."""
    if (donnees.get("version") or 1) >= VERSION_FICHIER:
        return donnees
    neuf = {k: v for k, v in donnees.items() if k not in _AncienFormat.CLES}
    neuf["compteurs"] = _AncienFormat.compteurs(donnees)
    neuf["version"] = VERSION_FICHIER
    return neuf


def convertir_en_fiches(donnees):
    """[AGENDA-NOUVEAU-RANGEMENT] Ancien fichier (« lignes » et cases) → fiches. Rend (données
    neuves, ce qui n'a pas de place dans le nouveau rangement : [(date, colonne, quoi, valeur)]).
    « donnees » n'est pas modifié ; un fichier déjà converti est rendu tel quel."""
    if Rangement.CLE in donnees or "lignes" not in donnees:
        return donnees, []
    V, N, perdus = _AncienFormat, Rangement, []
    connues = set("ABC") | {c for cols in V.DEMIS.values() for c in cols}
    fiches = []
    for l in donnees["lignes"]:
        f = {"id": l.get("id"), "date": l["date"]}
        if l.get("jour"):
            f["jour"] = 1
        for x, nom in N.DEMIS.items():
            e = {}
            for cle, v in zip(("heure", "titre", "lieu"), V.textes(l, x)):
                N._mettre(e, cle, v)
            N._mettre(e, "fond", V.fond(l, x))
            N._mettre(e, "texte", V.couleur_texte(l, x))
            N._mettre(e, "gras", 1 if V.gras(l, x) else 0)
            N._mettre(e, "infos", copy.deepcopy(V.infos(l, x)))
            if e:
                f[nom] = e
            autres = {c for c in V.fonds(l, x)} - {e.get("fond")}
            if autres and V.ecrite(l, x):
                perdus += [(l["date"], x, "2e couleur", c) for c in sorted(str(c) for c in autres)]
        for col, cd in (l.get("c") or {}).items():
            if col not in connues and cd.get("v") not in (None, ""):
                f.setdefault("compteurs", {})[col] = cd["v"]
            perdus += [(l["date"], col, k, v) for k, v in cd.items()
                       if k not in ("v", "bg", "fg", "b", "al")]
        if V.parts(l) is not None:
            f["parts"] = dict(V.parts(l))
        fiches.append(f)
    neuf = {k: v for k, v in donnees.items()
            if k not in ("lignes", "texte_auto_v2", "texte_auto_v3", "bleus_journee_v1")}
    neuf["version"] = 2
    neuf[N.CLE] = fiches
    return neuf, perdus


# ───────────────────────────── données ─────────────────────────────

class BaseAgenda:
    def __init__(self, dossier_app, chemin=None):
        self.dossier = dossier_app
        self.chemin = chemin or os.path.join(dossier_agendas(dossier_app), NOM_DEFAUT)
        self.pile = []
        self.pile_retablir = []
        self.erreur = None
        self.charger()

    @property
    def nom(self):
        return os.path.splitext(os.path.basename(self.chemin))[0]

    def interne(self):
        """Vrai si l'agenda est dans le dossier AGENDAS de COURRIER."""
        ici = os.path.normcase(os.path.dirname(os.path.abspath(self.chemin)))
        return ici == os.path.normcase(os.path.abspath(dossier_agendas(self.dossier)))

    def ouvrir(self, chemin):
        """Passe à un autre agenda (.json) ; les vues gardent le même objet."""
        self.chemin = chemin
        self.pile, self.pile_retablir = [], []
        self._derniere_copie, self.ecrit = None, False
        self.charger()

    def existe(self):
        return os.path.exists(self.chemin)

    def charger(self):
        if self.existe():
            with open(self.chemin, "r", encoding="utf-8") as f:
                self.donnees = json.load(f)
            if not isinstance(self.donnees.get("lignes", self.donnees.get(Rangement.CLE)), list):
                raise ValueError(f"agenda d'un format inconnu de cette version : {self.chemin}")
        else:
            # [VERSION-SANS-TABLEUR] agenda neuf : aucun compteur (chacun crée les siens)
            self.donnees = {"version": VERSION_FICHIER, "annees": {}, "palette": [], "compteurs": [], Rangement.CLE: []}
        self._mettre_au_format()
        self._reindexer()

    def _mettre_au_format(self):
        """Mises à niveau de l'ancien format, puis [AGENDA-NOUVEAU-RANGEMENT] conversion. Écrit sur le
        disque à la prochaine modification seulement, après une copie qui n'est jamais effacée."""
        Rangement.reparer_matins(self.donnees)
        if (self.donnees.get("version") or 1) >= VERSION_FICHIER:
            return
        if "lignes" in self.donnees:
            self._migrer_texte_auto()
            self._migrer_bleus_journee()
            self.donnees, perdus = convertir_en_fiches(self.donnees)
            if perdus:
                print(f"[AGENDA] conversion : {len(perdus)} détail(s) de présentation laissés dans l'ancien fichier")
        self.donnees = compteurs_autonomes(self.donnees)
        self._a_garder = self.existe()

    def _garder_ancien_fichier(self):
        """Avant la première écriture au nouveau format : copie de l'ancien, hors des 20 sauvegardes tournantes."""
        with open(self.chemin, "r", encoding="utf-8") as f:
            ancien = (json.load(f).get("version") or 1) < VERSION_FICHIER
        if ancien:
            d = self.dossier_sauvegardes()
            os.makedirs(d, exist_ok=True)
            shutil.copy2(self.chemin, os.path.join(
                d, f"{self.nom} AVANT NOUVEAU RANGEMENT {datetime.now():%Y-%m-%d_%H-%M-%S}.json"))
        self._a_garder = False

    def _migrer_bleus_journee(self):
        """[AGENDA-BLEUS-JOURNEE] 13/12 (demandé) : les lignes bleu ciel (#00CCFF :
        courses, salons…) étaient écrites le matin seul, l'après-midi bleu et vide.
        Le texte est recopié l'après-midi (même texte, même couleur, sans heure =
        journée entière pour toutes les vues). Une fois ; enregistré à la prochaine
        modification."""
        if self.donnees.get("bleus_journee_v1"):
            return
        bleu = "#00CCFF"
        for l in self.donnees.get("lignes", []):
            c = l.get("c") or {}
            if l.get("jour") or not all((c.get(k, {}).get("bg") or "").upper() == bleu
                                         for k in "DEFGHI"):
                continue
            if c.get("D", {}).get("v") or c.get("G", {}).get("v"):
                continue                       # avec une heure : pas une journée
            if not (c.get("E", {}).get("v") or c.get("F", {}).get("v")):
                continue
            if c.get("H", {}).get("v") or c.get("I", {}).get("v"):
                continue
            for src, dst in (("E", "H"), ("F", "I")):
                for cle in ("v", "b", "fg"):
                    if cle in c[src]:
                        c[dst][cle] = c[src][cle]
            ev = l.get("ev") or {}
            if "M" in ev and "A" not in ev:
                ev["A"] = dict(ev["M"])
        self.donnees["bleus_journee_v1"] = True

    def _migrer_texte_auto(self):
        """[TEXTE-AUTO-CONTRASTE] 13/12 : le blanc mis d'office par l'ancienne règle
        sur un fond que la nouvelle juge clair (orange, rouge, rose) redevient
        automatique (noir). 13/12 (demandé) : le blanc sur vert, jaune, mauve aussi
        (tout blanc sur fond clair). Enregistré à la prochaine modification."""
        if self.donnees.get("texte_auto_v3"):
            return
        for l in self.donnees.get("lignes", []):
            for cd in (l.get("c") or {}).values():
                bg = cd.get("bg")
                if (bg and str(cd.get("fg") or "").upper() == "#FFFFFF"
                        and couleur_texte_auto(bg) == "#000000"):
                    cd.pop("fg", None)
        self.donnees.pop("texte_auto_v2", None)
        self.donnees["texte_auto_v3"] = True

    def _reindexer(self):
        self.par_date = {}
        for l in self.lignes:
            self.par_date.setdefault(l["date"], []).append(l)
        self._prochain_id = max((l.get("id", 0) for l in self.lignes), default=0) + 1

    @property
    def lignes(self):
        return self.donnees[Rangement.CLE]

    @lignes.setter
    def lignes(self, liste):
        self.donnees[Rangement.CLE] = liste

    # ── [AGENDA-SAUVEGARDES] 09/12 (demandé), comme TABLEUR, TEXTE et le carnet :
    # copies datées AGENDAS\SAUVEGARDES\<nom>_AAAA-MM-JJ_HH-MM-SS.json, faites
    # avant la première écriture de chaque séance (l'état d'avant), puis au plus
    # une par heure, et à la fermeture (l'état final). Les 20 plus récentes sont
    # gardées ; RÉGLAGES AGENDA propose les 10 dernières.
    def dossier_sauvegardes(self):
        return os.path.join(dossier_agendas(self.dossier), SOUS_SAUVEGARDES)

    def lister_sauvegardes(self):
        """Sauvegardes de cet agenda, de la plus récente à la plus ancienne."""
        d = self.dossier_sauvegardes()
        motif = re.compile(re.escape(self.nom) + r"_(\d{4}-\d\d-\d\d_\d\d-\d\d-\d\d|\d{8}(_\d{6})?)\.json$")
        try:
            noms = [n for n in os.listdir(d) if motif.match(n)]
        except OSError:
            return []
        return sorted((os.path.join(d, n) for n in noms), key=_date_sauvegarde, reverse=True)

    def copier_sauvegarde(self):
        """Copie datée du fichier tel qu'il est sur le disque. Jamais bloquant."""
        if not self.existe():
            return None
        try:
            d = self.dossier_sauvegardes()
            os.makedirs(d, exist_ok=True)
            cible = os.path.join(d, f"{self.nom}_{datetime.now():%Y-%m-%d_%H-%M-%S}.json")
            if not os.path.exists(cible):            # deux copies dans la même seconde
                shutil.copy2(self.chemin, cible)
                os.utime(cible)                       # date de la copie = maintenant
            self._derniere_copie = time.monotonic()
            for ancienne in self.lister_sauvegardes()[NB_SAUVEGARDES:]:
                os.remove(ancienne)
            return cible
        except Exception as e:
            print(f"[AGENDA] copie de sauvegarde impossible : {e}")
            return None

    def enregistrer(self, sauvegarde_forcee=False):
        derniere = getattr(self, "_derniere_copie", None)
        if sauvegarde_forcee or derniere is None or time.monotonic() - derniere >= COPIE_TOUTES_LES_S:
            self.copier_sauvegarde()
        self.ecrit = True            # modifié pendant cette séance : copie à la fermeture
        try:
            os.makedirs(os.path.dirname(os.path.abspath(self.chemin)), exist_ok=True)
            if getattr(self, "_a_garder", False) and self.existe():
                self._garder_ancien_fichier()     # impossible à copier : rien n'est écrit
            tmp = self.chemin + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(self.donnees, f, ensure_ascii=False, separators=(",", ":"))
            os.replace(tmp, self.chemin)
            self.erreur = None
        except OSError as e:          # clé USB retirée, dossier en lecture seule…
            self.erreur = _TF('Enregistrement impossible dans {0} : {1}', (self.chemin), (e))
            print(f"[AGENDA] {self.erreur}")

    def annee(self, an):
        return self.donnees["annees"].get(str(an), {})

    def lignes_jour(self, d_iso):
        return self.par_date.get(d_iso, [])

    def lignes_mois(self, an, mois):
        prefixe = f"{an}-{mois:02d}-"
        return [l for l in self.lignes if l["date"].startswith(prefixe)]

    def sommes(self, prefixe):
        s = {c: 0.0 for c in COLS_COMPTEURS}
        for l in self.lignes:
            if not l["date"].startswith(prefixe):
                continue
            for c in COLS_COMPTEURS:
                s[c] += Rangement.nombre(l, c) or 0
        return s

    # Annulation (Ctrl+Z) : copie du ou des mois touchés avant chaque modification
    CLES_REGLAGES = ("palette", "caches", "repos", "passes", "compteurs", "unites_compteurs", "periodes_compteurs",
                     "jour_actuel", "ligne_journee", "planning", "couleurs_vues")

    def memoriser(self, an, mois, *autres, tout=False):
        """memoriser(2026, 12) ou memoriser(2026, 12, (2027, 1)) quand une
        modification touche deux mois (copie ou déplacement de ligne)."""
        mois_touches = [(an, mois)] + [tuple(x) for x in autres]
        copies = {}
        for a, m in mois_touches:
            copies[f"{a}-{m:02d}-"] = copy.deepcopy(self.lignes_mois(a, m))
        if tout:                         # toutes les lignes (suppression d'une colonne)
            copies = {"__toutes__": copy.deepcopy(self.lignes)}
        # titres, totaux, colonnes ajoutées ou masquées
        copies["__formats__"] = copy.deepcopy({k: self.donnees.get(k) for k in self.CLES_REGLAGES})
        self.pile.append(copies)
        del self.pile[:-40]
        self.pile_retablir = []          # une nouvelle modification efface ce qui pouvait être rétabli

    def _etat_de(self, copies):
        """Copie de l'état actuel des mêmes mois (pour annuler ↔ rétablir)."""
        def etat(p):
            if p == "__formats__":
                return {k: self.donnees.get(k) for k in self.CLES_REGLAGES}
            if p == "__toutes__":
                return self.lignes
            return [l for l in self.lignes if l["date"].startswith(p)]
        return {p: copy.deepcopy(etat(p)) for p in copies}

    def _restaurer(self, copies):
        for prefixe, copie in copies.items():
            if prefixe == "__formats__":
                for k, v in copie.items():
                    if v is None:
                        self.donnees.pop(k, None)
                    else:
                        self.donnees[k] = v
                continue
            if prefixe == "__toutes__":
                self.lignes = copie
                continue
            reste = [l for l in self.lignes if not l["date"].startswith(prefixe)]
            pos = next((i for i, l in enumerate(reste) if l["date"] >= prefixe), len(reste))
            reste[pos:pos] = copie
            self.lignes = reste
        self._reindexer()
        self.enregistrer()

    def annuler(self):
        if not self.pile:
            return None
        copies = self.pile.pop()
        if not hasattr(self, "pile_retablir"):
            self.pile_retablir = []
        self.pile_retablir.append(self._etat_de(copies))
        self._restaurer(copies)
        return next(iter(copies))

    def retablir(self):
        """[AGENDA-RETABLIR] 10/12 : refait ce qui a été annulé (Ctrl+Y)."""
        if not getattr(self, "pile_retablir", None):
            return None
        copies = self.pile_retablir.pop()
        self.pile.append(self._etat_de(copies))
        self._restaurer(copies)
        return next(iter(copies))


    def ligne(self, lid):
        return next((l for l in self.lignes if l.get("id") == lid), None)

    # Catégories (couleurs de la palette) cachées dans les vues
    def caches(self):
        return set(self.donnees.get("caches", []))

    def basculer_cache(self, bg):
        c = self.caches()
        c.symmetric_difference_update({bg})
        self.donnees["caches"] = sorted(c)

    # ── [AGENDA-REPOS] 09/12 : jours de repos hebdomadaires, par demi-journée ──
    # donnees["repos"] = {"demis": ["5A", "6M", "6A"], "couleur": "#C0C0C0"}
    # chiffre = jour de la semaine (0 = lundi), M = matin, A = après-midi
    def repos_demis(self):
        return set((self.donnees.get("repos") or {}).get("demis", []))

    def couleur_repos(self):
        return (self.donnees.get("repos") or {}).get("couleur") or COULEUR_REPOS_DEFAUT

    def basculer_repos(self, code):
        r = self.donnees.setdefault("repos", {})
        demis = set(r.get("demis", []))
        demis.symmetric_difference_update({code})
        r["demis"] = sorted(demis)

    def changer_couleur_repos(self, bg):
        self.donnees.setdefault("repos", {})["couleur"] = bg

    # [AGENDA-LIBELLE-REPOS] 10/12 (demandé) : donnees["repos"]["libelle"]
    def libelle_repos(self):
        return str((self.donnees.get("repos") or {}).get("libelle") or "").strip()

    # [AGENDA-MINICAL-REPOS] 10/12 (demandé) : le mini calendrier peut montrer les
    # jours de repos (au lieu de samedi-dimanche) dans une couleur au choix.
    # donnees["repos"]["minical"] = bool, ["couleur_minical"] = hex
    def reglage_minical(self):
        r = self.donnees.get("repos") or {}
        return (bool(r.get("minical")), r.get("couleur_minical") or COULEUR_MINICAL_DEFAUT,
                self.repos_demis())

    def regler_minical(self, **k):
        self.donnees.setdefault("repos", {}).update(k)

    # [AGENDA-REPOS-CASE-ENTIERE] 17/12 (demandé) : case « Toute la journée » des
    # RÉGLAGES, comme pour un nouvel évènement. Cochée (par défaut) : le repos est
    # une barre en haut de la journée dans toutes les vues. Décochée : il couvre la
    # journée de sa couleur (case remplie en MOIS / SEMAINES, grille des heures en
    # JOUR / SEMAINE). Rangé à l'envers : donnees["repos"]["case_entiere"] = True
    # quand la case est DÉCOCHÉE.
    def repos_case_entiere(self):
        return bool((self.donnees.get("repos") or {}).get("case_entiere"))

    # ── [AGENDA-JOUR-ACTUEL] 18/12 (demandé) : le jour actuel ressort en SEMAINE, SEMAINES
    # et MOIS. donnees["jour_actuel"] = {"cadre": px, "couleur": hex, "fond": bool, "couleur_fond": hex}
    def jour_actuel(self):
        """(épaisseur du cadre en px, couleur du cadre et du numéro, couleur du fond ou None)."""
        r = self.reglage_jour_actuel()
        return r["cadre"] if r["couleur"] else 0, r["couleur"], r["couleur_fond"] if r["fond"] else None

    def reglage_jour_actuel(self):
        r = self.donnees.get("jour_actuel") or {}
        ep = r.get("cadre", 4)
        return {"cadre": ep if ep in (0, 2, 4, 6) else 4, "couleur": OR if r.get("couleur") is None else r["couleur"],
                "fond": bool(r.get("fond", True)),
                "couleur_fond": r.get("couleur_fond") or COULEUR_FOND_AUJ_DEFAUT}

    def regler_jour_actuel(self, **k):
        self.donnees["jour_actuel"] = self._avec_couleur_cadre({**(self.donnees.get("jour_actuel") or {}), **k}, k)

    @staticmethod
    def _avec_couleur_cadre(r, k):
        """[SANS-COULEUR] cadre rallumé (fin, moyen, épais) après SANS COULEUR : couleur d'origine."""
        if k.get("cadre") and r.get("couleur") == "":
            r["couleur"] = None
        return r

    # ── [AGENDA-JOURS-PASSES] colonnes de date des jours passés coloriées toutes seules :
    # retiré du TABLEUR le 20/12, revenu le 22/12 (demandé) pour le PLANNING.
    # donnees["passes"] = {"actif": bool, "bg": hex, "fg": hex}
    def jours_passes(self):
        r = self.donnees.get("passes") or {}
        return bool(r.get("actif")), r.get("bg") or "#339966", r.get("fg") or "#FFFFFF"

    def regler_jours_passes(self, **k):
        self.donnees["passes"] = {**(self.donnees.get("passes") or {}), **k}

    # ── [AGENDA-REGLAGES-PLANNING] 22/12 (demandé) : couleurs de la vue PLANNING.
    # donnees["planning"] = {clé: hex} ; clé absente ou vide = couleur d'origine
    PLANNING_DEFAUT = {"fond": "#1E1E1E", "texte": "#FFFFFF", "mois_fond": "#A52A2A", "mois_texte": "#FFFFFF",
                       "semaine_fond": "#A52A2A", "semaine_texte": "#FFFFFF"}

    def couleurs_planning(self):
        r = self.donnees.get("planning") or {}
        return {k: r.get(k) or v for k, v in self.PLANNING_DEFAUT.items()}

    # ── [AGENDA-COULEURS-VUES] 22/12 (demandé) : fond et caractères des vues JOUR, SEMAINE et MOIS,
    # comme pour le PLANNING. donnees["couleurs_vues"] = {"jour_fond": hex, "jour_texte": hex…}
    def couleurs_vue(self, vue):
        """(fond, caractères) ; caractères non choisis = noir ou blanc selon le fond."""
        r = self.donnees.get("couleurs_vues") or {}
        fond = r.get(vue + "_fond") or "#1e1e1e"
        return fond, r.get(vue + "_texte") or couleur_texte_auto(fond)

    def regler_couleurs_vues(self, **k):
        self.donnees["couleurs_vues"] = {**(self.donnees.get("couleurs_vues") or {}), **k}

    def bandeaux_planning(self):
        """[AGENDA-PLANNING-BANDEAUX] (début de mois, fin de mois) : affichés ? Oui tant qu'on ne les a pas décochés."""
        r = self.donnees.get("planning") or {}
        return r.get("bandeau_debut", True), r.get("bandeau_fin", True)

    def regler_planning(self, **k):
        self.donnees["planning"] = {**(self.donnees.get("planning") or {}), **k}

    # ── [AGENDA-LIGNE-JOURNEE] 18/12 (demandé) : la ligne JOURNÉE des vues JOUR et SEMAINE
    # a les mêmes réglages que le jour actuel. donnees["ligne_journee"] = mêmes clés
    def ligne_journee(self):
        """(épaisseur du cadre en px, couleur du cadre, couleur du fond ou None)."""
        r = self.reglage_ligne_journee()
        return r["cadre"] if r["couleur"] else 0, r["couleur"], r["couleur_fond"] if r["fond"] else None

    def reglage_ligne_journee(self):
        r = self.donnees.get("ligne_journee") or {}
        ep = r.get("cadre", 4)
        return {"cadre": ep if ep in (0, 2, 4, 6) else 4,
                "couleur": COULEUR_CADRE_JOURNEE_DEFAUT if r.get("couleur") is None else r["couleur"],
                "fond": bool(r.get("fond", True)),
                "couleur_fond": r.get("couleur_fond") or COULEUR_FOND_JOURNEE_DEFAUT}

    def regler_ligne_journee(self, **k):
        self.donnees["ligne_journee"] = self._avec_couleur_cadre({**(self.donnees.get("ligne_journee") or {}), **k}, k)

    # ── [AGENDA-AFFICHAGE-JOURNEE] 12/12 (demandé) : heures montrées en JOUR et
    # SEMAINE. donnees["journee"] = {"toute": bool, "debut": h, "fin": h}
    # (toute la journée = 0 h à 24 h, sinon de début à fin)
    def affichage_journee(self):
        r = self.donnees.get("journee") or {}
        toute = r.get("toute", True)
        try:
            h0 = min(23, max(0, int(r.get("debut", 7))))
            h1 = min(24, max(1, int(r.get("fin", 21))))
        except (TypeError, ValueError):
            h0, h1 = 7, 21
        if h1 <= h0:
            h1 = min(24, h0 + 1)
        return bool(toute), h0, h1

    def heures_affichees(self):
        """(première heure, dernière heure) des vues JOUR et SEMAINE."""
        toute, h0, h1 = self.affichage_journee()
        return (0, 24) if toute else (h0, h1)

    def regler_affichage_journee(self, **k):
        self.donnees.setdefault("journee", {}).update(k)

    # ── [AGENDA-UN-AN-OPTION] 12/12 (demandé) : rubrique IL Y A UN AN de la fiche
    # du jour (panneau de droite) facultative. donnees["fiche"] = {"un_an": bool}
    def fiche_un_an(self):
        return bool((self.donnees.get("fiche") or {}).get("un_an", True))

    def regler_fiche(self, **k):
        self.donnees.setdefault("fiche", {}).update(k)

    def repos_du_jour(self, d):
        """(matin au repos ?, après-midi au repos ?) pour une date (ou ISO)."""
        if isinstance(d, str):
            d = date.fromisoformat(d)
        if d in jours_feries(d.year):        # [AGENDA-REPOS-FERIES] 17/12 : pas de repos un jour férié
            return False, False
        demis = self.repos_demis()
        j = d.weekday()
        sauf = self.repos_sauf()
        di = d.isoformat()
        return (f"{j}M" in demis and f"{di}M" not in sauf,
                f"{j}A" in demis and f"{di}A" not in sauf)

    # [AGENDA-REPOS-EXCEPTIONS] 17/12 (demandé) : un repos se modifie ou se retire
    # pour un seul jour. donnees["repos"]["sauf"] = ["2026-12-21M", "2026-12-21A"…]
    # (clé « repos » mémorisée par memoriser : Ctrl+Z la remet)
    def repos_sauf(self):
        return set((self.donnees.get("repos") or {}).get("sauf", []))

    # [AGENDA-REPOS-HEURES] 22/12/2026 (demandé) : heures d'une
    # demi-journée de repos, ex. donnees["repos"]["heures"] = {"5A": "13h-18h"} (samedi
    # après-midi). Sans ce réglage (tous les autres agendas), rien ne change.
    def heures_repos(self, d_iso, demi):
        h = (self.donnees.get("repos") or {}).get("heures")
        if demi == "J" or not isinstance(h, dict):
            return ""
        t = str(h.get(f"{date.fromisoformat(d_iso).weekday()}{demi}") or "").strip()
        deb, fin = lire_heures(t)
        return t if deb is not None and fin is not None else ""

    def retirer_repos(self, d_iso, demi):
        r = self.donnees.setdefault("repos", {})
        sauf = set(r.get("sauf", []))
        sauf.update(f"{d_iso}{x}" for x in (("M", "A") if demi == "J" else (demi,)))
        r["sauf"] = sorted(sauf)

    # ── [AGENDA-CATEGORIES-EDITION] 09/12 : couleur, ajout, suppression ──
    def categorie(self, bg):
        return next((e for e in self.donnees.setdefault("palette", []) if e.get("bg") == bg), None)

    def compter_cases(self, bg):
        return sum(Rangement.fonds(l).count(bg) for l in self.lignes)

    def changer_couleur_categorie(self, ancien, nouveau, recolorer):
        """La catégorie prend la couleur « nouveau » ; recolorer : les cases
        (heure … lieu de l'après-midi) de l'ancienne couleur la prennent aussi."""
        e = self.categorie(ancien)
        if e is not None:
            e["bg"] = nouveau
        c = self.caches()
        if ancien in c:
            c.discard(ancien)
            c.add(nouveau)
            self.donnees["caches"] = sorted(c)
        if recolorer:
            for l in self.lignes:
                Rangement.recolorer(l, ancien, nouveau)

    def ajouter_categorie(self, bg, nom):
        self.donnees.setdefault("palette", []).append({"bg": bg, "nom": nom})

    def supprimer_categorie(self, bg):
        """Retirée de la liste seulement : les cases gardent leur couleur."""
        self.donnees["palette"] = [e for e in self.donnees.get("palette", []) if e.get("bg") != bg]
        self.donnees["caches"] = sorted(self.caches() - {bg})

    def deplacer_categorie(self, origine, cible):
        """[AGENDA-TRI-CATEGORIES] 10/12 : la catégorie n° origine (parmi celles
        qui ont une couleur, dans l'ordre affiché) passe à la place n° cible."""
        pal = self.donnees.get("palette", [])
        visibles = [e for e in pal if e.get("bg")]
        autres = [e for e in pal if not e.get("bg")]
        if not (0 <= origine < len(visibles)) or not (0 <= cible < len(visibles)) or origine == cible:
            return False
        visibles.insert(cible, visibles.pop(origine))
        self.donnees["palette"] = visibles + autres
        return True

    def renommer_couleur(self, bg, nom):
        for e in self.donnees.setdefault("palette", []):
            if e.get("bg") == bg:
                e["nom"] = nom
                return
        self.donnees["palette"].append({"bg": bg, "nom": nom})

    def creer_annee(self, an):
        """[AGENDA-NOUVELLE-ANNEE] 10/12 : une ligne par jour, sur le modèle de
        l'année d'avant (couleurs du même jour de la semaine, même mois), sans contenu."""
        prec = str(an - 1)
        info = dict(self.donnees["annees"].get(prec, {}))
        self.donnees["annees"][str(an)] = info
        modeles = {}
        for l in self.lignes:
            if l["date"].startswith(prec + "-") and Rangement.du_jour(l):
                d = date.fromisoformat(l["date"])
                modeles.setdefault((d.month, d.weekday()), l)
                modeles.setdefault((0, d.weekday()), l)
        d = date(an, 1, 1)
        nouvelles = []
        while d.year == an:
            m = modeles.get((d.month, d.weekday())) or modeles.get((0, d.weekday()))
            nouvelles.append(Rangement.neuve_du_jour(self._prochain_id, d, m, info.get("couleur_jour")))
            self._prochain_id += 1
            d += timedelta(days=1)
        self.lignes = [l for l in self.lignes if not l["date"].startswith(f"{an}-")] + nouvelles
        self.lignes.sort(key=lambda l: l["date"])      # tri stable : l'ordre d'un jour reste
        self._reindexer()
        self.enregistrer(sauvegarde_forcee=True)

    def inserer_apres_jour(self, d_iso):
        """Nouvelle fiche sous celles du jour."""
        modele = next((l for l in self.lignes_jour(d_iso) if Rangement.du_jour(l)), None)
        info = self.annee(int(d_iso[:4]))
        nouvelle = Rangement.neuve_ajoutee(self._prochain_id, d_iso, modele, info.get("couleur_jour"))
        self._prochain_id += 1
        idx = max((i for i, l in enumerate(self.lignes) if l["date"] == d_iso), default=None)
        if idx is None:
            idx = next((i for i, l in enumerate(self.lignes) if l["date"] > d_iso), len(self.lignes)) - 1
        self.lignes.insert(idx + 1, nouvelle)
        self._reindexer()
        return nouvelle

    def supprimer(self, ligne):
        if Rangement.du_jour(ligne):
            Rangement.effacer_contenu(ligne)
        else:
            self.lignes.remove(ligne)
        self._reindexer()


def evenements_jour(base, d_iso, filtrer=True):
    """Les « événements » d'un jour pour les vues SEMAINE / MOIS / ANNÉE,
    tirés des fiches : une moitié matin, une moitié après-midi. Même texte et même couleur des deux côtés, sans heure =
    journée entière. [AGENDA-SANS-COMPTEURS] 10/12 (demandé) : les colonnes
    de calcul (HEURES, C…) ne font plus de bloc ; elles restent en petit, en bas
    (« compteurs »)."""
    res = []
    for l in base.lignes_jour(d_iso):
        demis = []
        for demi in ("M", "A"):
            h, t, lieu = Rangement.textes(l, demi)
            if not (t or lieu):
                continue
            bg = Rangement.fond(l, demi) or "#FFFFFF"
            # [AGENDA-COULEUR-TEXTE] 10/12 : la couleur choisie ; aucune = noir
            # (avant : blanc d'office sur fond foncé, ex. « OK RDV »)
            fg = Rangement.couleur_texte(l, demi) or "#000000"
            deb, fin = lire_heures(h)
            # [AGENDA-DESC-PLAGE] 10/12 (demandé) : description affichée dans la case si choisi
            infos = Rangement.infos(l, demi)
            demis.append({"desc": infos.get("desc", ""), "desc_plage": bool(infos.get("desc_plage")),
                          "taille": infos.get("taille"),     # [AGENDA-TAILLE-EVENEMENT]
                          "serie": infos.get("serie"),       # [AGENDA-SUPPR-SERIE]
                          "evenement": bool(infos.get("evenement")),   # [AGENDA-EVENEMENT-JOURNEE]
                          "rappel": infos.get("rappel"),               # [AGENDA-ALARME]
                          "son": infos.get("son"),                     # [AGENDA-SON-PAR-RAPPEL]
                          "rappel_jours": infos.get("rappel_jours"),   # [AGENDA-RAPPEL-CHAQUE-JOUR]
                          # « », 🔔 ou 🔔🔔
                          "cloche": cloche_du_son(infos.get("son")) if rappel_a_venir(base, l, demi) else "",     # [AGENDA-CLOCHE]
                          "tid": infos.get("tid"),                     # [AGENDA-SYNCHRO]
                          "date": d_iso, "demi": demi, "heure": h, "deb": deb, "fin": fin,
                          "titre": t or lieu, "lieu": lieu if t else "", "bg": bg, "fg": fg,
                          "gras": Rangement.gras(l, demi),       # [AGENDA-GRAS]
                          "ligne": l["id"], "jour": Rangement.du_jour(l)})
        if (len(demis) == 2 and demis[0]["deb"] is None and demis[1]["deb"] is None
                and demis[0]["titre"] == demis[1]["titre"] and demis[0]["bg"] == demis[1]["bg"]):
            demis[0]["demi"] = "J"
            demis = demis[:1]
        res += demis
    # [AGENDA-ORDRE-HEURE] 17/12 (demandé) : dans une journée, ordre de l'heure,
    # pas des lignes (un après-midi sur la ligne du jour passait avant un matin
    # écrit sur une ligne ajoutée). Journée entière d'abord ; sans heure, le matin
    # compte pour minuit et l'après-midi pour 13 h ; à égalité, ordre des lignes.
    def _ordre(e):
        if e.get("evenement") or (e["demi"] == "J" and e["deb"] is None):
            return (0, 0)
        return (1, e["deb"] if e["deb"] is not None else (DEBUT_APRES_MIDI if e["demi"] == "A" else 0))
    res.sort(key=_ordre)
    if filtrer:
        caches = base.caches()
        if caches:
            res = [e for e in res if e["bg"] not in caches]
    return res


def evenements_repos(base, d_iso):
    """[AGENDA-REPOS-COMME-EVENEMENT] 17/12 (demandé) : le repos du jour dessiné
    comme un évènement (barre en haut, comme les congés), pas comme un fond qui
    remplit la case. Journée entière = une barre « J » ; sinon une par demi-journée.
    ligne = None : rien d'écrit dans l'agenda ; Modifier / Supprimer passent par les
    exceptions (BaseAgenda.retirer_repos)."""
    rm, ra = base.repos_du_jour(d_iso)
    demis = ["J"] if rm and ra else ["M"] * rm + ["A"] * ra
    bg = base.couleur_repos()
    titre = base.libelle_repos() or _T('REPOS')
    # [AGENDA-REPOS-TAILLE-12] 20/12 (demandé) : en 12, comme les évènements
    res = []
    for demi in demis:
        heure = base.heures_repos(d_iso, demi)       # [AGENDA-REPOS-HEURES]
        deb, fin = lire_heures(heure)
        res.append({"repos": True, "desc": "", "desc_plage": False, "taille": TAILLE_REPOS, "serie": None,
                    "evenement": False, "rappel": None, "son": None, "rappel_jours": None, "cloche": "",
                    "tid": None, "date": d_iso, "demi": demi, "heure": heure, "deb": deb, "fin": fin,
                    "titre": titre, "lieu": "", "bg": bg, "fg": couleur_texte_auto(bg), "gras": True,
                    "ligne": None, "jour": True})
    return res


# ── [AGENDA-NOUVEL-EVENEMENT] 09/12 (demandé) : fenêtre « Nouvel évènement ».
# Rien n'est gardé à part : l'évènement est écrit dans les fiches de l'agenda
# (heure / titre / lieu du matin D-E-F ou de l'après-midi G-H-I, couleur de la
# catégorie), et les vues JOUR … ANNÉE le relisent comme le reste. Si la
# demi-journée est prise sur toutes les lignes du jour, une ligne est ajoutée
# sous le jour. Les colonnes ne servent qu'aux comptes : la description et le
# lien de série sont rangés dans la ligne, sans colonne (ligne["ev"][demi]).
DEBUT_APRES_MIDI = 13 * 60         # un rendez-vous qui commence à 13 h ou plus va l'après-midi
REPETITIONS = [("", _T('Jamais')), ("j", _T('Chaque jour')), ("s", _T('Chaque semaine')),
               ("2s", _T('Toutes les 2 semaines')), ("m", _T('Chaque mois')), ("a", _T('Chaque année'))]
MAX_OCCURRENCES = 1000


def _decaler_date(d0, cle, n):
    """n-ième répétition de la date d0 (mois / année : jour ramené au dernier du mois)."""
    if cle == "j":
        return d0 + timedelta(days=n)
    if cle == "s":
        return d0 + timedelta(weeks=n)
    if cle == "2s":
        return d0 + timedelta(weeks=2 * n)
    if cle == "m":
        m = d0.month - 1 + n
        an, mois = d0.year + m // 12, m % 12 + 1
    else:
        an, mois = d0.year + n, d0.month
    return date(an, mois, min(d0.day, calendar.monthrange(an, mois)[1]))


def jours_evenement(ev):
    """Liste des cases à remplir : [(date, demi « M »/« A »/« J », texte de l'heure)].
    ev : du, au (date), deb, fin (minutes), journee, rep, jusqu."""
    duree = (ev["au"] - ev["du"]).days
    debuts = [ev["du"]]
    if ev.get("rep"):
        n = 1
        while len(debuts) < MAX_OCCURRENCES:
            d = _decaler_date(ev["du"], ev["rep"], n)
            if d > ev["jusqu"]:
                break
            debuts.append(d)
            n += 1
    res = []
    for d0 in debuts:
        d1 = d0 + timedelta(days=duree)
        if ev["journee"]:
            res += [(d0 + timedelta(days=i), "J", "") for i in range(duree + 1)]
            continue
        deb, fin = ev["deb"], ev["fin"]          # None = heure laissée vide
        # [AGENDA-HEURE-TAPEE] 10/12 (demandé) : l'heure écrite telle que tapée
        # (18.00 reste 18.00, 18:00 reste 18:00) ; fmt_heure seulement à défaut
        t_deb = (ev.get("t_deb") or "").strip() or fmt_heure(deb)
        t_fin = (ev.get("t_fin") or "").strip() or fmt_heure(fin)
        demi = ev.get("demi") or ("A" if deb is not None and deb >= DEBUT_APRES_MIDI else "M")
        if duree == 0:
            res.append((d0, demi, t_deb + (f"-{t_fin}"
                                           if deb is not None and fin is not None and fin > deb else "")))
            continue
        # sur plusieurs jours : l'heure de début le premier jour, journées entières
        # entre les deux, « 0-fin » le dernier jour (rien si la fin est à minuit)
        res.append((d0, demi, t_deb))
        res += [(d0 + timedelta(days=i), "J", "") for i in range(1, duree)]
        if fin is None:
            res.append((d1, "M", ""))
        elif fin > 0:
            res.append((d1, "M", f"0-{t_fin}"))
    return res


# [AGENDA-TAILLE-EVENEMENT] 10/12 (demandé) : tailles proposées (px, comme le reste de l'agenda)
TAILLES_EVENEMENT = [8, 9, 10, 11, 12, 13, 14, 16, 18, 20, 24]
TAILLE_REPOS = 12                  # [AGENDA-REPOS-TAILLE-12] libellé des repos, toutes les vues
TAILLE_EVENEMENT_DEFAUT = 13       # celle de JOUR / SEMAINE jusqu'ici

VERT_NEUTRE = "#99CC00"            # fond des lignes ajoutées, « qui ne correspond à rien »


def _demi_libre(base, ligne, demi):
    """[AGENDA-DEMI-PRISE] 10/12 : une demi-journée est prise si elle a du texte
    OU une couleur de catégorie (ex. après-midi orange « OK RDV » sans texte
    dans l'agenda : il avait été recouvert). Libre = vide et fond neutre."""
    info = base.annee(int(ligne["date"][:4]))
    neutres = {(c or "").upper() for c in ("", "#FFFFFF", VERT_NEUTRE, info.get("couleur_vide"),
                                           info.get("couleur_jour"))}
    # 10/12 : une heure seule, sans titre ni lieu, n'est pas un évènement
    return not Rangement.ecrite(ligne, demi) and all((bg or "").upper() in neutres
                                                     for bg in Rangement.fonds(ligne, demi))


def _vider_evenement(base, ev):
    """[AGENDA-MODIFIER-EVENEMENT] efface la demi-journée (ou la journée) de
    l'évènement : textes, couleur de catégorie et infos ; renvoie la ligne.
    10/12 (demandé) : la case redevient vert neutre, ligne du jour comprise."""
    ligne = base.ligne(ev["ligne"])
    if ligne is None:
        return None
    demis = Rangement.demis(ev["demi"])
    if ev["demi"] == "M" and _deborde_apres_midi(Rangement.heure(ligne, "M")):
        # [AGENDA-DEBORDE-APREM] l'après-midi sans texte, de la même couleur, part avec
        if (not any(Rangement.textes(ligne, "A"))
                and (Rangement.couleurs(ligne, "A")[0] or "").upper()
                == (Rangement.couleurs(ligne, "M")[0] or "").upper()):
            demis = ("M", "A")
    for demi in demis:
        # [AGENDA-CREER-DEPUIS-CASES] brouillon : fond d'origine gardé
        Rangement.effacer(ligne, demi, None if ev.get("brouillon") else VERT_NEUTRE)
        Rangement.poser_infos(ligne, demi, None)
    Rangement.poser_parts(ligne, None)         # [AGENDA-NOMBRES-PAR-EVENEMENT]
    return ligne


def _deborde_apres_midi(heure):
    """[AGENDA-DEBORDE-APREM] 10/12 (demandé) : un évènement du matin qui finit
    après 13 h (« 8-18 ») couvre aussi l'après-midi, qui
    prend sa couleur, sans texte (comme ses lignes « 9.30 RDV » en rouge
    sur toute la ligne) ; les vues JOUR … ANNÉE ne lisent que le matin."""
    deb, fin = lire_heures(heure)
    return deb is not None and deb < DEBUT_APRES_MIDI and fin is not None and fin > DEBUT_APRES_MIDI


# [AGENDA-NOMBRES-PAR-EVENEMENT] 19/12/2026 (demandé) : chaque évènement a ses propres nombres, comme sur le
# téléphone. Un évènement du matin et un de l'après-midi peuvent être rangés ensemble : la case du compteur garde
# leur somme (les totaux ne changent pas), et Rangement.parts = {col: part de l'après-midi}. Sans « parts » (avant
# cette date) : le nombre va à l'évènement de la couleur du compteur (DÉLÉGATION…), sinon à celui du matin.
def _nombre(ligne, col):
    return Rangement.nombre(ligne, col) or 0


def _poser_nombre(ligne, col, v):
    v = round(v, 4)
    Rangement.poser_nombre(ligne, col, (int(v) if float(v).is_integer() else v) if v else None)


def _fond_demi(ligne, demi):
    return (Rangement.fond(ligne, demi) or "#FFFFFF").upper()


def _partagee(ligne):
    """Deux évènements différents, matin et après-midi (pas un seul sur la journée, voir evenements_jour)."""
    if not (Rangement.ecrite(ligne, "M") and Rangement.ecrite(ligne, "A")):
        return False
    (hm, tm, lm), (ha, ta, la) = Rangement.textes(ligne, "M"), Rangement.textes(ligne, "A")
    sans_heure = lire_heures(hm)[0] is None and lire_heures(ha)[0] is None
    meme = (tm or lm) == (ta or la)
    return not (sans_heure and meme and _fond_demi(ligne, "M") == _fond_demi(ligne, "A"))


def _nombre_demi(ligne, demi, col):
    """Nombre de l'évènement de cette demi-journée (« J » : toute la journée)."""
    n = _nombre(ligne, col)
    if not _partagee(ligne):
        return n
    parts = Rangement.parts(ligne)
    if parts is not None:
        apm = parts.get(col, 0)
        if 0 <= n < apm:                       # nombre du jour baissé depuis
            apm = n
    else:
        coul = str((COULEURS_COMPTEURS.get(col) or ("",))[0] or "").upper()
        apm = n if _fond_demi(ligne, "A") == coul != _fond_demi(ligne, "M") else 0
    return apm if demi == "A" else round(n - apm, 4)


def _fixer_parts(ligne):
    """Écrit qui a quoi, avant un changement (la couleur peut changer avec l'évènement)."""
    if not _partagee(ligne):
        Rangement.poser_parts(ligne, None)
    else:
        parts = {col: _nombre_demi(ligne, "A", col) for col in COLS_COMPTEURS}
        Rangement.poser_parts(ligne, {col: v for col, v in parts.items() if v})


def _poser_nombre_demi(ligne, demi, col, v):
    v = v or 0
    if _partagee(ligne):
        _fixer_parts(ligne)
        autre = _nombre_demi(ligne, "M" if demi == "A" else "A", col)
        apm = v if demi == "A" else autre
        parts = dict(Rangement.parts(ligne))
        if apm:
            parts[col] = apm
        else:
            parts.pop(col, None)
        Rangement.poser_parts(ligne, parts)
        v += autre
    _poser_nombre(ligne, col, v)


def _retirer_evenement(base, ev):
    """_vider_evenement, et ses nombres partent avec lui si un autre évènement reste à côté."""
    ligne = base.ligne(ev["ligne"])
    if ligne is not None and ev["demi"] != "J" and _partagee(ligne):
        for col in COLS_COMPTEURS:
            _poser_nombre_demi(ligne, ev["demi"], col, 0)
    return _vider_evenement(base, ev)


# [AGENDA-ALARME] 14/12/2026 : minutes avant le début ; mêmes choix que le téléphone.
# 16/12/2026 (demandé) : « alarme » s'appelle « rappel » partout, comme TÂCHES et NOTES ;
# « aucun » (-1 dans l'évènement) = la case « Rappel » décochée dans la fenêtre
DELAIS_RAPPEL = [(0, _T("À l'heure du début")), (5, _T('5 minutes avant')), (15, _T('15 minutes avant')),
           (30, _T('30 minutes avant')), (60, _T('1 h avant')), (120, _T('2 h avant')), (24 * 60, _T('La veille'))]


_CACHE_ALARMES = {}

# [AGENDA-CLOCHE] 16/12/2026 (demandé) : 🔔 devant chaque rendez-vous, tâche ou note dont
# un rappel est programmé (donc encore à venir : elle disparaît une fois le rappel passé)
# [AGENDA-2-CLOCHES] 16/12/2026 (demandé) : 🔔 = fenêtre de rappel seule, 🔔🔔 = fenêtre + son
# (son de CE rappel, et fichier présent sur le disque, sinon le rappel serait muet)
# [AGENDA-SON-PAR-RAPPEL] 16/12/2026 (demandé) : le son appartient à chaque rendez-vous, tâche ou
# note : « son » = chemin du .wav, absent ou vide = pas de son (avant : un réglage pour tout le module)
CLOCHE, DEUX_CLOCHES = "🔔 ", "🔔🔔 "


def cloche_du_son(son):
    return DEUX_CLOCHES if son and os.path.isfile(son) else CLOCHE


# [AGENDA-RAPPEL-CHAQUE-JOUR] 16/12/2026 (demandé : « l'utilisateur doit avoir le choix ») :
# évènement sur des jours qui se suivent (« Chaque jour », ou du … au …) : rappel le premier jour
# seulement, ou chaque jour si infos["rappel_jours"] est là = heure de début (minutes), qui sert
# aussi aux jours sans heure à eux (jours du milieu, dernier jour écrit « 0-12 »)
def _debut_et_rappel(jour, heure, minutes, chaque_jour=None):
    """(début, moment du rappel) ; sans heure de début, compté à partir de 9 h."""
    deb, _fin = lire_heures(heure)
    if chaque_jour is not None and not deb:
        deb = chaque_jour
    debut = datetime.combine(jour, datetime.min.time()) + timedelta(minutes=deb if deb is not None else 9 * 60)
    return debut, debut - timedelta(minutes=minutes)


def rappel_a_venir(base, ligne, demi):
    """[AGENDA-CLOCHE] Vrai si COURRIER signalera ce rendez-vous (même règle que alarmes_entre)."""
    infos = Rangement.infos(ligne, demi)
    m = infos.get("rappel")
    if m is None or m < 0:
        return False
    try:
        jour = date.fromisoformat(str(ligne["date"])[:10])
    except ValueError:
        return False
    if _debut_et_rappel(jour, Rangement.heure(ligne, demi), m,
                        infos.get("rappel_jours"))[1] <= datetime.now():
        return False
    if infos.get("rappel_jours") is not None:      # [AGENDA-RAPPEL-CHAQUE-JOUR]
        return True
    s = infos.get("serie")
    return not (s and any(i.get("serie") == s
                          for l in base.lignes_jour((jour - timedelta(days=1)).isoformat())
                          for i in Rangement.toutes_infos(l).values()))


# [AGENDA-SON] 16/12/2026 (demandé) : son des rappels de l'agenda, réglé dans la fenêtre du
# rendez-vous ; ce fichier ne garde plus que le dernier .wav choisi, proposé la fois suivante
FICHIER_SON_AGENDA = "son_rendez_vous.json"


def lire_son_agenda(dossier_app):
    return _lire_son(dossier_app, (FICHIER_SON_AGENDA, "son_agenda.json"))      # son_agenda.json = TÂCHES


def _lire_son(dossier_app, fichiers):
    for fichier in fichiers:
        try:
            with open(os.path.join(dossier_app, fichier), "r", encoding="utf-8") as f:
                d = json.load(f)
            if isinstance(d, dict):
                return {"actif": bool(d.get("actif")), "chemin": d.get("chemin") or ""}
        except Exception:
            continue
    return {"actif": False, "chemin": ""}


def ecrire_son_agenda(dossier_app, config):
    if config == lire_son_agenda(dossier_app):
        return
    try:
        with open(os.path.join(dossier_app, FICHIER_SON_AGENDA), "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=2)
    except OSError as e:
        print(f"Erreur {FICHIER_SON_AGENDA} : {e}")


def jouer_son_rappel(*_):
    """Ancien son commun : appelé seulement par un COURRIER pas encore relancé."""


def alarmes_entre(dossier_app, de, a):
    """[AGENDA-ALARME] Évènements des agendas du dossier AGENDAS dont l'alarme tombe
    dans ]de, a] (datetime) : [(moment, nom de l'agenda, évènement)]. Sans heure :
    comptée à partir de 9 h. Les jours d'après d'une même série sur plusieurs jours
    (même « serie », jour qui suit) ne sonnent pas."""
    from datetime import timedelta as _td
    res = []
    try:
        noms = [n for n in os.listdir(dossier_agendas(dossier_app)) if n.lower().endswith(".json")]
    except OSError:
        return res
    j0, j1 = de.date(), (a + _td(days=1)).date()
    for n in noms:
        chemin = os.path.join(dossier_agendas(dossier_app), n)
        try:
            cle = os.path.getmtime(chemin)
            if _CACHE_ALARMES.get(chemin, (None,))[0] != cle:     # relu seulement s'il a changé
                with open(chemin, "r", encoding="utf-8") as f:
                    _CACHE_ALARMES[chemin] = (cle, json.load(f))
            donnees = _CACHE_ALARMES[chemin][1]
        except (OSError, ValueError):
            continue
        lignes = Rangement.fiches(donnees)
        series_vues = {}
        for l in lignes:
            for demi, infos in Rangement.toutes_infos(l).items():
                if infos.get("serie"):
                    series_vues.setdefault(infos["serie"], set()).add(l.get("date", ""))
        for l in lignes:
            evs = Rangement.toutes_infos(l)
            d = str(l.get("date", ""))[:10]
            if not evs or not d:
                continue
            try:
                jour = date.fromisoformat(d)
            except ValueError:
                continue
            if not (j0 <= jour <= j1):
                continue
            for demi, infos in evs.items():
                m = infos.get("rappel")
                if m is None or m < 0 or demi not in Rangement.DEMIS:
                    continue
                s = infos.get("serie")
                if (s and infos.get("rappel_jours") is None       # [AGENDA-RAPPEL-CHAQUE-JOUR]
                        and (jour - _td(days=1)).isoformat() in series_vues.get(s, ())):
                    continue          # suite d'un évènement sur plusieurs jours
                h, t, lieu = Rangement.textes(l, demi)
                debut, moment = _debut_et_rappel(jour, h, m, infos.get("rappel_jours"))
                if demi == "A" and "M" in evs and not h and t and (
                        "", t) == Rangement.textes(l, "M")[:2] \
                        and evs["M"].get("rappel") == m:
                    continue          # journée entière : déjà signalée avec le matin (sortait deux fois)
                if de < moment <= a:
                    res.append((moment, os.path.splitext(n)[0],
                                {"date": d, "heure": h, "titre": t or lieu, "lieu": lieu if t else "",
                                 "desc": infos.get("desc", ""), "debut": debut,
                                 "son": infos.get("son")}))
    res.sort(key=lambda x: x[0])
    return res


def cases_serie(base, serie):
    """[AGENDA-MODIFIER-SERIE] [(ligne, demi)] de toutes les dates d'une série."""
    if not serie:
        return []
    return [(l, demi) for l in base.lignes
            for demi, infos in Rangement.toutes_infos(l).items()
            if isinstance(infos, dict) and infos.get("serie") == serie]


def modifier_serie(base, ancien, ev):
    """[AGENDA-MODIFIER-SERIE] 17/12/2026 (demandé) : applique la fenêtre à toutes
    les dates de la série, chacune à sa place (même ligne, même demi-journée).
    Change titre, lieu, couleurs, gras, taille, description, rappel, son ;
    l'heure seulement si elle a été changée (et là où elle était celle de la
    date cliquée) ; un compteur seulement s'il a été changé. Renvoie le nombre
    de dates touchées."""
    cases = cases_serie(base, ancien.get("serie"))
    if not cases:
        return 0
    # heure tapée, comme jours_evenement pour un jour seul
    if ev["journee"]:
        heure_nouv = ""
    else:
        deb, fin = ev["deb"], ev["fin"]
        t_deb = (ev.get("t_deb") or "").strip() or fmt_heure(deb)
        t_fin = (ev.get("t_fin") or "").strip() or fmt_heure(fin)
        heure_nouv = t_deb + (f"-{t_fin}" if deb is not None and fin is not None and fin > deb else "")
    heure_anc = (ancien.get("heure") or "").strip()
    heure_changee = heure_nouv.strip() != heure_anc
    anciens = ancien.get("calculs") or {}
    calculs = {c: v for c, v in (ev.get("calculs") or {}).items() if v != anciens.get(c)}
    for l, demi in cases:
        _fixer_parts(l)
        vieux = dict(Rangement.infos(l, demi))
        infos = {"serie": vieux.get("serie")}
        for cle in ("tid", "recu"):                # [AGENDA-SYNCHRO] suivi téléphone gardé ; [COMPTEUR-RECU-EVENEMENTS]
            if vieux.get(cle):
                infos[cle] = vieux[cle]
        if ev.get("taille"):
            infos["taille"] = ev["taille"]
        if ev.get("desc"):
            infos["desc"] = ev["desc"]
            if ev.get("desc_plage"):
                infos["desc_plage"] = True
        if ev.get("rappel") is not None and ev["rappel"] >= 0:
            infos["rappel"] = ev["rappel"]
            if ev.get("son"):
                infos["son"] = ev["son"]
            if vieux.get("rappel_jours") is not None and ev.get("rappel_jours"):
                infos["rappel_jours"] = vieux["rappel_jours"]
        if vieux.get("evenement"):
            infos["evenement"] = True
        heure = Rangement.heure(l, demi)
        if heure_changee and (heure or "").strip() == heure_anc:
            heure = heure_nouv
        Rangement.effacer(l, demi, VERT_NEUTRE)    # la demi-journée remise à neuf
        Rangement.ecrire(l, demi, heure, ev, infos)
    for l, demi in cases:
        for col, v in calculs.items():
            _poser_nombre_demi(l, demi, col, v)
    return len({l["date"] for l, _d in cases})


def placer_evenement(base, ev, jours):
    """Écrit l'évènement dans les lignes ; renvoie [(date iso, id de ligne)]."""
    infos = {"serie": ev["serie"]} if len(jours) > 1 else {}
    if ev.get("taille"):                   # [AGENDA-TAILLE-EVENEMENT]
        infos["taille"] = ev["taille"]
    if ev.get("desc"):
        infos["desc"] = ev["desc"]
        if ev.get("desc_plage"):           # [AGENDA-DESC-PLAGE]
            infos["desc_plage"] = True
    if ev.get("rappel") is not None and ev["rappel"] >= 0:   # [AGENDA-ALARME] 14/12 : pop-up de COURRIER
        infos["rappel"] = ev["rappel"]
        if ev.get("son"):                  # [AGENDA-SON-PAR-RAPPEL]
            infos["son"] = ev["son"]
        if ev.get("rappel_jours") and len(jours) > 1:        # [AGENDA-RAPPEL-CHAQUE-JOUR]
            infos["rappel_jours"] = ev["deb"] if ev.get("deb") is not None else 9 * 60
    if ev.get("tid"):                      # [AGENDA-SYNCHRO] 15/12 : évènement suivi avec le téléphone
        infos["tid"] = ev["tid"]
    if ev.get("recu"):                     # [COMPTEUR-RECU-EVENEMENTS]
        infos["recu"] = ev["recu"]
    # [AGENDA-EVENEMENT-JOURNEE] 12/12 (demandé) : case « Évènement » = affiché
    # en haut du jour (bande « journée »), heure ou pas ; jamais sur la ligne du
    # jour (elle garde l'emploi du temps) : une ligne ajoutée sous le jour
    evenement = bool(ev.get("evenement"))
    if evenement:
        infos["evenement"] = True
    places = []
    for d, demi, heure in jours:
        d_iso = d.isoformat()
        demis = Rangement.demis(demi)
        deborde = (not evenement and demi == "M"
                   and _deborde_apres_midi(heure))     # [AGENDA-DEBORDE-APREM]
        libres = ("M", "A") if deborde else demis
        ligne = next((l for l in base.lignes_jour(d_iso)
                      if not (evenement and Rangement.du_jour(l))
                      and all(_demi_libre(base, l, x) for x in libres)), None)
        if ligne is None:
            ligne = base.inserer_apres_jour(d_iso)
        # [AGENDA-NOMBRES-PAR-EVENEMENT] les nombres déjà là restent à l'évènement déjà là
        deja = {col: _nombre(ligne, col) for col in COLS_COMPTEURS if demi == "M" and _nombre(ligne, col)}
        for x in demis:
            Rangement.ecrire(ligne, x, heure, ev, infos)
        if _partagee(ligne):
            Rangement.poser_parts(ligne, deja)
        if deborde:
            Rangement.ecrire(ligne, "A", "", dict(ev, titre="", lieu=""), None)
        places.append((d_iso, ligne["id"]))
    return places


# ── [PARTAGE-ELEMENT] 24/12/2026 (demandé) : évènement ou compteur partagé par WhatsApp (fichier, contrôles et
# fenêtres dans notes_ag.py). « element » : au format du fichier, déjà contrôlé. ──
def ajouter_partage_agenda(base, element):
    """Ajoute un évènement (sans catégorie) ou un compteur reçu (vide ou rempli) ; un seul Ctrl+Z. Rend
    [(date iso, id de ligne)] de l'évènement, [] pour un compteur. Lève OSError si rien n'a pu être enregistré."""
    evenement = element["genre"] == "evenement"
    base.memoriser(0, 1, tout=evenement or bool(element.get("jours")))
    places = []
    if evenement:
        ev = _ev_w(element)
        ev.update(serie=datetime.now().strftime("%Y%m%d%H%M%S%f"), gras=True)     # comme un nouvel évènement d'ici
        places = placer_evenement(base, ev, jours_telephone(element))
    else:
        liste = compteurs_de(base.donnees)
        bg = element["couleur"]
        e = {"col": etiquette_neuve(liste), "nom": element["nom"], "bg": bg, "fg": texte_sur(bg),
             "unite": element["unite"], "periode": element["periode"]}
        if element["plafond"] is not None:
            e["total"] = element["plafond"]
        base.donnees["compteurs"] = liste + [e]
        appliquer_compteurs(base.donnees)
        _remplir_compteur(base, e, element.get("jours") or [])
    base.enregistrer()
    if base.erreur:
        erreur = base.erreur
        base.annuler()                 # rien ne reste à l'écran de ce qui n'est pas enregistré
        appliquer_compteurs(base.donnees)
        raise OSError(erreur)
    return places


# ── [COMPTEUR-REMPLI] 24/12/2026 (demandé : « un employé qui envoie sa fiche de déplacement ») ──
def _remplir_compteur(base, e, jours):
    """Nombres reçus. Toujours sur une ligne à part : jamais mêlés aux évènements de celui qui reçoit. Avec un
    motif : un évènement en haut du jour, à la couleur du compteur ; sans motif : le nombre seul."""
    for j in jours:
        if j["motif"]:
            d = date.fromisoformat(j["date"])
            ev = {"titre": j["motif"], "lieu": "", "desc": e["nom"], "bg": e["bg"], "gras": True, "evenement": True,
                  "rappel": None, "serie": "", "recu": e["col"]}      # [COMPTEUR-RECU-EVENEMENTS]
            ligne = base.ligne(placer_evenement(base, ev, [(d, "J", "")])[0][1])
        else:
            ligne = base.inserer_apres_jour(j["date"])
        _poser_nombre(ligne, e["col"], j["nombre"])


def nombres_a_partager(base, col):
    """Tous les nombres d'un compteur : [{"date", "nombre", "motif"}] ; le motif est le titre et le lieu de l'évènement
    qui porte le nombre. Deux évènements dans la journée : chacun le sien."""
    res = []
    for l in base.lignes:
        if not _nombre(l, col):
            continue
        for demis in ((("M",), ("A",)) if _partagee(l) else (("M", "A"),)):
            v = _nombre_demi(l, demis[0], col)
            if not v:
                continue
            motifs = []
            for x in demis:
                _h, titre, lieu = Rangement.textes(l, x)
                m = ", ".join(t for t in (titre, lieu) if t)
                if m and m not in motifs:
                    motifs.append(m)
            res.append({"date": l["date"], "nombre": v, "motif": " · ".join(motifs)})
    return sorted(res, key=lambda j: j["date"])


class FenetrePartagerCompteur(QDialog):
    """Nom chez l'autre personne et période envoyée ; la liste montre exactement ce qui part."""

    def __init__(self, parent, fenetre, e):
        super().__init__(parent)
        self.f, self.e = fenetre, e
        self.nombres = nombres_a_partager(fenetre.base, e["col"])
        self.setWindowTitle(_T('Partager le compteur'))
        self.setStyleSheet(FenetreEvenement.STYLE + fenetre.style_scrollbar)
        self.resize(560, 520)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 12, 14, 12)
        lay.setSpacing(8)
        g = QGridLayout()
        self.ed_nom = QLineEdit(e["nom"])
        self.ed_nom.setMaxLength(60)
        self.ed_nom.setToolTip(_T("Ajoutez votre nom, pour que l'autre personne sache de qui vient ce compteur"))
        g.addWidget(QLabel(_T("Nom chez l'autre personne :")), 0, 0)
        g.addWidget(self.ed_nom, 0, 1)
        self.cb = QComboBox()
        mois = sorted({j["date"][:7] for j in self.nombres}, reverse=True)
        for m in mois:
            self.cb.addItem(f"{MOIS[int(m[5:]) - 1].capitalize()} {m[:4]}", m)
        for an in sorted({m[:4] for m in mois}, reverse=True):
            self.cb.addItem(_TF('Année {0}', (an)), an)
        if mois:
            self.cb.addItem(_T('Tous les nombres'), "")
        self.cb.addItem(_T('Sans les nombres (nom et réglages seulement)'), None)
        # d'office : le mois en cours, sinon le dernier mois passé qui a des nombres
        ici = f"{date.today():%Y-%m}"
        self.cb.setCurrentIndex(next((i for i, m in enumerate(mois) if m <= ici), 0))
        self.cb.currentIndexChanged.connect(self._montrer)
        g.addWidget(QLabel(_T('Nombres envoyés :')), 1, 0)
        g.addWidget(self.cb, 1, 1)
        g.setColumnStretch(1, 1)
        lay.addLayout(g)
        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(["Date", _T('Valeur'), _T('Motif')])
        self.table.verticalHeader().hide()
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        self.table.setStyleSheet("QTableWidget{background:#1e1e1e;color:white;gridline-color:#3a3a3a;"
                                 "font-family:Verdana;font-size:11px;border:1px solid #3a3a3a;}"
                                 "QHeaderView::section{background:#A52A2A;color:white;font-family:Verdana;"
                                 "font-size:11px;font-weight:bold;border:none;padding:3px;}")
        h = self.table.horizontalHeader()
        h.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        h.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        h.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        lay.addWidget(self.table, 1)
        self.lbl_total = QLabel()
        self.lbl_total.setStyleSheet("font-weight:bold;font-size:12px;")
        lay.addWidget(self.lbl_total)
        self.lbl_err = QLabel()
        self.lbl_err.setWordWrap(True)
        self.lbl_err.setStyleSheet(f"color:{OR};font-weight:bold;")
        lay.addWidget(self.lbl_err)
        bas = QHBoxLayout()
        bas.addStretch(1)
        for texte, style, action in ((_T('CONTINUER'), fenetre.style_jaune, self._continuer),
                                     (_T('FERMER'), fenetre.style_bouton, self.reject)):
            b = QPushButton(texte)
            b.setStyleSheet(style)
            b.setAutoDefault(False)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(lambda _=False, x=action: x())
            bas.addWidget(b)
        lay.addLayout(bas)
        for w in (self.ed_nom, self.cb):
            w.setMinimumHeight(w.sizeHint().height())
        self._montrer()

    def choisis(self):
        debut = self.cb.currentData()
        return [] if debut is None else [j for j in self.nombres if j["date"].startswith(debut)]

    def _montrer(self, *_):
        self.lbl_err.setText("")
        jours = self.choisis()
        self.table.setRowCount(len(jours))
        for r, j in enumerate(jours):
            for c, txt in enumerate((date.fromisoformat(j["date"]).strftime("%d/%m/%Y"),
                                     fmt_nombre(j["nombre"]), j["motif"])):
                it = QTableWidgetItem(txt)
                if c == 1:
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.table.setItem(r, c, it)
        total = fmt_nombre(round(sum(j["nombre"] for j in jours), 4)) or "0"
        self.lbl_total.setText(_TF('Total : {0}', (avec_unite(total, self.e.get('unite')))) if jours else _T('Le compteur arrivera vide.'))

    def _continuer(self):
        import notes_ag
        jours, e = self.choisis(), self.e
        if not self.ed_nom.text().strip():
            self.lbl_err.setText(_T('Tapez un nom.'))
            self.ed_nom.setFocus()
            return
        if len(jours) > notes_ag.JOURS_PARTAGE_MAX:
            self.lbl_err.setText(_T('Il y a trop de nombres pour un seul partage : choisissez une période plus courte.'))
            return
        element = {"genre": "compteur", "nom": self.ed_nom.text(), "couleur": e["bg"], "unite": e.get("unite") or "",
                   "periode": e.get("periode") or "an", "plafond": e.get("total")}
        if jours:
            element["jours"] = jours
        self.lbl_err.setText(partager_de_l_agenda(self.f, self, element))


def dates_de_serie(base, serie):
    """Dates d'une série au format du partage : {"du", "au", "rep", "jusqu", "exceptions"} (+ « deb », « fin » pour un
    évènement sur plusieurs jours), ou None si ses dates n'ont pas toutes les mêmes heures."""
    cases = {}
    for u in _unites(base):
        if u.get("serie") == serie:
            cases.setdefault(u["date"], u)
    if not cases:
        return None
    jours = [date.fromisoformat(d) for d in sorted(cases)]
    unites = [cases[d.isoformat()] for d in jours]
    blocs = [[jours[0]]]
    for d in jours[1:]:
        if (d - blocs[-1][-1]).days == 1:
            blocs[-1].append(d)
        else:
            blocs.append([d])
    longs = len(blocs[0]) > 1 and len({len(b) for b in blocs}) == 1
    heures = {}
    if len({(u["demi"], u["deb"], u["fin"]) for u in unites}) > 1:
        # du … au … avec des heures : « 9.00 », journées, « 0-17.00 » ; pareil à chaque répétition
        n = len(blocs[0])
        if not longs or len({tuple((u["demi"], u["deb"], u["fin"]) for u in unites[k:k + n])
                             for k in range(0, len(unites), n)}) > 1:
            return None
        heures = {"deb": _hhmm(unites[0]["deb"]), "fin": _hhmm(unites[n - 1]["fin"])}
    elif unites[0]["demi"] != "J":
        longs = False                  # chaque jour aux mêmes heures : une répétition, pas un seul long évènement
    debuts = [b[0] for b in blocs] if longs else jours
    duree = len(blocs[0]) - 1 if longs else 0
    res = {"du": debuts[0].isoformat(), "au": (debuts[0] + timedelta(days=duree)).isoformat(),
           "rep": "", "jusqu": "", "exceptions": [], **heures}
    if len(debuts) == 1:
        return res
    # la répétition qui passe par toutes ces dates avec le moins de « supprimées »
    essais = []
    for rep, _nom in REPETITIONS[1:]:
        toutes = [debuts[0]]
        while toutes[-1] < debuts[-1] and len(toutes) < MAX_OCCURRENCES:
            toutes.append(_decaler_date(debuts[0], rep, len(toutes)))
        if set(debuts) <= set(toutes):
            essais.append((len(toutes), rep, sorted(set(toutes) - set(debuts))))
    if not essais:
        return None
    _n, rep, manquent = min(essais)
    res.update(rep=rep, jusqu=debuts[-1].isoformat(), exceptions=[d.isoformat() for d in manquent])
    return res


def partager_de_l_agenda(fenetre, parent, element):
    """Ouvre la fenêtre de partage (code facultatif, puis WhatsApp). Rend le message d'un refus, sinon ''."""
    import notes_ag
    element = notes_ag._contenu_partage(element)
    if element is None:
        return _T("Ce partage n'est pas possible : vérifiez les dates, les heures et les nombres.")
    dlg = notes_ag.FenetrePartager(parent, element, fenetre.style_bouton, fenetre.style_jaune,
                                   partager_fichier=fenetre._parent_courrier.outils_notes().get("partager_fichier"))
    dlg.exec()
    dlg.deleteLater()
    return ""


def importer_dans_l_agenda(fenetre, parent):
    """Bouton IMPORTER UN PARTAGE. Rend le message à afficher, ou '' si rien n'a été ajouté."""
    import notes_ag
    outils = fenetre._parent_courrier.outils_notes()
    element = notes_ag.recevoir_partage(parent, outils["prochaine_occurrence"], fenetre.style_bouton, fenetre.style_jaune)
    if element is None:
        return ""
    try:
        outils["ajouter_partage"](element)
    except OSError as e:
        QMessageBox.warning(parent, _T('AGENDA'), _TF('Enregistrement impossible :\n{0}', (e)))
        return ""
    return notes_ag.message_partage_ajoute(element["genre"])


def partage_possible(fenetre):
    """Vrai quand l'agenda est ouvert depuis COURRIER, qui fournit le partage."""
    courrier = getattr(fenetre, "_parent_courrier", None)
    return hasattr(courrier, "outils_notes") and "ajouter_partage" in courrier.outils_notes()


def lire_heure_saisie(texte):
    """« 9 », « 09:00 », « 9h50 », « 9.15 », « 950 » → minutes ; sinon None."""
    t = (texte or "").strip().lower().replace(" ", "")
    m = re.fullmatch(r"(\d{1,2})(?:[:h.,](\d{1,2})?)?", t) or re.fullmatch(r"(\d{1,2})(\d{2})", t)
    if not m:
        return None
    mn = m.group(2) or "0"
    h, mn = int(m.group(1)), int(mn) * (10 if len(mn) == 1 else 1)     # « 9.5 » = 9 h 50
    if h > 23 or mn > 59:
        return None
    return h * 60 + mn


# ───────────────────────────── vues dessinées ─────────────────────────────

def _police(px=11, gras=False):
    f = QFont("Verdana")
    f.setPixelSize(px)
    f.setBold(gras)
    return f


def _ecrire_libelle_repos(p, base, rect, px=12, heure=""):
    """[AGENDA-LIBELLE-REPOS] le libellé des repos hebdomadaires, centré dans la
    demi-journée de repos (dessiné avant les évènements, qui passent dessus).
    Renvoie le rectangle du texte écrit (None si rien) : voir [AGENDA-TRAIT-HEURE]."""
    t = base.libelle_repos()
    if not t or rect.width() < 20 or rect.height() < 10:
        return None
    if heure:                              # [AGENDA-REPOS-HEURES]
        t = f"{heure} {t}"
    p.save()
    p.setFont(_police(int(min(px, max(8, rect.height() - 4))), True))
    p.setPen(QColor(couleur_texte_auto(base.couleur_repos())))
    fm = QFontMetrics(p.font())
    zone = rect.adjusted(3, 1, -3, -1)
    # [AGENDA-REPOS-2-LIGNES] 10/12 (demandé) : sur plusieurs lignes quand la case
    # est assez haute (SEMAINE…), coupé en « … » seulement si ça ne tient pas
    mots = _flag(Qt.AlignmentFlag.AlignCenter) | _flag(Qt.TextFlag.TextWordWrap)
    ok = False
    if fm.horizontalAdvance(t) > zone.width():
        # police réduite (jusqu'à 8 px) tant que le mot le plus long dépasse
        taille = p.font().pixelSize()
        while True:
            fm = QFontMetrics(p.font())
            large = max((fm.horizontalAdvance(m) for m in t.split()), default=0)
            besoin = fm.boundingRect(QRectF(zone).toRect(), mots, t)
            if large <= zone.width() and besoin.height() <= zone.height():
                ok = True
                break
            if taille <= 8:
                break
            taille -= 1
            p.setFont(_police(taille, True))
        if not ok:
            p.setFont(_police(int(min(px, max(8, rect.height() - 4))), True))
            fm = QFontMetrics(p.font())
    if ok:
        p.drawText(zone, mots, t)
        place = QRectF(fm.boundingRect(QRectF(zone).toRect(), mots, t))
    else:
        coupe = fm.elidedText(t, Qt.TextElideMode.ElideRight, int(zone.width()))
        p.drawText(zone, _flag(Qt.AlignmentFlag.AlignCenter), coupe)
        place = QRectF(fm.boundingRect(QRectF(zone).toRect(), _flag(Qt.AlignmentFlag.AlignCenter), coupe))
    p.restore()
    return place


# [AGENDA-REPOS-HARMONISE] 12/12 (demandé) : MOIS et SEMAINES, « REPOS HEBDOMADAIRE »
# même taille dans toutes les cases et centré pareil le matin et l'après-midi.
# Avant : le matin était écrit dans une zone décalée de 30 px (le numéro du jour),
# donc pas centré et plus étroit (police réduite plus souvent que l'après-midi).
NUMERO_JOUR_H = 22         # hauteur du numéro du jour en haut de la case


def _taille_libelle_repos(base, larg, haut, px):
    """Une seule taille pour toute la vue : la plus grande (≤ px, ≥ 8) pour
    laquelle le libellé, à la ligne si besoin, tient dans larg × haut."""
    t = base.libelle_repos()
    if not t:
        return px
    larg, haut = larg - 6, haut - 2
    mots = _flag(Qt.AlignmentFlag.AlignCenter) | _flag(Qt.TextFlag.TextWordWrap)
    for taille in range(int(px), 7, -1):
        fm = QFontMetrics(_police(taille, True))
        large = max((fm.horizontalAdvance(m) for m in t.split()), default=0)
        if large <= larg and fm.boundingRect(QRect(0, 0, max(1, int(larg)), 10000), mots, t).height() <= haut:
            return taille
    return 8


def _libelle_repos_case(p, base, x, y, cw, ch, matin, taille, bas=None):
    """Demi-journée de repos d'une case MOIS / SEMAINES : toute la largeur ; le
    matin, le texte centré dans sa moitié descend juste sous le numéro du jour
    s'il le toucherait. [AGENDA-REPOS-SANS-CHEVAUCHER] 12/12 (demandé) : bas =
    bas des puces du jour ; le libellé se met dans la place libre dessous, et
    n'est pas écrit s'il n'y en a pas assez (plus rien ne se chevauche)."""
    t = base.libelle_repos()
    if not t:
        return
    rect = QRectF(x, y if matin else y + ch / 2, cw, ch / 2)
    if bas is not None and bas > rect.top() + (NUMERO_JOUR_H if matin else 0):
        haut = rect.bottom() - bas - 2
        if haut < QFontMetrics(_police(8, True)).height() + 2:
            return
        _ecrire_libelle_repos(p, base, QRectF(x, bas + 2, cw, haut), taille)
        return
    if matin:
        mots = _flag(Qt.AlignmentFlag.AlignCenter) | _flag(Qt.TextFlag.TextWordWrap)
        fm = QFontMetrics(_police(taille, True))
        h = fm.boundingRect(QRect(0, 0, max(1, int(cw - 6)), 10000), mots, t).height()
        if (rect.height() - h) / 2 < NUMERO_JOUR_H:
            rect = QRectF(x, y + NUMERO_JOUR_H, cw, max(10.0, ch / 2 - NUMERO_JOUR_H))
    _ecrire_libelle_repos(p, base, rect, taille)


class _VueDessinee(QWidget):
    """Clic = fiche à droite ; double-clic = vue JOUR sur ce jour / cette ligne
    (sur un évènement : fenêtre « Modifier l'évènement »)."""
    TAILLE_PUCE = 11      # [AGENDA-TAILLE-TEXTE] texte des blocs (px)
    choisi = Signal(str, object)  # date ISO, id de ligne (ou None)
    aller = Signal(str, object)
    # [AGENDA-ROULETTE-VUES] 09/12 (demandé) : roulette = période d'avant / d'après,
    # dans SEMAINE, MOIS et ANNÉE comme dans SEMAINES
    decaler = Signal(int)
    # [AGENDA-SUPPR-EVENEMENT] 10/12 (demandé) : petite croix en haut à droite
    # de chaque case d'évènement + clic droit « Supprimer l'évènement »
    supprimer = Signal(object)    # dict de l'évènement (evenements_jour)
    # [AGENDA-SUPPR-SERIE] 10/12 (demandé) : clic droit « Supprimer toute la série »
    supprimer_serie = Signal(object)
    # [AGENDA-MODIFIER-EVENEMENT] 10/12 (demandé) : double-clic sur un évènement
    # ou clic droit « Modifier l'évènement… »
    modifier = Signal(object)
    # [AGENDA-NOUVEAU-CRENEAU] 10/12 (demandé) : double-clic sur une tranche
    # horaire (JOUR, SEMAINE) ou clic droit « Nouvel évènement » = fenêtre
    # « Nouvel évènement » avec le jour et l'heure de début déjà remplis
    nouveau = Signal(str, object)     # date ISO, minutes depuis minuit (ou None)
    # [AGENDA-GLISSER-COMPTEUR] 17/12 (demandé) : carte de compteur lâchée ici
    nouveau_compteur = Signal(str, object, str)   # date ISO, minutes (ou None), colonne

    def dragEnterEvent(self, e):
        if e.mimeData().hasFormat(MIME_COMPTEUR):
            e.acceptProposedAction()

    def dragMoveEvent(self, e):
        if e.mimeData().hasFormat(MIME_COMPTEUR) and self._creneau(e.position())[0]:
            e.acceptProposedAction()
        else:
            e.ignore()

    def dropEvent(self, e):
        if not e.mimeData().hasFormat(MIME_COMPTEUR):
            return
        d_iso, mn = self._creneau(e.position())
        if not d_iso:
            return
        e.acceptProposedAction()
        col = bytes(e.mimeData().data(MIME_COMPTEUR)).decode("utf-8")
        # après la fin du glisser (sinon la fenêtre s'ouvre pendant le dépôt)
        QTimer.singleShot(0, lambda: self.nouveau_compteur.emit(d_iso, mn, col))

    def _peut_defiler(self, sens):
        """SEMAINE : tant que les heures défilent, la roulette les fait défiler."""
        return False

    def _creneau(self, p):
        """[AGENDA-NOUVEAU-CRENEAU] (date ISO, minutes ou None) sous le point,
        ou (None, None). Ici : le jour seul ; SEMAINE et JOUR donnent l'heure."""
        d_iso, _ = self._zone(p)
        return d_iso, None

    def wheelEvent(self, e):
        dy = e.angleDelta().y()
        if dy and self._peut_defiler(-1 if dy > 0 else 1):
            self._cumul = 0
            e.ignore()
            return
        # [AGENDA-ROULETTE-2-CRANS] 13/12 (demandé) : 2 crans pour changer de période
        # (1 cran était trop sensible) ; un cran isolé est oublié après 1,5 s, et
        # un changement de sens repart de zéro
        maintenant = time.monotonic()
        if (maintenant - getattr(self, "_dernier_cran", 0) > 1.5
                or (dy > 0) != (getattr(self, "_cumul", 0) > 0)):
            self._cumul = 0
        self._dernier_cran = maintenant
        self._cumul = getattr(self, "_cumul", 0) + dy
        while abs(self._cumul) >= 240:
            sens = -1 if self._cumul > 0 else 1
            self._cumul += 240 * sens
            self.decaler.emit(sens)
        e.accept()

    def __init__(self, base, parent=None):
        super().__init__(parent)
        self.base = base
        self._zones = []
        self._puces = []          # [AGENDA-SUPPR-EVENEMENT] (rect, croix ou None, ev)
        self._croix_survol = None
        self.sel_id = None
        self.sel_date = None
        self._ev_sel = None       # [AGENDA-SUPPR-CLAVIER] (date, ligne, demi) cliqué
        self.setMouseTracking(True)
        self.setFocusPolicy(Qt.FocusPolicy.ClickFocus)
        self.setAcceptDrops(True)         # [AGENDA-GLISSER-COMPTEUR]

    def keyPressEvent(self, e):
        """[AGENDA-SUPPR-CLAVIER] 10/12 (demandé) : Suppr efface l'évènement cliqué."""
        if e.key() == Qt.Key.Key_Delete and self._ev_sel is not None:
            ev = next((ev for _, _, ev in self._puces
                       if (ev["date"], ev["ligne"], ev["demi"]) == self._ev_sel), None)
            self._ev_sel = None
            if ev is not None:
                self.supprimer.emit(ev)
            return
        super().keyPressEvent(e)

    def _zone(self, p):
        for rect, d_iso, lid, tip in reversed(self._zones):
            if rect.contains(p):
                return d_iso, lid
        return None, None

    def _puce_sous(self, p):
        """[AGENDA-SUPPR-EVENEMENT] (évènement, sur la croix ?) sous le point."""
        for rect, croix, ev in reversed(self._puces):
            if croix is not None and croix.adjusted(-1, -1, 1, 1).contains(p):
                return ev, True
            if rect.contains(p):
                return ev, False
        return None, False

    def leaveEvent(self, e):
        if self._croix_survol is not None:
            self._croix_survol = None
            self.update()
        super().leaveEvent(e)

    def contextMenuEvent(self, e):
        ev, _ = self._puce_sous(QPointF(e.pos()))
        m = QMenu(self)
        m.setStyleSheet("QMenu{background:#2a2a2a;color:white;border:1px solid #5a5a5a;"
                        "font-family:Verdana;font-size:11px;}"
                        "QMenu::item{padding:6px 20px;}QMenu::item:selected{background:#A52A2A;}")
        if ev is None:
            # [AGENDA-NOUVEAU-CRENEAU] clic droit sur une case vide
            d_iso, mn = self._creneau(QPointF(e.pos()))
            if not d_iso:
                return
            a_new = m.addAction(_T('Nouvel évènement…') if mn is None
                                else _TF('Nouvel évènement à {0}…', (fmt_heure(mn))))
            choix = m.exec(e.globalPos())
            if choix is None:
                return
            if choix is a_new:
                self.nouveau.emit(d_iso, mn)
            return
        # [AGENDA-RDV-DANS-PLAGE] 13/12 (demandé) : clic droit dans une plage
        # (JOUR, SEMAINE) = rendez-vous à l'heure visée, dessiné dans la plage
        d_rdv, mn_rdv = self._creneau(QPointF(e.pos()))
        a_rdv = None
        if d_rdv and mn_rdv is not None:
            a_rdv = m.addAction(_TF('Nouveau rendez-vous à {0}…', (fmt_heure(mn_rdv))))
            m.addSeparator()
        a_mod = m.addAction(_T('Modifier'))         # 12/12 (demandé)
        # [AGENDA-COPIER-EVENEMENT] 17/12 (demandé) : copie vers une autre date
        # ou en répétition (ex. tous les mercredis après-midi de l'année)
        a_copie = None if ev.get("repos") else m.addAction(_T("Copier vers d'autres dates…"))
        # [AGENDA-MODIFIER-SERIE] 17/12 (demandé) : « Modifier » = cette date seule
        a_mod_serie = m.addAction(_T('Modifier toute la série…')) if ev.get("serie") else None
        a_sup = m.addAction(_T('Supprimer'))
        a_serie = m.addAction(_T('Supprimer toute la série…')) if ev.get("serie") else None
        choix = m.exec(e.globalPos())
        if choix is None:
            return
        if a_rdv is not None and choix is a_rdv:
            self.nouveau.emit(d_rdv, mn_rdv)
        elif choix is a_mod:
            self.modifier.emit(ev)
        elif a_copie is not None and choix is a_copie:
            self.modifier.emit(dict(ev, copie=True))
        elif a_mod_serie is not None and choix is a_mod_serie:
            self.modifier.emit(dict(ev, serie_entiere=True))
        elif choix is a_sup:
            self.supprimer.emit(ev)
        elif a_serie is not None and choix is a_serie:
            self.supprimer_serie.emit(ev)

    def mousePressEvent(self, e):
        if e.button() == Qt.MouseButton.LeftButton:
            ev, sur_croix = self._puce_sous(e.position())
            if sur_croix:
                self._croix_survol = None
                self._ev_sel = None
                self.supprimer.emit(ev)
                return
            # [AGENDA-SUPPR-CLAVIER] l'évènement cliqué (Suppr l'efface)
            self._ev_sel = (ev["date"], ev["ligne"], ev["demi"]) if ev is not None else None
            self.setFocus(Qt.FocusReason.MouseFocusReason)
        d_iso, lid = self._zone(e.position())
        if d_iso:
            self.sel_id, self.sel_date = lid, d_iso
            self.update()
            self.choisi.emit(d_iso, lid)

    def mouseDoubleClickEvent(self, e):
        ev, sur_croix = self._puce_sous(e.position())
        if ev is not None and not sur_croix:
            self.modifier.emit(ev)
            return
        d_iso, mn = self._creneau(e.position())
        if d_iso and mn is not None:
            self.nouveau.emit(d_iso, mn)      # [AGENDA-NOUVEAU-CRENEAU]
            return
        # [AGENDA-DBLCLIC-JOURNEE] 13/12 (demandé) : JOUR / SEMAINE, double-clic sur la
        # ligne JOURNÉE → fenêtre NOUVEAU, « Toute la journée » déjà cochée
        if d_iso and getattr(self, "_grille", None) is not None:
            self.nouveau.emit(d_iso, "J")
            return
        d_iso, lid = self._zone(e.position())
        if d_iso:
            self.aller.emit(d_iso, lid)

    def mouseMoveEvent(self, e):
        p = e.position()
        ev, sur_croix = self._puce_sous(p)
        survol = (ev["date"], ev["ligne"], ev["demi"]) if sur_croix else None
        if survol != self._croix_survol:
            self._croix_survol = survol
            self.update()
        if sur_croix:
            self.setToolTip(_T('Retirer le repos de ce jour (Ctrl+Z annule)') if ev.get("repos")
                            else _T("Supprimer l'évènement (Ctrl+Z annule)"))
            self.setCursor(Qt.CursorShape.PointingHandCursor)
            return
        for rect, d_iso, lid, tip in reversed(self._zones):
            if rect.contains(p):
                self.setToolTip(sans_html(tip))
                self.setCursor(Qt.CursorShape.PointingHandCursor)
                return
        self.setToolTip("")
        self.unsetCursor()

    @staticmethod
    def _texte_autour_croix(p, zone, texte, fm, croix, retrait):
        """[AGENDA-CROIX-TEXTE] 11/12 : texte à la ligne dans « zone » ; seules les
        lignes à la hauteur de la croix sont raccourcies, les suivantes prennent
        toute la largeur. Un mot trop long est coupé ; s'il manque de la place,
        la dernière ligne visible finit par « … ». Renvoie les rectangles des
        lignes écrites (voir [AGENDA-TRAIT-HEURE])."""
        larg = zone.width()
        places = []
        if larg < 4:
            return places
        bas_croix = croix.bottom() if croix is not None else zone.top() - 1
        t = texte.replace("\n", " ")
        opt = QTextOption()
        opt.setWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)
        lay = QTextLayout(t, p.font())
        lay.setTextOption(opt)
        lay.beginLayout()
        lignes, y, reste = [], zone.top(), False
        while True:
            if y + fm.height() > zone.bottom() + 1:
                reste = True
                break
            ligne = lay.createLine()
            if not ligne.isValid():
                break
            w = larg - retrait if y < bas_croix else larg
            w = max(1.0, w)
            ligne.setLineWidth(w)
            lignes.append((ligne.textStart(), ligne.textLength(), w, y))
            y += fm.height()
        lay.endLayout()
        # [AGENDA-CLOCHE] positions de Qt comptées en UTF-16 : 🔔 y compte pour deux
        t16 = t.encode("utf-16-le", "surrogatepass")

        def part(a, b=None):
            return t16[2 * a:None if b is None else 2 * b].decode("utf-16-le", "replace")
        if reste and lignes and lignes[-1][0] + lignes[-1][1] >= len(t16) // 2:
            reste = False
        for i, (deb, n, w, yl) in enumerate(lignes):
            if reste and i == len(lignes) - 1:
                s = re.sub(r" +", " · ", part(deb)).strip()
                s = fm.elidedText(s, Qt.TextElideMode.ElideRight, int(w))
            else:
                s = part(deb, deb + n).replace(" ", "").rstrip()
            p.drawText(QPointF(zone.left(), yl + fm.ascent()), s)
            if s:
                places.append(QRectF(zone.left(), yl, fm.horizontalAdvance(s), fm.height()))
        return places

    @staticmethod
    def _texte_puce(ev):
        texte = ((ev.get("cloche") or "")           # [AGENDA-CLOCHE]
                 + (f"{ev['heure']} " if ev["heure"] and ev["deb"] is not None else "") + ev["titre"])
        if ev["lieu"]:
            texte += f" · {ev['lieu']}"
        # [AGENDA-DESC-PLAGE] 10/12 (demandé) : la description sous le titre, si choisi
        if ev.get("desc_plage") and ev.get("desc"):
            texte += _T('\n\nDescription :\n') + ev["desc"]
        return texte

    # ── [AGENDA-PUCE-A-LA-LIGNE] 12/12 (demandé) : MOIS et SEMAINES, le texte d'un
    # évènement passe à la ligne s'il y a la place en hauteur dans la case du jour ──
    def _hauteur_puce(self, ev, larg, hl):
        """Hauteur de puce qu'il faut pour voir tout le texte, à la ligne, dans
        une puce de largeur larg (même taille de caractères que sur une ligne)."""
        cap = hl - 6
        taille = ev.get("taille") or self.TAILLE_PUCE
        if not isinstance(taille, (int, float)) or isinstance(taille, bool):
            taille = self.TAILLE_PUCE
        f = _police(int(min(taille, max(8, cap))), ev.get("gras", True))
        fm = QFontMetrics(f)
        zl = larg - 6
        if zl < 4:
            return hl - 2
        cote = 17 if larg >= 40 else 0             # croix (voir _puce)
        opt = QTextOption()
        opt.setWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)
        lay = QTextLayout(self._texte_puce(ev).replace("\n", " "), f)
        lay.setTextOption(opt)
        lay.beginLayout()
        n, y = 0, 1
        while n < 60:
            ligne = lay.createLine()
            if not ligne.isValid():
                break
            ligne.setLineWidth(max(1.0, zl - cote if y < 1 + cote else zl))
            n += 1
            y += fm.height()
        lay.endLayout()
        if n <= 1:
            return hl - 2
        return n * fm.height() + 4

    # [AGENDA-REPOS-EMPILE] 12/12 (demandé) : MOIS / SEMAINES, la case est empilée
    # sans trou ni chevauchement : numéro, puces, puis le jaune du repos qui
    # commence juste sous la dernière puce (avant : moitié fixe → espace noir sous
    # TÉLÉTRAVAIL, ou jaune qui passait sous les puces). Repos du matin seul :
    # bande jaune en haut (numéro + libellé), les puces dessous.
    def _repos_avant(self, p, x, y, cw, ch, rm, ra, evs, t_repos):
        """Fonds de repos peints avant les puces ; renvoie (haut des puces, zt)."""
        repos = QColor(self.base.couleur_repos())      # [AGENDA-COULEUR-EXACTE] opaque
        if rm and ra:
            # [AGENDA-REPOS-CASE-JOURNEE] 13/12 (demandé) : jour de repos entier =
            # une seule mention, en haut sous le numéro (comme une journée), les
            # puces dessous ; avant : « REPOS HEBDOMADAIRE » écrit deux fois
            p.fillRect(QRectF(x, y, cw, ch), repos)
            if not self.base.libelle_repos():
                return y + 23, None
            mots = _flag(Qt.AlignmentFlag.AlignCenter) | _flag(Qt.TextFlag.TextWordWrap)
            lh = QFontMetrics(_police(t_repos, True)).boundingRect(
                QRect(0, 0, max(1, int(cw - 6)), 10000), mots, self.base.libelle_repos()).height()
            haut = min(ch - NUMERO_JOUR_H, lh + 4)
            _ecrire_libelle_repos(p, self.base, QRectF(x, y + NUMERO_JOUR_H, cw, haut), t_repos)
            return y + NUMERO_JOUR_H + haut + 2, None
        if rm:
            if not evs:
                p.fillRect(QRectF(x, y, cw, ch / 2), repos)
                return y + 23, None
            mots = _flag(Qt.AlignmentFlag.AlignCenter) | _flag(Qt.TextFlag.TextWordWrap)
            lh = QFontMetrics(_police(t_repos, True)).boundingRect(
                QRect(0, 0, max(1, int(cw - 6)), 10000), mots, self.base.libelle_repos() or "").height()
            zt = min(ch / 2, NUMERO_JOUR_H + lh + 6)
            p.fillRect(QRectF(x, y, cw, zt), repos)
            return y + zt + 2, zt
        return y + 23, None

    def _repos_apres(self, p, x, y, cw, ch, rm, ra, evs, bas, t_repos, zt):
        """Fond (après-midi seul) et libellés de repos, peints après les puces."""
        if rm and ra:
            return                 # [AGENDA-REPOS-CASE-JOURNEE] déjà écrit en haut
        elif rm:
            if zt is None:
                _libelle_repos_case(p, self.base, x, y, cw, ch, True, t_repos)
            else:
                _ecrire_libelle_repos(p, self.base, QRectF(x, y + NUMERO_JOUR_H, cw, zt - NUMERO_JOUR_H),
                                      t_repos)
        elif ra:
            haut = (bas + 1) if evs else y + ch / 2
            if y + ch - haut < 2:
                return
            zone = QRectF(x, haut, cw, y + ch - haut)
            p.fillRect(zone, QColor(self.base.couleur_repos()))
            if zone.height() >= QFontMetrics(_police(t_repos, True)).height() + 6:
                if evs:
                    _ecrire_libelle_repos(p, self.base, zone.adjusted(0, 1, 0, 0), t_repos)
                else:
                    _libelle_repos_case(p, self.base, x, y, cw, ch, False, t_repos)

    # ── [AGENDA-JOUR-ACTUEL] 18/12 (demandé) ──
    @staticmethod
    def _cadre_auj(p, r, ep, couleur):
        """Cadre plein de ep pixels, entièrement à l'intérieur de r."""
        c = QColor(couleur)
        if ep > 0:
            p.fillRect(QRectF(r.left(), r.top(), r.width(), ep), c)
            p.fillRect(QRectF(r.left(), r.bottom() - ep, r.width(), ep), c)
            p.fillRect(QRectF(r.left(), r.top(), ep, r.height()), c)
            p.fillRect(QRectF(r.right() - ep, r.top(), ep, r.height()), c)

    def _placer_puces(self, p, x, y, larg, dispo, evs, d_iso, hl, coul_autres="#AAAAAA"):
        """Puces d'un jour sous le numéro : chacune prend la hauteur de son texte
        tant que les suivantes gardent au moins une ligne ; sinon une ligne
        chacune et « + n autres » comme avant. Renvoie le bas de la dernière puce
        (y si aucune). [AGENDA-EVENEMENT-JOURNEE] 12/12 (demandé) : les évènements
        cochés passent toujours en premier, en début de journée."""
        if not evs:
            return y
        # [AGENDA-JOURNEE-EN-TETE] 17/12 (demandé) : les évènements « toute la journée »
        # (et le repos d'une journée) passent aussi au-dessus des évènements du jour
        evs = sorted(evs, key=lambda e: not (e.get("evenement")
                                             or (e["demi"] == "J" and e["deb"] is None)))
        if len(evs) * hl > dispo:
            place = max(0, int(dispo // hl))
            for j, ev in enumerate(evs[:place]):
                if j == place - 1 and len(evs) > place:
                    p.setPen(QColor(coul_autres))
                    p.setFont(_police(11))
                    p.drawText(QRectF(x + 1, y + j * hl, larg - 2, hl), _flag(Qt.AlignmentFlag.AlignVCenter),
                               _TF('+ {0} autres', (len(evs) - j)))
                    break
                self._puce(p, QRectF(x, y + j * hl, larg, hl - 2), ev, d_iso, taille_max=hl - 6)
            return y + place * hl
        reste = dispo
        for j, ev in enumerate(evs):
            suivants = (len(evs) - j - 1) * hl
            h = max(hl - 2, min(self._hauteur_puce(ev, larg, hl), reste - suivants - 2))
            self._puce(p, QRectF(x, y, larg, h), ev, d_iso, taille_max=hl - 6)
            y += h + 2
            reste -= h + 2
        return y

    def _noter_textes(self, rect, places):
        """[AGENDA-TRAIT-HEURE] JOUR / SEMAINE : retient où sont les textes et les
        croix, que le trait de l'heure contourne. Un bloc peint dans rect recouvre
        ce qui était écrit dessous : ces textes-là ne comptent plus."""
        textes = getattr(self, "_textes", None)
        if textes is not None:
            textes[:] = [t for t in textes if not rect.contains(t.center())]
            textes.extend(places)

    def _place_titre(self, rect, ev, caches):
        """[AGENDA-TITRE-DESSOUS] 22/12/2026 (demandé) : partie de la plage « rect » que ne
        recouvrent pas les rendez-vous dessinés dedans (caches = [(haut, bas)]) : la
        première, de haut en bas, où le titre tient en entier, sinon la plus grande.
        None = aucune place pour une ligne."""
        taille = ev.get("taille")
        if not isinstance(taille, (int, float)) or isinstance(taille, bool):
            taille = self.TAILLE_PUCE
        fm = QFontMetrics(_police(int(taille), ev.get("gras", True)))
        libres, bas = [], rect.top()
        for h, b in sorted(caches) + [(rect.bottom(), rect.bottom())]:
            if h - bas >= fm.height() + 2:
                libres.append(QRectF(rect.left(), bas, rect.width(), h - bas))
            bas = max(bas, b)
        if not libres:
            return None
        larg = int(max(20, rect.width() - 26))       # 26 = marges et croix
        besoin = fm.boundingRect(QRect(0, 0, larg, 10000), _flag(Qt.TextFlag.TextWordWrap),
                                 self._texte_puce(ev)).height() + 2
        return next((z for z in libres if z.height() >= besoin), max(libres, key=lambda z: z.height()))

    def _puce(self, p, rect, ev, d_iso, estompe=False, taille_max=None, place=None):
        # [AGENDA-COULEUR-EXACTE] 09/12 : la couleur de la catégorie telle
        # quelle ; l'ancienne transparence (62 %) sur fond sombre la faussait
        # (jaune → olive, rouge → bordeaux). Sans heure = bord pointillé seul.
        p.fillRect(rect, QColor(ev["bg"]))
        if est_sans_couleur(ev["bg"]) and not estompe:      # [SANS-COULEUR] simple contour
            p.setPen(QPen(QColor("#5a5a5a"), 1))
            p.drawRect(rect.adjusted(0, 0, -1, -1))
        if estompe:
            p.setPen(QPen(QColor("#BBBBBB"), 1, Qt.PenStyle.DashLine))
            p.drawRect(rect.adjusted(0, 0, -1, -1))
        p.setPen(QColor(ev["fg"]))
        texte = self._texte_puce(ev)
        # [AGENDA-SUPPR-EVENEMENT] croix en haut à droite (si la case est assez large)
        croix = None
        # [AGENDA-TITRE-DESSOUS] titre et croix dans la partie visible de la plage
        vu = rect if place is None else place
        zone = vu.adjusted(3, 1, -3, -1)
        # 10/12 (demandé) : un vrai petit bouton rouge, qui s'allume au survol
        if vu.width() >= 40 and vu.height() >= 13:
            cote = min(17, vu.height() - 2)
            croix = QRectF(vu.right() - cote - 1, vu.top() + 1, cote, cote)
            # [AGENDA-CROIX-TEXTE] 11/12 : plus de retrait sur toute la hauteur,
            # le texte contourne la croix (voir _texte_autour_croix)
            survol = self._croix_survol == (ev["date"], ev["ligne"], ev["demi"])
            p.save()
            p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
            # survol = doré #DAA520 + croix noire, comme les autres boutons (10/12)
            p.setPen(QPen(QColor("#000000" if survol else "#5a0000"), 1))
            p.setBrush(QColor("#DAA520" if survol else "#A52A2A"))
            p.drawRoundedRect(croix.adjusted(0.5, 0.5, -0.5, -0.5), 3, 3)
            p.setPen(QPen(QColor("#000000" if survol else "#FFFFFF"), 2, Qt.PenStyle.SolidLine,
                          Qt.PenCapStyle.RoundCap))
            m = cote * 0.3
            c = croix.adjusted(m, m, -m, -m)
            p.drawLine(c.topLeft(), c.bottomRight())
            p.drawLine(c.topRight(), c.bottomLeft())
            p.restore()
            p.setPen(QColor(ev["fg"]))
        self._puces.append((rect, croix, ev))
        # [AGENDA-TAILLE-EVENEMENT] 10/12 (demandé) : taille choisie dans la fenêtre de
        # l'évènement ; ramenée à la hauteur de la case pour qu'une ligne tienne (MOIS…)
        taille = ev.get("taille") or self.TAILLE_PUCE
        if isinstance(taille, (int, float)) and not isinstance(taille, bool):
            # [AGENDA-PUCE-A-LA-LIGNE] puce sur plusieurs lignes : même taille que sur une
            taille = int(min(taille, max(8, (vu.height() - 4) if taille_max is None else taille_max)))
        else:
            taille = self.TAILLE_PUCE
        p.setFont(_police(taille, ev.get("gras", True)))     # [AGENDA-GRAS]
        fm = QFontMetrics(p.font())
        # [AGENDA-CROIX-TEXTE] 11/12 (demandé) : la croix ne cache plus le texte
        # et ne lui prend sa largeur qu'à sa hauteur à elle
        retrait = (zone.right() - croix.left() + 2) if croix is not None else 0
        if zone.height() >= 2 * fm.height() + 2:
            places = self._texte_autour_croix(p, zone, texte, fm, croix, retrait)
        else:
            z1 = zone.adjusted(0, 0, -retrait, 0)
            coupe = fm.elidedText(re.sub(r"\n+", " · ", texte), Qt.TextElideMode.ElideRight,
                                  int(max(0, z1.width())))
            p.drawText(z1, _flag(Qt.AlignmentFlag.AlignLeft) | _flag(Qt.AlignmentFlag.AlignVCenter), coupe)
            places = [QRectF(z1.left(), z1.center().y() - fm.height() / 2,
                             fm.horizontalAdvance(coupe), fm.height())]
        self._noter_textes(rect, places + ([croix] if croix is not None else []))
        if ev["ligne"] is not None and ev["ligne"] == self.sel_id:
            p.setPen(QPen(QColor("#FFFFFF"), 2))
            p.drawRect(rect.adjusted(1, 1, -1, -1))
        self._zones.append((rect, d_iso, ev["ligne"], texte + _T('\n(double-clic : modifier)')))

    def _evs_case(self, d_iso):
        """[AGENDA-REPOS-COMME-EVENEMENT] MOIS / SEMAINES : le repos en premier,
        puis les évènements du jour. 17/12 (demandé) : le repos d'une journée entière
        (dimanche, lundi) est en tête comme les évènements « toute la journée » ;
        un repos de l'après-midi seul (samedi) vient après les évènements."""
        rep = evenements_repos(self.base, d_iso)
        res = [e for e in rep if e["demi"] != "A"] + evenements_jour(self.base, d_iso)
        for r in (e for e in rep if e["demi"] == "A"):
            # [AGENDA-REPOS-HEURES] avec une heure : avant ce qui commence plus tard (soirée)
            k = len(res)
            while (r["deb"] is not None and k and res[k - 1]["deb"] is not None
                   and not res[k - 1].get("evenement") and res[k - 1]["deb"] > r["deb"]):
                k -= 1
            res.insert(k, r)
        return res


class VueSemaine(_VueDessinee):
    # [AGENDA-SEMAINE-24H] 12/12 (demandé) : 0 h à 24 h (avant : 7 h à 21 h, 44 px
    # par heure) ; les heures s'étirent pour remplir la hauteur, comme en JOUR
    H0, H1, PX, TETE, LIGNE_TJ = 0, 24, 20, 30, 23
    TAILLE_PUCE = 13      # [AGENDA-TAILLE-TEXTE] 10/12 (demandé) : plus gros en jour/semaine
    CLE = "semaine"       # [AGENDA-COULEURS-VUES]
    NB = 7                # nombre de jours affichés côte à côte
    barre = None          # ascenseur à droite de la vue (_ZoneHeures)
    haut = None           # première heure visible (ex. 9.5 = 9 h 30)

    # [AGENDA-HEURES-DEFILANTES] 22/12/2026 (demandé) : les 24 heures existent toujours ; « Affichage de la
    # journée » donne les heures visibles à l'ouverture. Le reste : ascenseur, main (bouton enfoncé, tirer)
    # ou roulette sur la colonne des heures ; ailleurs la roulette change de période. H0 et H1 = première
    # et dernière heures VISIBLES (à virgule). Avant : les heures hors réglage n'étaient pas dessinées.
    def _place_heures(self):
        return max(3 * self.PX, self.height() - self.TETE - getattr(self, "hauteur_tj", 0) - 40)

    def _px(self):
        """Hauteur d'une heure, en pixels : les heures du réglage remplissent la hauteur (PX au moins)."""
        h0, h1 = self.base.heures_affichees()
        return max(self.PX, self._place_heures() / (h1 - h0))

    def _caler(self, haut=None):
        """Place la première heure visible (bornée à la journée) et règle l'ascenseur."""
        if haut is not None:
            self.haut = haut
        if self.haut is None:
            return
        visibles = min(24, self._place_heures() / self._px())
        self.haut = min(max(0, self.haut), 24 - visibles)
        self.H0, self.H1 = self.haut, self.haut + visibles
        b = self.barre
        if b is not None:
            b.blockSignals(True)
            b.setRange(0, round((24 - visibles) * 60))
            b.setPageStep(round(visibles * 60))
            b.setSingleStep(30)
            b.setValue(round(self.haut * 60))
            b.blockSignals(False)
            b.setVisible(b.maximum() > 0)
        self.update()

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self._caler()

    def _defilable(self):
        return self.barre is not None and self.barre.maximum() > 0

    def _sur_heures(self, p):
        g = getattr(self, "_grille", None)
        return g is not None and p.x() < g[0] and p.y() >= g[2]

    def wheelEvent(self, e):
        if self._defilable() and self._sur_heures(e.position()):
            self._caler(self.haut - e.angleDelta().y() / 120)      # un cran = une heure
            e.accept()
            return
        super().wheelEvent(e)

    _tire = None          # main : (y du clic, première heure visible à ce moment, a bougé ?)

    def mousePressEvent(self, e):
        self._tire = None
        p = e.position()
        if e.button() == Qt.MouseButton.LeftButton:
            for rect, heure in getattr(self, "_reperes", []):
                if rect.contains(p):
                    self._caler(heure)
                    return
            g = getattr(self, "_grille", None)
            if self._defilable() and g is not None and p.y() >= g[2] and not self._puce_sous(p)[1]:
                self._tire = t = (p.y(), self.haut, False)
                # 22/12 (demandé) : la main apparaît dès que le bouton est maintenu, sans attendre le mouvement
                QTimer.singleShot(200, self, lambda: self._prendre(t))
        super().mousePressEvent(e)

    def _prendre(self, t):
        if self._tire is t and QApplication.mouseButtons() & Qt.MouseButton.LeftButton:
            self._tire = (t[0], t[1], True)
            self.setToolTip("")
            self.setCursor(Qt.CursorShape.ClosedHandCursor)

    def mouseMoveEvent(self, e):
        p = e.position()
        if self._tire is not None and e.buttons() & Qt.MouseButton.LeftButton:
            y, haut, bouge = self._tire
            if bouge or abs(p.y() - y) >= 3:
                self._tire = (y, haut, True)
                self.setCursor(Qt.CursorShape.ClosedHandCursor)
                self._caler(haut - (p.y() - y) / self._px())
            return
        super().mouseMoveEvent(e)
        if self._defilable() and self._sur_heures(p):
            self.setCursor(Qt.CursorShape.OpenHandCursor)
            self.setToolTip(_T('Faire défiler les heures : roulette ici,\nou bouton gauche enfoncé et tirer'))

    def mouseReleaseEvent(self, e):
        if self._tire is not None and self._tire[2]:
            self.unsetCursor()
        self._tire = None
        super().mouseReleaseEvent(e)

    def _repere(self, p, x, larg, y0, y1, evs):
        """Petite flèche dorée quand un rendez-vous est au-dessus ou au-dessous des heures visibles
        (« ▲ 9.30 ») ; un clic y va."""
        def bornes(e):
            a = e["deb"] if e["deb"] is not None else (8 * 60 if e["demi"] in "MJ" else 14 * 60)
            return a, e["fin"] if e["fin"] is not None else a + 60
        dessus = [bornes(e) for e in evs if bornes(e)[1] <= self.H0 * 60]
        dessous = [bornes(e) for e in evs if bornes(e)[0] >= self.H1 * 60]
        p.setFont(_police(10, True))
        for liste, signe, y in ((dessus, "▲", y0 + 2), (dessous, "▼", y1 - 17)):
            if not liste:
                continue
            mn = max(liste)[0] if signe == "▲" else min(liste)[0]
            t = f"{signe} {mn // 60}.{mn % 60:02d}" if mn % 60 else f"{signe} {mn // 60} h"
            w = min(larg - 4, p.fontMetrics().horizontalAdvance(t) + 12)
            r = QRectF(x + (larg - w) / 2, y, w, 15)
            for _ in range(20):                   # jamais sur le texte d'un rendez-vous
                if not any(t_.intersects(r) for t_ in self._textes):
                    break
                r.translate(0, 4 if signe == "▲" else -4)
            p.setPen(QColor("#1e1e1e"))
            p.setBrush(QColor(OR))
            p.drawRect(r)
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.setPen(QColor("#000000"))
            p.drawText(r, _flag(Qt.AlignmentFlag.AlignCenter), t)
            self._reperes.append((r, mn / 60 - (0.25 if signe == "▲" else (self.H1 - self.H0) / 2)))

    def _creneau(self, p):
        """[AGENDA-NOUVEAU-CRENEAU] dans la grille des heures : le jour et
        l'heure à la demi-heure (9 h 40 → 9 h 30) ; ligne « journée » : le jour seul."""
        g = getattr(self, "_grille", None)
        if g is None or not hasattr(self, "jours"):
            return None, None
        gx, cw, y0, px = g
        x, y = p.x(), p.y()
        if x < gx or y < self.TETE or cw <= 0:
            return None, None
        i = int((x - gx) // cw)
        if not 0 <= i < self.NB:
            return None, None
        d_iso = self.jours[i]
        if y < y0:
            return d_iso, None
        mn = self.H0 * 60 + (y - y0) / px * 60
        if mn >= self.H1 * 60:
            return None, None          # sous la grille : compteurs
        mn = int(mn + 0.01) // 30 * 30
        return d_iso, mn

    def afficher(self, lundi):
        self.lundi = lundi
        self.jours = [(lundi + timedelta(i)).isoformat() for i in range(self.NB)]
        self.evs = {d: evenements_jour(self.base, d) for d in self.jours}
        # [AGENDA-HEURES-DEFILANTES] on garde la hauteur où l'on était, sauf si le réglage a changé
        heures = self.base.heures_affichees()
        if heures != getattr(self, "_reglage_heures", None):
            self._reglage_heures = heures
            self.haut = heures[0]
        # [AGENDA-EVENEMENT-JOURNEE] les évènements cochés vont en haut, même avec une heure
        self.tj = {d: [e for e in self.evs[d] if e.get("evenement")
                       or (e["deb"] is None and (e["demi"] == "J" or not e["jour"]))]
                   for d in self.jours}
        for d in self.jours:      # les évènements en premier, en début de journée
            self.tj[d].sort(key=lambda e: not e.get("evenement"))
        # [AGENDA-REPOS-EN-JOURNEE] 13/12 (demandé) : un jour de repos entier (matin et
        # après-midi, ex. dimanche et lundi) se met en haut, dans « journée », comme un
        # évènement de toute la journée, au lieu d'un grand bloc dans les heures
        # [AGENDA-REPOS-CASE-ENTIERE] « Toute la journée » décoché : pas de barre en haut, le repos
        # couvre toute la journée dans la grille des heures (matin puis après-midi)
        plein = self.base.repos_case_entiere()
        self.repos_entier = {d: all(self.base.repos_du_jour(d)) and not plein for d in self.jours}
        self.hauteur_tj = max(1, max(len(self.tj[d]) + self.repos_entier[d] for d in self.jours)) \
            * self.LIGNE_TJ + 6 + 2 * self.base.ligne_journee()[0]   # [AGENDA-LIGNE-JOURNEE] + cadre
        self._caler()

    def paintEvent(self, _e):
        if not hasattr(self, "jours"):
            return
        self._zones = []
        self._puces = []
        self._reperes = []
        self._textes = []           # [AGENDA-TRAIT-HEURE]
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, False)
        w = self.width()
        gx = 76
        px = self._px()
        cw = (w - gx) / self.NB
        fond_v, texte_v = self.base.couleurs_vue(self.CLE)      # [AGENDA-COULEURS-VUES]
        entete, trait = nuances_vue(fond_v)
        p.fillRect(self.rect(), QColor(fond_v))
        auj = date.today().isoformat()
        # [AGENDA-JOUR-ACTUEL] 18/12 (demandé) : fond et cadre de la colonne du jour
        # (pas en vue JOUR, où il n'y a qu'un jour) ; marges[d] = place laissée au cadre
        ia = self.jours.index(auj) if self.TETE and auj in self.jours else None
        ep, coul_auj, fond = self.base.jour_actuel() if ia is not None else (0, OR, None)
        marges = {d: 2 for d in self.jours}
        if ia is not None and ep:
            marges[auj] = max(2, ep + 1)
        ep_j, coul_j, fond_j = self.base.ligne_journee()      # [AGENDA-LIGNE-JOURNEE]
        # en-têtes
        p.fillRect(QRectF(0, 0, w, self.TETE), QColor(entete))
        for i, d in enumerate(self.jours if self.TETE else []):   # JOUR : pas d'en-tête
            dd = date.fromisoformat(d)
            r = QRectF(gx + i * cw, 0, cw, self.TETE)
            if d == auj:
                if coul_auj:                    # [SANS-COULEUR]
                    p.fillRect(r, QColor(coul_auj))
                if d == self.sel_date:          # jour choisi : trait blé sous le nom
                    p.fillRect(QRectF(r.left() + ep, r.bottom() - 4, cw - 2 * ep, 4), QColor(BLE))
            elif d == self.sel_date:
                choisi = "#3a3226" if couleur_texte_auto(fond_v) == "#FFFFFF" else BLE
                p.fillRect(r, QColor(choisi))
            p.setPen(QColor(couleur_texte_auto(coul_auj or entete) if d == auj
                            else couleur_texte_auto(choisi) if d == self.sel_date and fond_v != "#1e1e1e" else texte_v))
            p.setFont(_police(13, True))
            p.drawText(r, _flag(Qt.AlignmentFlag.AlignCenter), f"{JOURS[dd.weekday()]} {dd.day}")
            self._zones.append((r, d, None, _bulle_jour()))
        # journée
        y = self.TETE
        p.fillRect(QRectF(0, y, w, self.hauteur_tj), QColor(fond_j or "#252525"))
        if fond:                                  # [AGENDA-JOUR-ACTUEL]
            # au croisement avec la ligne JOURNÉE, le fond du jour actuel passe devant
            p.fillRect(QRectF(gx + ia * cw, y, cw, self.height() - y), QColor(fond))
        p.setPen(QColor(couleur_texte_auto(fond_j) if fond_j else "#FFFFFF"))
        # 13/12 (demandé) : JOURNÉE en majuscules, gras, blanc, aussi gros que la
        # colonne des heures le permet (largeur) sans dépasser la hauteur de la ligne
        taille_j = 12
        for t in range(30, 7, -1):
            fm_j = QFontMetrics(_police(t, True))
            if fm_j.horizontalAdvance(_T('JOURNÉE')) <= gx - 3 - ep_j and fm_j.height() <= self.LIGNE_TJ:
                taille_j = t
                break
        p.setFont(_police(taille_j, True))
        p.drawText(QRectF(ep_j, y + ep_j, gx - 3 - ep_j, self.LIGNE_TJ), _flag(Qt.AlignmentFlag.AlignRight)
                   | _flag(Qt.AlignmentFlag.AlignVCenter), _T('JOURNÉE'))
        # [AGENDA-REPOS-SOUS-JOURNEE] 12/12 : jour de repos entier = bande « journée »
        # en couleur de repos, peinte AVANT les évènements (avant : peinte après, elle
        # cachait les évènements de toute la journée du dimanche et du lundi ; le Dakar
        # restait invisible en SEMAINE, donc impossible à supprimer, mais visible en SEMAINES)
        # [AGENDA-JOURNEE-SANS-REPOS] 12/12 (demandé) : la bande « journée » reste
        # grise, le jaune du repos ne commence que sous le trait gris (grille des heures)
        for i, d in enumerate(self.jours):
            dec = 0
            # [AGENDA-LIGNE-JOURNEE] les évènements restent à l'intérieur du cadre
            x_p, y_p = gx + i * cw + marges[d], y + 3 + ep_j
            l_p = cw - marges[d] - (max(marges[d], ep_j + 1) if i == self.NB - 1 else marges[d])
            if self.repos_entier.get(d):          # [AGENDA-REPOS-EN-JOURNEE] en tête
                # [AGENDA-REPOS-COMME-EVENEMENT] 17/12 : une vraie barre (croix, clic droit,
                # double-clic = modifier), comme les autres évènements de la journée
                rr = QRectF(x_p, y_p, l_p, self.LIGNE_TJ - 2)
                self._puce(p, rr, evenements_repos(self.base, d)[0], d)
                dec = 1
            for k, ev in enumerate(self.tj[d]):
                self._puce(p, QRectF(x_p, y_p + (k + dec) * self.LIGNE_TJ,
                                     l_p, self.LIGNE_TJ - 2), ev, d)
        y0 = y + self.hauteur_tj
        self._grille = (gx, cw, y0, px)       # [AGENDA-NOUVEAU-CRENEAU]
        # grille des heures
        y_bas = y0 + (self.H1 - self.H0) * px
        for h in range(math.ceil(self.H0 - 0.001), math.floor(self.H1 + 0.001) + 1):
            yy = y0 + (h - self.H0) * px
            p.setPen(QColor(trait))
            p.drawLine(int(gx), int(yy), int(w), int(yy))
            if fond:          # [AGENDA-JOUR-ACTUEL] traits des heures visibles sur le fond choisi
                p.setPen(QColor("#888888" if couleur_texte_auto(fond) == "#000000" else "#7A6A45"))
                p.drawLine(int(gx + ia * cw), int(yy), int(gx + (ia + 1) * cw), int(yy))
            if h < 24 and yy < y_bas - 6:
                p.setPen(QColor(texte_v))   # 13/12 (demandé) : heures en blanc
                # [AGENDA-HEURE-SUR-TRAIT] 10/12 (demandé) : « 13 h » centré sur son
                # trait (avant : écrit dessous, un bloc fini à 13 h semblait s'arrêter
                # vers 12 h 45) ; la première heure reste sous son trait
                haut_txt = max(y0, yy - 8)
                p.drawText(QRectF(0, haut_txt, gx - 6, 16), _flag(Qt.AlignmentFlag.AlignRight)
                           | _flag(Qt.AlignmentFlag.AlignVCenter), f"{h} h")
        # [AGENDA-REPOS] matin = jusqu'à 13 h, après-midi = après
        repos = QColor(self.base.couleur_repos())      # [AGENDA-COULEUR-EXACTE] opaque
        # [AGENDA-RDV-SUR-REPOS] 20/12 (demandé) : un rendez-vous pendant le repos est
        # dessiné PAR-DESSUS, sur toute la largeur ; le repos reste visible avant et
        # après (du 10/12 au 20/12, il se mettait à côté).
        for i in range(self.NB + 1):
            p.setPen(QColor(trait))
            p.drawLine(int(gx + i * cw), int(y), int(gx + i * cw), int(y0 + (self.H1 - self.H0) * px))
        # [AGENDA-LIGNE-JOURNEE] cadre de toute la ligne ; celui du jour actuel, peint
        # à la fin, passe devant là où les deux se croisent
        self._cadre_auj(p, QRectF(0, y, w, self.hauteur_tj), ep_j, coul_j)
        for i, d in enumerate(self.jours):
            self._zones.append((QRectF(gx + i * cw, y, cw, self.hauteur_tj + (self.H1 - self.H0) * px),
                                d, None, _bulle_jour()))
        # [AGENDA-TRAIT-HEURE] le trait de l'heure actuelle est peint APRÈS les blocs.
        # 10/12 : il passait dessous (il barrait le titre d'un évènement en cours), mais
        # disparaissait donc derrière un rendez-vous ou un repos. 19/12 (demandé) :
        # toujours visible sur toute la largeur, interrompu seulement aux textes.
        repere_maintenant = None
        if auj in self.jours:
            mn = datetime.now().hour * 60 + datetime.now().minute
            if self.H0 * 60 <= mn <= self.H1 * 60:
                i = self.jours.index(auj)
                yy = y0 + (mn - self.H0 * 60) / 60 * px
                repere_maintenant = (gx + i * cw, yy)
        # blocs (rien ne dépasse des heures visibles)
        p.save()
        p.setClipRect(QRectF(0, y0, w, y_bas - y0 + 1))
        v0, v1 = self.H0 * 60, self.H1 * 60
        for i, d in enumerate(self.jours):
            blocs = []
            # [AGENDA-RDV-SUR-REPOS] repos à part : peints d'abord, hors des colonnes
            rm, ra = self.base.repos_du_jour(d)
            if self.repos_entier.get(d):          # [AGENDA-REPOS-EN-JOURNEE] déjà en haut
                rm = ra = False
            m0, m1 = 0, 24 * 60
            if rm and ra:                         # [AGENDA-REPOS-CASE-ENTIERE] un seul bloc, un libellé
                blocs.append([m0, m1, None, False, 0])
                rm = ra = False
            for oui, dr, a, b in ((rm, "M", 0, 13 * 60), (ra, "A", 13 * 60, 24 * 60)):
                if not oui:
                    continue
                h_rep = lire_heures(self.base.heures_repos(d, dr))     # [AGENDA-REPOS-HEURES]
                if h_rep[0] is not None:
                    a, b = h_rep
                if max(a, m0) < min(b, m1):
                    blocs.append([max(a, m0), min(b, m1), None, False, dr])
            for ev in self.evs[d]:
                if ev in self.tj[d]:
                    continue
                estompe = ev["deb"] is None
                a = ev["deb"] if ev["deb"] is not None else (8 * 60 if ev["demi"] in "MJ" else 14 * 60)
                b = ev["fin"] if ev["fin"] is not None else (a + (240 if estompe else 60))
                if estompe:             # matin / après-midi sans heure : ramené dans la grille
                    a = min(max(a, m0), m1 - 60)
                    b = min(max(b, a + 60), m1)
                blocs.append([a, b, ev, estompe, 0])
            blocs.sort(key=lambda x: x[0])
            # [AGENDA-RDV-DANS-PLAGE] 13/12 (demandé) : un rendez-vous plus court, compris
            # dans une plage (ex. visio 13 h 30 pendant FORMATION de 8 h à 18 h), est
            # dessiné DANS la plage, en retrait à gauche, au lieu d'être mis à côté
            evb = [bl for bl in blocs if bl[2] is not None]
            parent = {}
            for bl in evb:
                cands = [o for o in evb if o is not bl and o[0] <= bl[0] and o[1] >= bl[1]
                         and (o[1] - o[0]) > (bl[1] - bl[0])]
                if cands:
                    parent[id(bl)] = min(cands, key=lambda o: o[1] - o[0])
            # [AGENDA-RDV-DEBORDE] 31/12/2026 (demandé) : un rendez-vous qui commence pendant une
            # plage et finit après elle (17 h 30 - 19 h pendant 14 h - 18 h) est dessiné par-dessus,
            # comme s'il était dedans. Il reste à côté si la plage a commencé moins d'une heure
            # avant (son titre serait caché) ou s'il touche aussi un évènement étranger à la plage
            for bl in sorted(evb, key=lambda x: x[0]):
                if id(bl) in parent:
                    continue
                touches = [o for o in evb if o is not bl and o[0] < bl[1] and o[1] > bl[0]]
                for o in sorted(touches, key=lambda x: -x[0]):
                    if o[0] + 60 <= bl[0] and all(
                            t is o or parent.get(id(t)) is o or (t[0] >= bl[0] and t[1] <= bl[1])
                            for t in touches):
                        parent[id(bl)] = o
                        break
            dedans = [bl for bl in blocs if id(bl) in parent]
            les_repos = [bl for bl in blocs if bl[2] is None]
            blocs = [bl for bl in blocs if bl[2] is not None and id(bl) not in parent]
            fins = []
            for bl in blocs:
                k = next((j for j, f in enumerate(fins) if f <= bl[0]), None)
                if k is None:
                    k = len(fins)
                    fins.append(0)
                fins[k] = bl[1]
                bl[4] = k
            # [AGENDA-RDV-DEBORDE] largeur partagée seulement entre les rendez-vous qui se
            # chevauchent (avant : un seul chevauchement rétrécissait toute la journée)
            nb_col, groupe, fin_g = {}, [], None
            for bl in blocs + [None]:
                if groupe and (bl is None or bl[0] >= fin_g):
                    for o in groupe:
                        nb_col[id(o)] = max(x[4] for x in groupe) + 1
                    groupe = []
                if bl is not None:
                    fin_g = max(fin_g, bl[1]) if groupe else bl[1]
                    groupe.append(bl)
            mg = marges[d]             # [AGENDA-JOUR-ACTUEL]
            rects = {}                 # id(bloc) → rectangle de la puce

            def haut_bas(a, b):        # haut et hauteur d'un rendez-vous, en pixels
                t = y0 + (max(a, self.H0 * 60) - self.H0 * 60) / 60 * px
                return t, max(18, (min(b, self.H1 * 60) - max(a, self.H0 * 60)) / 60 * px - 2)

            def place_titre(bl, r):    # [AGENDA-TITRE-DESSOUS]
                caches = [haut_bas(o[0], o[1]) for o in dedans
                          if parent[id(o)] is bl and o[1] > v0 and o[0] < v1]
                return self._place_titre(r, bl[2], [(t, t + h + 2) for t, h in caches]) if caches else None
            for a, b, _ev, _est, dr in les_repos:      # demi-journées de repos (dr = "M", "A" ou 0)
                a, b = max(a, v0), min(b, v1)
                if a >= b:
                    continue
                yr0 = y0 + (a - self.H0 * 60) / 60 * px
                yr1 = y0 + (b - self.H0 * 60) / 60 * px
                # [AGENDA-JOURNEE-SANS-REPOS] sous le trait gris, sans le couvrir
                yr0 = max(yr0, y0 + 1)
                rr = QRectF(gx + i * cw + 1, yr0, cw - 1, yr1 - yr0)
                p.fillRect(rr, repos)
                # [AGENDA-RDV-SUR-REPOS] le libellé va dans la plus grande place
                # laissée libre par les rendez-vous ; pas écrit s'il n'y en a pas
                libre, bas = (yr0, yr0), yr0
                for t, h in sorted(haut_bas(o[0], o[1]) for o in blocs + dedans if o[1] > v0 and o[0] < v1) + [(yr1, 0)]:
                    if min(t, yr1) - bas > libre[1] - libre[0]:
                        libre = (bas, min(t, yr1))
                    bas = max(bas, t + h + 2)
                place = None
                if libre[1] - libre[0] >= 14:
                    place = _ecrire_libelle_repos(
                        p, self.base, QRectF(rr.left(), libre[0], rr.width(), libre[1] - libre[0]), TAILLE_REPOS,
                        heure=self.base.heures_repos(d, dr) if dr else "")
                self._noter_textes(rr, [place] if place is not None else [])
                # [AGENDA-REPOS-COMME-EVENEMENT] cliquable : clic droit, double-clic, Suppr
                demi_r = dr or "J"
                ev_r = next((e for e in evenements_repos(self.base, d) if e["demi"] == demi_r), None)
                if ev_r is not None:
                    self._puces.append((rr, None, ev_r))
                    self._zones.append((rr, d, None, _TF('{0}\n(double-clic : modifier)', (ev_r['titre']))))
            for bl_ in blocs:
                a, b, ev, estompe, k = bl_
                n = nb_col[id(bl_)]
                top, haut = haut_bas(a, b)
                x = gx + i * cw + mg + k * (cw - 2 * mg) / n
                r = QRectF(x, top + 1, (cw - 2 * mg) / n - 2, haut)
                # retenu même hors des heures visibles : un rendez-vous qui déborde s'y accroche
                rects[id(bl_)] = r
                if b <= v0 or a >= v1:
                    continue
                if any(a < o[1] and b > o[0] for o in les_repos):
                    # liseré sombre : le rendez-vous se détache du repos
                    p.fillRect(r.adjusted(-1, -1, 1, 1), QColor(fond_v))
                self._puce(p, r, ev, d, estompe, place=place_titre(bl_, r))
            # [AGENDA-RDV-DANS-PLAGE] dans l'ordre des débuts, le plus long d'abord : une plage
            # est toujours placée avant les rendez-vous qu'elle contient ou qui en débordent
            dedans.sort(key=lambda bl: (bl[0], -(bl[1] - bl[0])))
            for bl in dedans:
                pr = rects.get(id(parent[id(bl)]))
                if pr is None:
                    continue
                freres = [o for o in dedans if parent[id(o)] is parent[id(bl)]]
                fins = []
                for o in sorted(freres, key=lambda x: x[0]):
                    k = next((j for j, f in enumerate(fins) if f <= o[0]), None)
                    if k is None:
                        k = len(fins)
                        fins.append(0)
                    fins[k] = o[1]
                    o[4] = k
                nf = max(1, len(fins))
                # 13/12 (demandé) : plus de retrait, le rendez-vous prend toute la
                # largeur de la plage (le liseré sombre l'en détache)
                xi, li = pr.left() + 1, pr.width() - 2
                for o in freres:
                    if id(o) in rects:
                        continue
                    a, b, ev, estompe, k = o
                    top = y0 + (max(a, self.H0 * 60) - self.H0 * 60) / 60 * px
                    haut = max(18, (min(b, self.H1 * 60) - max(a, self.H0 * 60)) / 60 * px - 2)
                    r = QRectF(xi + k * li / nf, top + 1, li / nf - (2 if nf > 1 else 0), haut)
                    rects[id(o)] = r
                    if b <= v0 or a >= v1:
                        continue
                    # liseré sombre : le rendez-vous se détache de la plage, même couleur ou pas
                    p.fillRect(r.adjusted(-1, -1, 1, 1), QColor(fond_v))
                    self._puce(p, r, ev, d, estompe, place=place_titre(o, r))
            self._repere(p, gx + i * cw, cw, y0, y_bas, [e for e in self.evs[d] if e not in self.tj[d]])
        p.restore()
        if ia is not None:                        # [AGENDA-JOUR-ACTUEL] toute la colonne
            self._cadre_auj(p, QRectF(gx + ia * cw, 0, cw, self.height()), ep, coul_auj)
        if repere_maintenant:
            from PySide6.QtGui import QPolygonF
            xr, yr = repere_maintenant
            # trait fin sur toute la largeur (SEMAINE : les sept jours, demandé le 19/12) :
            # 1 px doré + 1 px sombre dessous, visible sur le fond noir comme sur un bloc clair
            yt = int(yr)
            bande = QRectF(gx, yt, w - gx, 2)
            x_t, morceaux = bande.left(), []
            for t in sorted((t for t in self._textes if t.intersects(bande)), key=lambda t: t.left()):
                morceaux.append((x_t, t.left() - 3))
                x_t = max(x_t, t.right() + 3)
            morceaux.append((x_t, bande.right()))
            for a, b in morceaux:
                if b - a >= 16:         # pas de bout de tiret entre un titre et sa croix
                    p.fillRect(QRectF(a, yt, b - a, 1), QColor(OR))
                    p.fillRect(QRectF(a, yt + 1, b - a, 1), QColor("#1e1e1e"))
            xr += ep
            p.save()
            p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QColor(OR))
            p.drawPolygon(QPolygonF([QPointF(xr, yr - 5), QPointF(xr + 5, yr), QPointF(xr, yr + 5)]))
            # [AGENDA-HEURE-PASTILLE] 11/12 (demandé) : l'heure actuelle écrite dans
            # une pastille dorée, au bout DROIT du trait (à gauche, elle cachait les heures)
            n_ = datetime.now()
            pastille = QRectF(xr + cw - 2 * ep - 62, yr - 9, 58, 18)
            p.drawRoundedRect(pastille, 4, 4)
            p.setPen(QColor("#000000"))
            p.setFont(_police(11, True))
            p.drawText(pastille, _flag(Qt.AlignmentFlag.AlignCenter), f"{n_.hour} h {n_.minute:02d}")
            p.restore()
        # compteurs du jour
        yc = y0 + (self.H1 - self.H0) * px + 4
        p.setPen(QColor("#888"))
        # [AGENDA-LIBELLE-COMPTEURS] 11/12 (demandé) : « COMPTEURS » en majuscules,
        # blanc, gras 12 ; plus large que la colonne des heures, il déborde un peu
        # à droite et le texte du premier jour se décale d'autant
        p.setPen(QColor(texte_v))
        p.setFont(_police(12, True))
        larg = p.fontMetrics().horizontalAdvance(_T('COMPTEURS'))
        p.drawText(QRectF(4, yc, larg + 2, 30), _flag(Qt.AlignmentFlag.AlignLeft), _T('COMPTEURS'))
        reglages = {e["col"]: e for e in compteurs_de(self.base.donnees)}     # [AGENDA-KM-SANS-VIRGULE]
        for i, d in enumerate(self.jours):
            s = self.base.sommes(d)
            t = " · ".join(f"{titre_compteur(self.base.donnees, c)} {avec_euro(fmt_compteur(s[c], reglages.get(c, {})), reglages.get(c, {}))}"
                           for c, n in COMPTEURS if s[c])
            # 11/12 (demandé) : les comptes en blanc gras ; « — » reste discret
            p.setPen(QColor(texte_v if t else "#555555"))
            if fond and i == ia:                  # [AGENDA-JOUR-ACTUEL]
                p.setPen(QColor(couleur_texte_auto(fond)))
            p.setFont(_police(11, bool(t)))
            x_txt = max(gx + i * cw + marges[d] + 2, 4 + larg + 10)
            p.drawText(QRectF(x_txt, yc, gx + (i + 1) * cw - marges[d] - 2 - x_txt, 30), _flag(Qt.AlignmentFlag.AlignLeft)
                       | _flag(Qt.TextFlag.TextWordWrap), t or "—")
        p.end()


class _ZoneHeures(QWidget):
    """[AGENDA-HEURES-DEFILANTES] vue JOUR ou SEMAINE et son ascenseur : la vue défile elle-même,
    pour que les jours, la ligne JOURNÉE et les compteurs restent toujours visibles."""

    def __init__(self, vue):
        super().__init__()
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        lay.addWidget(vue, 1)
        vue.barre = QScrollBar(Qt.Orientation.Vertical)
        vue.barre.valueChanged.connect(lambda v: vue._caler(v / 60))
        lay.addWidget(vue.barre)


class VueJour(VueSemaine):
    """[AGENDA-JOUR] 09/12 (demandé) : un seul jour, de 0 h à 24 h. Les heures
    s'étirent pour remplir la hauteur (20 px au moins, sinon ascenseur) ;
    ◀ ▶ et roulette = jour d'avant / d'après, comme les autres vues."""
    NB = 1        # H0, H1, PX et _px : ceux de VueSemaine (0 h à 24 h, étirées)
    CLE = "jour"
    TETE = 0      # 09/12 (demandé) : pas de « mercredi 9 », déjà dans le titre


class VueMois(_VueDessinee):
    def afficher(self, an, mois):
        self.an, self.mois = an, mois
        premier = date(an, mois, 1)
        self.debut = premier - timedelta(days=premier.weekday())
        # [AGENDA-MOIS-STRICT] 17/12 (demandé) : seulement les semaines du mois
        # (4 à 6 lignes, plus hautes) ; les cases d'avant le 1er et d'après le
        # dernier jour restent vides, sans numéro, sans événement, sans clic
        nb_jours = calendar.monthrange(an, mois)[1]
        self.nb_lignes = (premier.weekday() + nb_jours + 6) // 7
        self.update()

    def paintEvent(self, _e):
        if not hasattr(self, "an"):
            return
        self._zones = []
        self._puces = []
        p = QPainter(self)
        w, h = self.width(), self.height()
        fond_v, texte_v = self.base.couleurs_vue("mois")        # [AGENDA-COULEURS-VUES]
        entete, trait = nuances_vue(fond_v)
        p.fillRect(self.rect(), QColor(fond_v))
        tete = 26
        cw, ch = w / 7, (h - tete) / self.nb_lignes
        p.fillRect(QRectF(0, 0, w, tete), QColor(entete))
        p.setFont(_police(12, True))
        p.setPen(QColor(texte_v))
        for i in range(7):
            p.drawText(QRectF(i * cw, 0, cw, tete), _flag(Qt.AlignmentFlag.AlignCenter), JOURS[i])
        auj = date.today().isoformat()
        hl = 19
        t_repos = _taille_libelle_repos(self.base, cw, ch / 2 - NUMERO_JOUR_H, TAILLE_REPOS)   # [AGENDA-REPOS-HARMONISE]
        for k in range(7 * self.nb_lignes):
            d = self.debut + timedelta(k)
            di = d.isoformat()
            x, y = (k % 7) * cw, tete + (k // 7) * ch
            r = QRectF(x, y, cw, ch)
            hors = d.month != self.mois
            p.fillRect(r, QColor("#191919" if hors and fond_v == "#1e1e1e" else fond_v))
            if hors:                                     # [AGENDA-MOIS-STRICT] case vide
                p.setPen(QColor(trait))
                p.drawRect(r)
                continue
            # [AGENDA-JOUR-ACTUEL] fond et cadre ; e = marge, le contenu reste dans le cadre
            ep, fond = 0, None
            if di == auj:
                ep, coul_auj, fond = self.base.jour_actuel()
                if fond:
                    p.fillRect(r, QColor(fond))
            e = max(3, ep + 1) if ep else 3
            # [AGENDA-REPOS-COMME-EVENEMENT] 17/12 : le repos est une barre parmi les
            # évènements (avant : fond jaune de la case, impossible à cliquer)
            # [AGENDA-REPOS-CASE-ENTIERE] 17/12 : ou la case remplie, si coché dans RÉGLAGES
            plein = self.base.repos_case_entiere()
            if plein:
                rm, ra = self.base.repos_du_jour(d)
                evs = evenements_jour(self.base, di)
                y_puces, zt = self._repos_avant(p, x, y, cw, ch, rm, ra, evs, t_repos)
            else:
                rm = False
                evs = self._evs_case(di)
                y_puces = y + 23
            self._zones.append((r, di, None, _bulle_jour()))
            p.setFont(_police(12, True))
            if di == auj:
                if coul_auj:                     # [SANS-COULEUR]
                    p.fillRect(QRectF(x + e, y + e, 26, 17), QColor(coul_auj))
                p.setPen(QColor(couleur_texte_auto(coul_auj or fond or fond_v)))
            elif rm:
                p.setPen(QColor(couleur_texte_auto(self.base.couleur_repos())))
            else:
                p.setPen(QColor("#555555" if hors else texte_v))
            p.drawText(QRectF(x + e, y + e, 26, 17), _flag(Qt.AlignmentFlag.AlignCenter), str(d.day))
            y_puces += e - 3
            bas = self._placer_puces(p, x + e, y_puces, cw - 2 * e, y + ch - 1 - ep - y_puces,
                                     evs, di, hl,   # [AGENDA-PUCE-A-LA-LIGNE]
                                     couleur_texte_auto(fond) if fond
                                     else "#AAAAAA" if fond_v == "#1e1e1e" else texte_v)
            if plein:
                self._repos_apres(p, x, y, cw, ch, rm, ra, evs, bas, t_repos, zt)
            p.setPen(QColor(trait))
            p.drawRect(r)
            if di == auj:
                self._cadre_auj(p, r, ep, coul_auj)
            if di == self.sel_date and self.sel_id is None:
                p.setPen(QPen(QColor(BLE), 2))
                p.drawRect(r.adjusted(1 + ep, 1 + ep, -1 - ep, -1 - ep))
        p.end()


class _ZonePlanning(QScrollArea):
    """[AGENDA-PLANNING] zone de défilement : la flèche des compteurs suit la largeur."""
    def resizeEvent(self, e):
        super().resizeEvent(e)
        if isinstance(self.widget(), VuePlanning):
            self.widget().placer_fleche()


class VuePlanning(_VueDessinee):
    """[AGENDA-PLANNING] 22/12/2026 (demandé) : l'agenda en lignes, une par jour, avec la
    mise en page du TABLEUR (heure, matin, lieu, heure, après-midi, lieu, compteurs) mais
    sans tableur. Tout vient de l'agenda ; rien ne se tape dans les cases (double-clic =
    fenêtre de l'évènement ou valeur du compteur). Les évènements d'une journée (ou à
    cheval sur midi) couvrent les deux moitiés.
    22/12 (demandé) : tous les mois à la suite, la roulette défile sans s'arrêter ; seules
    les lignes visibles sont dessinées. L'en-tête et le total du mois restent affichés.
    22/12 (demandé) : colonnes à largeur fixe et ascenseur horizontal, comme le TABLEUR ; la
    colonne des jours reste à gauche. Fenêtre plus large que le planning : titres et lieux
    s'élargissent."""
    TAILLE_PUCE = 12
    TETE, PIED, HL, H_MOIS = 34, 26, 21, 54
    H_TITRES, H_VALEURS = 26, 26        # [AGENDA-PLANNING-BANDEAUX] début de mois : titres, puis reste ; fin : consommé
    SEP_JOUR, SEP_SEMAINE = 2, 26
    LARG_MOIS, LARG_JOUR = 36, 138      # LARG_JOUR comprend la colonne des mois
    LARG_FLECHE = 34                    # flèche des compteurs, au bout de l'en-tête LIEU (22/12, demandé : plus de colonne à elle)
    MOIS_COURTS = (_T('Janv', 'Jan'), _T('Févr', 'Feb'), _T('Mars', 'Mar'), _T('Avr', 'Apr'), _T('Mai', 'May'), _T('Juin', 'Jun'), _T('Juil', 'Jul'), _T('Août', 'Aug'), _T('Sept', 'Sep'), _T('Oct', 'Oct'), _T('Nov', 'Nov'), _T('Déc', 'Dec'))
    compteur = Signal(str, str)   # date ISO, colonne : changer la valeur
    mois_visible = Signal(int, int)
    barre = barre_h = None
    compteurs_montres = True      # flèche ▶ / ◀ à gauche des compteurs
    fleche = None
    _chargement = _en_mesure = False

    # ── contenu ──
    def afficher(self, an, mois):
        """Tous les mois de l'agenda, du premier au dernier jour écrit, et le mois demandé."""
        self.an, self.mois = an, mois
        dates = [d for d in self.base.par_date if self.base.par_date[d]]
        bornes = [(an, mois)] + [(int(d[:4]), int(d[5:7])) for d in ((min(dates), max(dates)) if dates else ())]
        (a, m), fin = min(bornes), max(bornes)
        self._cpts = [] if COMPTEURS_MASQUES or not self.compteurs_montres else [e for e in compteurs_de(self.base.donnees) if e.get("carte", True)]
        self.lignes, self.totaux, self._heures = [], {}, set()
        while (a, m) <= fin:
            tot = self.totaux[(a, m)] = {e["col"]: 0.0 for e in self._cpts}
            self.lignes.append({"mois": (a, m), "iso": None})
            for j in range(1, calendar.monthrange(a, m)[1] + 1):
                self.lignes.append(self._jour(date(a, m, j), tot))
            if self._cpts and self.base.bandeaux_planning()[1]:
                self.lignes.append({"mois": (a, m), "iso": None, "fin": True})
            a, m = (a + 1, 1) if m == 12 else (a, m + 1)
        self._par_iso = {l["iso"]: l for l in self.lignes if l["iso"]}
        self._mesurer()
        self.update()

    def _jour(self, d, tot):
        di = d.isoformat()
        hauts, matin, aprem = [], [], []
        for ev in self._evs_case(di):
            a_cheval = (ev["demi"] == "M" and ev["deb"] is not None and ev["fin"] is not None
                        and ev["fin"] > DEBUT_APRES_MIDI + 60)
            (hauts if ev.get("evenement") or ev["demi"] == "J" or a_cheval
             else matin if ev["demi"] == "M" else aprem).append(ev)
            if ev["heure"] and ev["deb"] is not None:
                self._heures.add(ev["heure"])
        # chaque nombre va en face de son évènement (22/12, demandé). Une ligne peut en porter
        # deux (matin et après-midi) : celui de la couleur du compteur ; sans évènement : en haut
        vals = {}
        for e in self._cpts:
            for l in self.base.lignes_jour(di):
                v = Rangement.nombre(l, e["col"])
                if not v:
                    continue
                tot[e["col"]] += v
                evs = [ev for ev in hauts + matin + aprem if ev["ligne"] == l["id"]]
                ev = next((x for x in evs if str(x["bg"]).upper() == str(e["bg"]).upper()), evs[0] if evs else None)
                vals.setdefault(e["col"], []).append((v, ev))
        return {"d": d, "iso": di, "hauts": hauts, "matin": matin, "aprem": aprem, "vals": vals}

    def _reste_debut(self, e, an, mois):
        """[AGENDA-PLANNING-BANDEAUX] 22/12 (demandé) : ce que le début du mois rappelle pour un compteur, sur
        SA période (RÉGLAGES COMPTEURS), comme les cartes : avec un plafond ce qui reste, sinon le consommé.
        Une période plus courte que le mois (jour, semaine) n'a pas de reste « du mois » : consommé du mois.
        Rend (valeur, vrai si c'est un reste, période)."""
        per, col = e.get("periode") or "an", e["col"]
        du_mois = self.totaux[(an, mois)][col]
        if per in ("jour", "semaine"):
            return du_mois, False, "mois"
        if per == "mois":
            somme = du_mois
        elif lire_periode(per):
            d0, d1 = bornes_periode(per, date(an, mois, 1))
            somme = sommes_entre(self.base, d0.isoformat(), d1.isoformat())[col]
        else:
            somme = sum(t[col] for (a, _m), t in self.totaux.items() if a == an)
        plafond = e.get("total")
        return (somme, False, per) if plafond is None else (plafond - somme, True, per)

    # ── mesures ──
    def _colonnes(self):
        """Largeurs d'après le contenu : heures (la plus longue), titres, lieux, compteurs."""
        fm = QFontMetrics(_police(10, True))
        self.cols = [(e, min(96, max(48, fm.horizontalAdvance(e["nom"]) + 10))) for e in self._cpts]
        fm = QFontMetrics(_police(self.TAILLE_PUCE, True))
        self.l_heure = min(112, max([64] + [fm.horizontalAdvance(h) + 12 for h in self._heures]))
        evs = {(ev["titre"], ev["lieu"]) for l in self.lignes if l["iso"] for ev in l["matin"] + l["aprem"] if ev["lieu"]}
        titre = min(224, max([130] + [fm.horizontalAdvance(t) + 14 for t, _l in evs]))
        lieu = min(214, max([120] + [fm.horizontalAdvance(x) + 32 for _t, x in evs]))      # 32 = marges et croix
        cpts = sum(l for _e, l in self.cols)
        besoin = self.LARG_JOUR + 2 * (self.l_heure + titre + lieu) + cpts
        large = max(besoin, self.parentWidget().width() if self.parentWidget() is not None else self.width())
        self._besoin = int(besoin)
        plus = (large - besoin) / 2
        self.l_titre = int(titre + plus * 0.55)
        self.x_fin = self.x_cpt = large - cpts          # fin des évènements, début des compteurs
        self.x_midi = int((self.LARG_JOUR + self.x_fin) / 2)

    def _police_ev(self, ev):
        t = ev.get("taille")
        t = t if isinstance(t, (int, float)) and not isinstance(t, bool) else self.TAILLE_PUCE
        return _police(int(max(8, min(t, self.HL - 6))), ev.get("gras", True))

    def _morceaux(self, ev, droite, gauche):
        """[(texte, x, largeur)] : le titre et le lieu d'un évènement dessiné de gauche à droite."""
        x0 = gauche + self.l_heure
        fin = droite - 22                           # 22 = la croix
        titre = (ev.get("cloche") or "") + ev["titre"]
        suite = ev.get("desc") if ev.get("desc_plage") else ""
        lieu = ev["lieu"]
        if suite:
            lieu = f"{lieu} · {suite}" if lieu else suite
        lieu = re.sub(r"\s*\n+\s*", " · ", lieu or "")
        if lieu:
            x1 = x0 + self.l_titre
            return [(titre, x0 + 4, x1 - x0 - 8), (lieu, x1 + 4, fin - x1 - 4)]
        return [(titre, x0 + 4, fin - x0 - 4)]

    def _haut_ev(self, ev, droite, gauche):
        f, h = self._police_ev(ev), self.HL
        fm = QFontMetrics(f)
        for t, _x, larg in self._morceaux(ev, droite, gauche):
            if fm.horizontalAdvance(t) > larg:
                bas = fm.boundingRect(QRect(0, 0, int(max(20, larg)), 10000), self._A_LA_LIGNE(), t).height()
                h = max(h, min(bas, 4 * fm.height()) + 4)
        return h

    @staticmethod
    def _A_LA_LIGNE():
        return _flag(Qt.TextFlag.TextWordWrap) | _flag(Qt.AlignmentFlag.AlignVCenter)

    def _mesurer(self):
        if not hasattr(self, "lignes"):
            return
        self._colonnes()
        x0, xm, xf = self.LARG_JOUR, self.x_midi, self.x_fin
        auj, ep = date.today(), 2 * self.base.jour_actuel()[0]
        y = self.TETE
        self._ys = []
        for l in self.lignes:
            l["y"] = y
            self._ys.append(y)
            if l["iso"] is None:
                debut = self.base.bandeaux_planning()[0]
                l["h"] = (self.H_VALEURS if l.get("fin") else self.H_MOIS + (
                    self.H_TITRES + (self.H_VALEURS if self._cpts else 0) if debut else 0))
                l["rappels"] = ([(e, *self._reste_debut(e, *l["mois"])) for e in self._cpts]
                                if debut and not l.get("fin") else [])
            else:
                # bande « SEMAINE n » entre dimanche et lundi, et sous le titre de chaque mois
                l["sep"] = self.SEP_SEMAINE if l["d"].weekday() == 0 or l["d"].day == 1 else self.SEP_JOUR
                l["hh"] = [self._haut_ev(ev, xf, x0) for ev in l["hauts"]]
                l["hm"] = [self._haut_ev(ev, xm, x0) for ev in l["matin"]]
                l["ha"] = [self._haut_ev(ev, xf, xm) for ev in l["aprem"]]
                corps = sum(l["hh"]) + len(l["hh"]) + max(sum(l["hm"]) + len(l["hm"]), sum(l["ha"]) + len(l["ha"]))
                l["h"] = l["sep"] + max(self.HL + 1, corps) + 5 + (ep if l["d"] == auj else 0)
            y += l["h"]
        # en dernier : le changement de taille arrive aussitôt (resizeEvent), déjà mesuré
        self._en_mesure = True
        self.setMinimumSize(self._besoin, int(y) + self.PIED)
        self._en_mesure = False
        self.placer_fleche()

    def placer_fleche(self):
        """La flèche des compteurs : dans l'en-tête, au bout de LIEU ; si l'ascenseur la
        cache, au bord droit de la partie visible."""
        b, zone = self.fleche, self.parentWidget()
        if b is None or zone is None or not hasattr(self, "x_fin"):
            return
        b.setVisible(not COMPTEURS_MASQUES and bool(COMPTEURS))
        b.setText("▶" if self.compteurs_montres else "◀")
        b.setToolTip(_T('Replier les colonnes des compteurs') if self.compteurs_montres
                     else _T('Déplier les colonnes des compteurs'))
        b.setGeometry(int(max(self.LARG_JOUR, min(self.x_fin - self.barre_h.value(), zone.width()) - self.LARG_FLECHE)) + 3, 3,
                      self.LARG_FLECHE - 6, self.TETE - 8)
        b.raise_()

    def resizeEvent(self, e):
        super().resizeEvent(e)
        if self._en_mesure or e.size().width() == e.oldSize().width() or not hasattr(self, "lignes"):
            return
        repere = self._ligne_a(self.barre.value() + self.TETE) if self.barre is not None else None
        ecart = self.barre.value() + self.TETE - repere["y"] if repere is not None else 0
        self._mesurer()
        if repere is not None and not self._chargement:
            QTimer.singleShot(0, lambda: self.barre.setValue(int(repere["y"] + ecart - self.TETE)))

    # ── défilement ──
    def _ligne_a(self, y):
        if not getattr(self, "_ys", None):
            return None
        return self.lignes[max(0, bisect.bisect_right(self._ys, y) - 1)]

    def _bandes(self):
        """(bas de l'en-tête, haut du total), qui suivent le défilement."""
        if self.barre is None or self.barre.maximum() <= 0:
            return self.TETE, self.height() - self.PIED
        return self.barre.value() + self.TETE, self.barre.value() + self.barre.pageStep() - self.PIED

    def _vue_h(self):
        """(bord gauche, largeur) de la partie visible : ascenseur horizontal."""
        if self.barre_h is None or self.barre_h.maximum() <= 0:
            return 0, self.width()
        return self.barre_h.value(), self.barre_h.pageStep()

    def _sur_jour(self, p):
        """Sur la colonne des jours, qui reste à gauche quand on défile de côté ?"""
        return p.x() < self._vue_h()[0] + self.LARG_JOUR

    def jour_visible(self, d_iso):
        l = getattr(self, "_par_iso", {}).get(d_iso)
        haut, bas = self._bandes()
        return l is not None and l["y"] >= haut - 1 and l["y"] + l["h"] <= bas + 1

    def montrer_mois(self, an, mois):
        l = next((x for x in self.lignes if x.get("mois") == (an, mois)), None)
        if l is not None:
            self.barre.setValue(int(l["y"] - self.TETE))

    def montrer_jour(self, d_iso):
        """Défile juste assez pour voir la ligne du jour entre l'en-tête et le total."""
        l = getattr(self, "_par_iso", {}).get(d_iso)
        if l is None or self.jour_visible(d_iso):
            return
        if l["y"] < self._bandes()[0]:
            self.barre.setValue(int(l["y"] - self.TETE))
        else:
            self.barre.setValue(int(l["y"] + l["h"] + self.PIED - self.barre.pageStep()) + 1)

    def defile(self, *_):
        """Le titre, les compteurs et le mini-calendrier suivent le mois au milieu de l'écran."""
        self.update()
        if self._chargement or not hasattr(self, "lignes"):
            return
        haut, bas = self._bandes()
        l = self._ligne_a((haut + bas) / 2)
        if l is None:
            return
        am = l["mois"] if l["iso"] is None else (l["d"].year, l["d"].month)
        if am != (self.an, self.mois):
            self.an, self.mois = am
            self.mois_visible.emit(*am)

    def defile_cote(self, *_):
        self.placer_fleche()
        self.update()

    def wheelEvent(self, e):
        e.ignore()                # la zone de défilement s'en charge : tous les mois sont à la suite

    # ── souris ──
    def _dans_bandes(self, p):
        haut, bas = self._bandes()
        return p.y() < haut or p.y() >= bas

    def _zone(self, p):
        return (None, None) if self._dans_bandes(p) else super()._zone(p)

    def _puce_sous(self, p):
        return (None, False) if self._dans_bandes(p) or self._sur_jour(p) else super()._puce_sous(p)

    def _creneau(self, p):
        d_iso, _ = self._zone(p)
        # case vide de l'après-midi : 14 h proposé, sinon l'évènement irait le matin
        if d_iso and self.x_midi <= p.x() < self.x_fin and not self._sur_jour(p) and self._puce_sous(p)[0] is None:
            return d_iso, 14 * 60
        return d_iso, None

    def _compteur_sous(self, x):
        g = self.x_cpt
        for e, larg in self.cols:
            if g <= x < g + larg:
                return e
            g += larg
        return None

    def mouseDoubleClickEvent(self, e):
        if e.button() != Qt.MouseButton.LeftButton:
            return
        p = e.position()
        ev, sur_croix = self._puce_sous(p)
        if ev is not None:
            if not sur_croix:
                self.modifier.emit(ev)
            return
        d_iso, mn = self._creneau(p)
        if not d_iso:
            return
        cpt = None if self._sur_jour(p) else self._compteur_sous(p.x())
        if cpt is not None:
            self.compteur.emit(d_iso, cpt["col"])
        else:
            self.nouveau.emit(d_iso, "J" if self._sur_jour(p) else mn)

    # ── dessin ──
    def _couleurs(self):
        """[AGENDA-REGLAGES-PLANNING] couleurs choisies ; traits et samedi-dimanche s'en déduisent."""
        c = self.base.couleurs_planning()
        a, b = QColor(c["fond"]), QColor(c["texte"])

        def entre(t):
            return QColor(*(round(x + (y - x) * t) for x, y in zip(a.getRgb()[:3], b.getRgb()[:3]))).name()
        sombre = couleur_texte_auto(c["fond"]).upper() == "#FFFFFF"
        c.update(weekend=entre(0.06), trait=entre(0.27), trait_fort=entre(0.5),
                 or_=OR if sombre else c["texte"], choisi=BLE if sombre else "#A52A2A")
        self.coul = c
        self.passes = self.base.jours_passes()

    def paintEvent(self, _e):
        if not hasattr(self, "lignes"):
            return
        self._couleurs()
        self._zones, self._puces = [], []
        p = QPainter(self)
        w = self.width()
        haut, bas = self._bandes()
        p.fillRect(QRectF(0, haut - self.TETE, w, bas - haut + self.TETE + self.PIED), QColor(self.coul["fond"]))
        auj = date.today().isoformat()
        for l in self.lignes[max(0, bisect.bisect_right(self._ys, haut) - 1):]:
            if l["y"] >= bas:
                break
            if l.get("fin"):
                self._fin_mois(p, l, w)
            elif l["iso"] is None:
                self._titre_mois(p, l, w)
            else:
                self._ligne(p, l, w, l["iso"] == auj)
        self._entete(p, haut - self.TETE, w)
        self._pied(p, bas, w)
        p.end()

    def _titre_mois(self, p, l, w):
        an, mois = l["mois"]
        p.fillRect(QRectF(0, l["y"], w, l["h"]), QColor(self.coul["mois_fond"]))
        f = _police(30, True)
        f.setLetterSpacing(QFont.SpacingType.AbsoluteSpacing, 3)
        p.setFont(f)
        p.setPen(QColor(self.coul["mois_texte"]))
        gx, gl = self._vue_h()
        p.drawText(QRectF(gx, l["y"], gl, self.H_MOIS), _flag(Qt.AlignmentFlag.AlignCenter), f"{MOIS[mois - 1]} {an}")
        if l["h"] > self.H_MOIS:
            self._bandeau_debut(p, l, w)

    # ── [AGENDA-PLANNING-BANDEAUX] 22/12/2026 (demandé), comme le tableur d'origine : sous le nom du mois, les
    # titres des colonnes et le reste à consommer ; sous le dernier jour, le consommé du mois. Couleurs : celles
    # de la séparation des mois. Chacun s'affiche ou non (RÉGLAGES AGENDA, PLANNING).
    def _bandeau_debut(self, p, l, w):
        y, h = l["y"] + self.H_MOIS, self.H_TITRES
        p.fillRect(QRectF(0, y, w, 1), QColor(self.coul["mois_texte"]))
        centre = _flag(Qt.AlignmentFlag.AlignCenter)
        p.setPen(QColor(self.coul["mois_texte"]))
        p.setFont(_police(12, True))
        for g, dr, nom in ((self.LARG_JOUR, self.x_midi, _T('MATIN')), (self.x_midi, self.x_fin, _T('APRÈS-MIDI'))):
            x1 = g + self.l_heure
            x2 = x1 + self.l_titre
            for a, b, t in ((g, x1, _T('HEURE', 'TIME')), (x1, x2, nom), (x2, dr, _T('LIEU', 'PLACE'))):
                p.drawText(QRectF(a, y, b - a, h), centre, t)
        p.setFont(_police(10, True))
        x = self.x_cpt
        for e, larg in self.cols:
            p.drawText(QRectF(x + 2, y, larg - 3, h), centre, QFontMetrics(p.font()).elidedText(
                e["nom"], Qt.TextElideMode.ElideRight, int(larg - 5)))
            x += larg
        if l["rappels"]:
            texte = (_T('RESTE À CONSOMMER') if all(reste for _e, _v, reste, _p in l["rappels"])
                     else _T('RESTE À CONSOMMER (sans plafond : consommé)'))
            self._bande_valeurs(p, y + h, w, l, texte, [(e, v) for e, v, _r, _p in l["rappels"]])
        else:
            self._nom_a_gauche(p, y, h, l)

    def _fin_mois(self, p, l, w):
        an, mois = l["mois"]
        p.fillRect(QRectF(0, l["y"], w, l["h"]), QColor(self.coul["mois_fond"]))
        p.fillRect(QRectF(0, l["y"], w, 2), QColor(self.coul["trait_fort"]))
        self._bande_valeurs(p, l["y"], w, l, _TF('CONSOMMÉ EN {0} {1}', (MOIS[mois - 1]), (an)),
                            [(e, self.totaux[(an, mois)][e["col"]]) for e, _l in self.cols])

    def _bande_valeurs(self, p, y, w, l, texte, valeurs):
        h = self.H_VALEURS
        p.setFont(_police(12, True))
        p.setPen(QColor(self.coul["mois_texte"]))
        p.drawText(QRectF(self.LARG_JOUR, y, self.x_cpt - self.LARG_JOUR - 10, h),
                   _flag(Qt.AlignmentFlag.AlignRight) | _flag(Qt.AlignmentFlag.AlignVCenter), texte)
        x = self.x_cpt
        for (e, v), (_e, larg) in zip(valeurs, self.cols):
            self._nombre(p, QRectF(x + 2, y + 3, larg - 3, h - 5), fmt_compteur(v, e) or "0", e)
            x += larg
        self._nom_a_gauche(p, y, h, l)

    def _nom_a_gauche(self, p, y, h, l):
        """Nom du mois sur la colonne des jours, qui reste à gauche quand on défile de côté."""
        gx, _gl = self._vue_h()
        p.fillRect(QRectF(gx, y + 2, self.LARG_JOUR, h - 2), QColor(self.coul["mois_fond"]))
        p.setPen(QColor(self.coul["mois_texte"]))
        p.setFont(_police(12, True))
        p.drawText(QRectF(gx + 6, y, self.LARG_JOUR - 8, h),
                   _flag(Qt.AlignmentFlag.AlignLeft) | _flag(Qt.AlignmentFlag.AlignVCenter), MOIS[l["mois"][1] - 1])

    def _ligne(self, p, l, w, est_auj):
        d, sep = l["d"], l["sep"]
        # séparations : trait clair entre les jours, bande « SEMAINE n » entre les semaines
        # (22/12, demandé : même style que la bande du mois, en plus petit)
        p.fillRect(QRectF(0, l["y"], w, sep), QColor(self.coul["trait_fort"]))
        if sep == self.SEP_SEMAINE:
            p.fillRect(QRectF(0, l["y"] + 2, w, sep - 4), QColor(self.coul["semaine_fond"]))
            f = _police(14, True)
            f.setLetterSpacing(QFont.SpacingType.AbsoluteSpacing, 2)
            p.setFont(f)
            p.setPen(QColor(self.coul["semaine_texte"]))
            vx, vl = self._vue_h()
            p.drawText(QRectF(vx + 6, l["y"], vl - 12, sep),
                       _flag(Qt.AlignmentFlag.AlignLeft) | _flag(Qt.AlignmentFlag.AlignVCenter),
                       _TF('SEMAINE {0}', (d.isocalendar()[1])))
        y, h = l["y"] + sep, l["h"] - sep
        r = QRectF(0, y, w, h)
        ep, coul_auj, fond = self.base.jour_actuel() if est_auj else (0, None, None)
        if fond or d.weekday() >= 5:
            p.fillRect(r, QColor(fond or self.coul["weekend"]))
        self._zones.append((QRectF(0, y, w, h), l["iso"], None, _T('Double-clic : nouvel évènement')))
        p.setPen(QColor(self.coul["trait"]))
        xs = [self.LARG_JOUR + self.l_heure, self.x_midi + self.l_heure]
        xs += [x + self.l_titre for x in xs]
        for x in xs:
            p.drawLine(QPointF(x, y), QPointF(x, y + h - 1))
        p.fillRect(QRectF(self.x_midi - 1, y, 2, h), QColor(self.coul["trait_fort"]))
        # évènements
        yy = y + 3 + ep
        places = {None: (yy, self.HL)}          # hauteur de chaque évènement, pour les nombres
        for ev, hr in zip(l["hauts"], l["hh"]):
            places[id(ev)] = (yy, hr)
            self._barre_ev(p, ev, l["iso"], self.LARG_JOUR, self.x_fin, yy, hr)
            yy += hr + 1
        for g, dr, cle, hs in ((self.LARG_JOUR, self.x_midi, Rangement.DEMIS["M"], l["hm"]),
                               (self.x_midi, self.x_fin, Rangement.DEMIS["A"], l["ha"])):
            yd = yy
            for ev, hr in zip(l[cle], hs):
                places[id(ev)] = (yd, hr)
                self._barre_ev(p, ev, l["iso"], g, dr, yd, hr)
                yd += hr + 1
        # compteurs
        x = self.x_cpt
        for e, larg in self.cols:
            p.setPen(QColor(self.coul["trait"]))
            p.drawLine(QPointF(x, y), QPointF(x, y + h - 1))
            nombres = {}                        # deux valeurs à la même hauteur : additionnées
            for v, ev in l["vals"].get(e["col"], ()):
                yv, hv = places[None if ev is None else id(ev)]
                yv += (hv - self.HL) / 2
                nombres[yv] = nombres.get(yv, 0) + v
            for yv, v in nombres.items():
                self._nombre(p, QRectF(x + 2, yv, larg - 3, self.HL), fmt_compteur(v, e), e)
            self._zones.append((QRectF(x, y, larg, h), l["iso"], None,
                                _TF('{0}\n(double-clic : changer la valeur)', (e['nom']))))
            x += larg
        if self.cols:
            p.setPen(QColor(self.coul["trait"]))
            p.drawLine(QPointF(self.x_fin, y), QPointF(self.x_fin, y + h - 1))
        # jour : dessiné en dernier, il reste à gauche quand on défile de côté
        gx, _gl = self._vue_h()
        fond_date = fond or self.coul["weekend" if d.weekday() >= 5 else "fond"]
        clair = couleur_texte_auto(fond) if fond else self.coul["texte"]
        if self.passes[0] and d < date.today():       # [AGENDA-JOURS-PASSES]
            _on, fond_date, clair = self.passes
        p.fillRect(QRectF(gx, y, self.LARG_JOUR, h), QColor(fond_date))
        p.fillRect(QRectF(gx + self.LARG_JOUR - 1, y, 2, h), QColor(self.coul["trait_fort"]))
        milieu = _flag(Qt.AlignmentFlag.AlignVCenter)
        p.setPen(QColor(self.coul["trait"]))
        p.drawLine(QPointF(gx + self.LARG_MOIS, y), QPointF(gx + self.LARG_MOIS, y + h - 1))
        p.setFont(_police(11, True))
        p.setPen(QColor(clair))
        p.drawText(QRectF(gx, y, self.LARG_MOIS, h), _flag(Qt.AlignmentFlag.AlignCenter), self.MOIS_COURTS[d.month - 1])
        p.setFont(_police(12, True))
        p.setPen(QColor(self.coul["or_"] if est_auj and not fond else clair))
        nom_jour = JOURS[d.weekday()]
        while p.font().pixelSize() > 9 and QFontMetrics(p.font()).horizontalAdvance(nom_jour) > 69:
            p.setFont(_police(p.font().pixelSize() - 1, True))         # « Wednesday », plus long
        p.drawText(QRectF(gx + self.LARG_MOIS + 5, y, 70, h), _flag(Qt.AlignmentFlag.AlignLeft) | milieu, nom_jour)
        p.setFont(_police(12, True))
        p.drawText(QRectF(gx + self.LARG_JOUR - 32, y, 26, h), _flag(Qt.AlignmentFlag.AlignRight) | milieu, str(d.day))
        r = QRectF(gx, y, _gl, h)            # cadres : la partie visible
        if est_auj and coul_auj:
            self._cadre_auj(p, r, ep, coul_auj)
        if l["iso"] == self.sel_date and self.sel_id is None:
            p.setPen(QPen(QColor(self.coul["choisi"]), 2))
            p.drawRect(r.adjusted(1 + ep, 1 + ep, -1 - ep, -1 - ep))

    def _barre_ev(self, p, ev, d_iso, gauche, droite, y, h):
        """Un évènement, comme dans le tableur : heure, titre, lieu, chacun dans sa colonne."""
        r = QRectF(gauche + 2, y, droite - gauche - 4, h)
        self._puce(p, r, dict(ev, titre="", lieu="", heure="", cloche="", desc_plage=False), d_iso)
        # _puce a dessiné le fond et la croix : l'évènement complet reprend sa place pour la souris
        _r, croix, _ev = self._puces.pop()
        self._puces.append((r, croix, ev))
        _r, _d, lid, _t = self._zones.pop()
        self._zones.append((r, d_iso, lid, self._texte_puce(ev) + _T('\n(double-clic : modifier)')))
        p.save()
        p.setClipRect(r)
        p.setPen(QColor(ev["fg"]))
        f = self._police_ev(ev)
        p.setFont(f)
        fm = QFontMetrics(f)
        if ev["heure"] and ev["deb"] is not None:
            zone = QRectF(gauche + 3, y, self.l_heure - 5, h)
            p.drawText(zone, _flag(Qt.AlignmentFlag.AlignCenter),
                       fm.elidedText(ev["heure"], Qt.TextElideMode.ElideRight, int(zone.width())))
        for t, x, larg in self._morceaux(ev, droite, gauche):
            if larg < 8:
                continue
            if h > self.HL and fm.horizontalAdvance(t) > larg:
                p.drawText(QRectF(x, y, larg, h), self._A_LA_LIGNE(), t)
            else:
                p.drawText(QRectF(x, y, larg, h), _flag(Qt.AlignmentFlag.AlignVCenter),
                           fm.elidedText(t, Qt.TextElideMode.ElideRight, int(larg)))
        p.restore()

    @staticmethod
    def _nombre(p, r, texte, e):
        p.fillRect(r, QColor(e["bg"]))
        p.setPen(QColor(e["fg"]))
        p.setFont(_police(11, True))
        if QFontMetrics(p.font()).horizontalAdvance(texte) > r.width() - 4:
            p.setFont(_police(9, True))
        p.drawText(r, _flag(Qt.AlignmentFlag.AlignCenter), texte)

    def _entete(self, p, y, w):
        h = self.TETE
        p.fillRect(QRectF(0, y, w, h), QColor(self.coul["fond"]))
        p.fillRect(QRectF(0, y + h - 2, w, 2), QColor(self.coul["trait_fort"]))
        centre = _flag(Qt.AlignmentFlag.AlignCenter)
        p.setPen(QColor(self.coul["texte"]))
        for g, dr, nom in ((self.LARG_JOUR, self.x_midi, _T('MATIN')), (self.x_midi, self.x_fin, _T('APRÈS-MIDI'))):
            x1 = g + self.l_heure
            x2 = x1 + self.l_titre
            p.setFont(_police(14, True))
            p.drawText(QRectF(g, y, self.l_heure, h - 2), centre, _T('HEURE', 'TIME'))
            p.drawText(QRectF(x2, y, dr - x2, h - 2), centre, _T('LIEU', 'PLACE'))
            p.setFont(_police(17, True))
            p.drawText(QRectF(x1, y, x2 - x1, h - 2), centre, nom)
            p.fillRect(QRectF(g - 1, y, 2, h), QColor(self.coul["trait_fort"]))
        x = self.x_cpt
        p.setFont(_police(10, True))
        for e, larg in self.cols:
            r = QRectF(x + 2, y + 4, larg - 3, h - 10)
            p.fillRect(r, QColor(e["bg"]))
            p.setPen(QColor(e["fg"]))
            p.drawText(r, centre, QFontMetrics(p.font()).elidedText(
                e["nom"], Qt.TextElideMode.ElideRight, int(r.width() - 2)))
            x += larg
        gx, _gl = self._vue_h()
        p.fillRect(QRectF(gx, y, self.LARG_JOUR, h - 2), QColor(self.coul["fond"]))
        p.fillRect(QRectF(gx + self.LARG_JOUR - 1, y, 2, h), QColor(self.coul["trait_fort"]))
        p.setPen(QColor(self.coul["or_"]))
        # même taille que MATIN, un peu moins si le nom est trop long (SEPTEMBRE)
        nom = MOIS[self.mois - 1]
        p.setFont(_police(next((t for t in range(17, 10, -1) if QFontMetrics(_police(t, True)).horizontalAdvance(nom)
                                <= self.LARG_JOUR - 8), 10), True))
        p.drawText(QRectF(gx, y, self.LARG_JOUR, h - 2), centre, nom)

    def _pied(self, p, y, w):
        """Total du mois affiché (celui du titre)."""
        h = self.PIED
        p.fillRect(QRectF(0, y, w, h), QColor(self.coul["fond"]))
        p.fillRect(QRectF(0, y, w, 2), QColor(self.coul["trait_fort"]))
        if not self.cols:
            return
        p.setFont(_police(12, True))
        p.setPen(QColor(self.coul["texte"]))
        p.drawText(QRectF(0, y + 2, self.x_cpt - 10, h - 2), _flag(Qt.AlignmentFlag.AlignRight)
                   | _flag(Qt.AlignmentFlag.AlignVCenter), _TF('TOTAL {0} {1}', (MOIS[self.mois - 1]), (self.an)))
        tot, x = self.totaux.get((self.an, self.mois), {}), self.x_cpt
        for e, larg in self.cols:
            if tot.get(e["col"]):
                self._nombre(p, QRectF(x + 2, y + 4, larg - 3, h - 6), fmt_compteur(tot[e["col"]], e), e)
            x += larg


class VueSemaines(_VueDessinee):
    """[AGENDA-SEMAINES] 09/12 (demandé) : plusieurs semaines à la suite
    (2 à 8, réglable), à partir d'une semaine choisie. Roulette = une semaine
    plus tôt / plus tard. Même dessin que MOIS ; numéro de semaine à gauche,
    le 1er du mois porte le nom du mois, un mois sur deux a un fond plus clair."""
    def afficher(self, lundi, nb):
        self.debut, self.nb = lundi, nb
        self.update()

    def paintEvent(self, _e):
        if not hasattr(self, "debut"):
            return
        self._zones = []
        self._puces = []
        p = QPainter(self)
        w, h = self.width(), self.height()
        p.fillRect(self.rect(), QColor("#1e1e1e"))
        tete, gx = 26, 40
        cw, ch = (w - gx) / 7, (h - tete) / self.nb
        p.fillRect(QRectF(0, 0, w, tete), QColor("#1a1a1a"))
        p.setFont(_police(12, True))
        p.setPen(QColor("#FFFFFF"))
        for i in range(7):
            p.drawText(QRectF(gx + i * cw, 0, cw, tete), _flag(Qt.AlignmentFlag.AlignCenter), JOURS[i])
        auj = date.today().isoformat()
        hl = 19
        t_repos = _taille_libelle_repos(self.base, cw, ch / 2 - NUMERO_JOUR_H, TAILLE_REPOS)   # [AGENDA-REPOS-HARMONISE]
        for s in range(self.nb):
            lundi = self.debut + timedelta(7 * s)
            y = tete + s * ch
            p.setFont(_police(11))
            p.setPen(QColor("#888888"))
            p.drawText(QRectF(0, y + 3, gx - 6, 17), _flag(Qt.AlignmentFlag.AlignRight)
                       | _flag(Qt.AlignmentFlag.AlignVCenter), _T('S{0}', 'W{0}').format((lundi.isocalendar()[1])))
            for i in range(7):
                d = lundi + timedelta(i)
                di = d.isoformat()
                x = gx + i * cw
                r = QRectF(x, y, cw, ch)
                p.fillRect(r, QColor("#242424" if d.month % 2 else "#1e1e1e"))
                ep, fond = 0, None                        # [AGENDA-JOUR-ACTUEL] comme en MOIS
                if di == auj:
                    ep, coul_auj, fond = self.base.jour_actuel()
                    if fond:
                        p.fillRect(r, QColor(fond))
                e = max(3, ep + 1) if ep else 3
                plein = self.base.repos_case_entiere()    # [AGENDA-REPOS-CASE-ENTIERE]
                if plein:
                    rm, ra = self.base.repos_du_jour(d)
                    evs = evenements_jour(self.base, di)
                    y_puces, zt = self._repos_avant(p, x, y, cw, ch, rm, ra, evs, t_repos)
                else:
                    rm = False
                    evs = self._evs_case(di)         # [AGENDA-REPOS-COMME-EVENEMENT]
                    y_puces = y + 23
                self._zones.append((r, di, None, _bulle_jour()))
                # le 1er du mois (et la toute première case) : nom du mois avec le numéro
                txt = f"{d.day} {MOIS[d.month - 1]}" if d.day == 1 or (s == 0 and i == 0) else str(d.day)
                p.setFont(_police(12, True))
                larg = min(cw - 2 * e, max(26, QFontMetrics(p.font()).horizontalAdvance(txt) + 8))
                zone_num = QRectF(x + e, y + e, larg, 17)
                if di == auj:
                    if coul_auj:                 # [SANS-COULEUR]
                        p.fillRect(zone_num, QColor(coul_auj))
                    p.setPen(QColor(couleur_texte_auto(coul_auj or fond or "#1e1e1e")))
                elif rm:
                    p.setPen(QColor(couleur_texte_auto(self.base.couleur_repos())))
                elif d.day == 1:
                    p.setPen(QColor(OR))
                else:
                    p.setPen(QColor("#FFFFFF"))
                p.drawText(zone_num, _flag(Qt.AlignmentFlag.AlignCenter), txt)
                y_puces += e - 3
                bas = self._placer_puces(p, x + e, y_puces, cw - 2 * e, y + ch - 1 - ep - y_puces,
                                         evs, di, hl,   # [AGENDA-PUCE-A-LA-LIGNE]
                                         couleur_texte_auto(fond) if fond else "#AAAAAA")
                if plein:
                    self._repos_apres(p, x, y, cw, ch, rm, ra, evs, bas, t_repos, zt)
                p.setPen(QColor("#333"))
                p.drawRect(r)
                if di == auj:
                    self._cadre_auj(p, r, ep, coul_auj)
                if di == self.sel_date and self.sel_id is None:
                    p.setPen(QPen(QColor(BLE), 2))
                    p.drawRect(r.adjusted(1 + ep, 1 + ep, -1 - ep, -1 - ep))
        p.end()


class VueAnnee(_VueDessinee):
    def afficher(self, an):
        self.an = an
        self.update()

    def paintEvent(self, _e):
        if not hasattr(self, "an"):
            return
        self._zones = []
        self._puces = []
        p = QPainter(self)
        w, h = self.width(), self.height()
        p.fillRect(self.rect(), QColor("#1e1e1e"))
        gx, tete = 96, 22
        cw = (w - gx - 10) / 31
        rh = min(44, (h - tete - 40) / 12)
        p.setFont(_police(11))
        p.setPen(QColor("#888"))
        for j in range(31):
            p.drawText(QRectF(gx + j * cw, 0, cw, tete), _flag(Qt.AlignmentFlag.AlignCenter), str(j + 1))
        auj = date.today().isoformat()
        info = self.base.annee(self.an)
        vides = {info.get("couleur_vide"), info.get("couleur_jour"), None, "#FFFFFF"}
        for m in range(12):
            y = tete + m * rh
            p.setPen(QColor(OR))
            p.setFont(_police(11, True))
            p.drawText(QRectF(6, y, gx - 10, rh), _flag(Qt.AlignmentFlag.AlignVCenter), MOIS[m])
            nb = calendar.monthrange(self.an, m + 1)[1]
            for j in range(31):
                r = QRectF(gx + j * cw + 1, y + 1, cw - 2, rh - 2)
                if j >= nb:
                    p.fillRect(r, QColor("#141414"))
                    continue
                d = date(self.an, m + 1, j + 1)
                di = d.isoformat()
                p.fillRect(r, QColor("#2c2c2c" if d.weekday() >= 5 else "#242424"))
                rm, ra = self.base.repos_du_jour(d)      # [AGENDA-REPOS]
                if rm or ra:
                    repos = QColor(self.base.couleur_repos())   # [AGENDA-COULEUR-EXACTE] opaque
                    if rm:
                        p.fillRect(QRectF(r.x(), r.y(), r.width(), r.height() / 2), repos)
                    if ra:
                        p.fillRect(QRectF(r.x(), r.y() + r.height() / 2, r.width(), r.height() / 2), repos)
                evs = evenements_jour(self.base, di)
                cm = next((e["bg"] for e in evs if e["demi"] in "MJ" and e["bg"] not in vides), None)
                ca = next((e["bg"] for e in evs if e["demi"] in "AJ" and e["bg"] not in vides), None)
                if cm:
                    p.fillRect(QRectF(r.x(), r.y(), r.width(), r.height() / 2), QColor(cm))
                if ca:
                    p.fillRect(QRectF(r.x(), r.y() + r.height() / 2, r.width(), r.height() / 2), QColor(ca))
                if di == auj:
                    p.setPen(QPen(QColor(OR), 2))
                    p.drawRect(r.adjusted(1, 1, -1, -1))
                if di == self.sel_date:
                    p.setPen(QPen(QColor("#FFFFFF"), 2))
                    p.drawRect(r.adjusted(1, 1, -1, -1))
                tip = f"{JOURS[d.weekday()]} {d.day} {MOIS[m].lower()}"
                if evs:
                    tip += " : " + ", ".join((e.get("cloche") or "") + e["titre"] for e in evs[:6])
                self._zones.append((r, di, None, tip))
        p.setPen(QColor("#888"))
        p.setFont(_police(11))
        p.drawText(QRectF(gx, tete + 12 * rh + 8, w - gx, 20), _flag(Qt.AlignmentFlag.AlignLeft),
                   _T('Une case par jour : moitié haute = matin, moitié basse = après-midi. ')
                   + _bulle_jour(True))
        p.end()


# ───────────────────────────── colonnes de gauche et de droite ─────────────────────────────

def lire_rappels_todo(dossier_app):
    """Rappels du bouton TODO (agenda.json de COURRIER), en lecture seule."""
    try:
        with open(os.path.join(dossier_app, "agenda.json"), "r", encoding="utf-8") as f:
            brut = json.load(f)
    except Exception:
        return []
    res = []
    for r in brut if isinstance(brut, list) else []:
        try:
            res.append((datetime.fromisoformat(r["date_heure"]), str(r.get("texte", "")),
                        r.get("periodicite") or "aucune"))
        except Exception:
            continue
    return sorted(res, key=lambda x: x[0])


def lire_taches_avec_id(dossier_app):
    """[AGENDA-TACHES-SUPPR] Comme lire_rappels_todo, avec l'identifiant de
    chaque tâche en 4e et, en 5e, 🔔 / 🔔🔔 / « » [AGENDA-CLOCHE] :
    (date_heure, texte, périodicité, id, rappel)."""
    try:
        with open(os.path.join(dossier_app, "agenda.json"), "r", encoding="utf-8") as f:
            brut = json.load(f)
    except Exception:
        return []
    res = []
    for r in brut if isinstance(brut, list) else []:
        try:
            res.append((datetime.fromisoformat(r["date_heure"]), str(r.get("texte", "")),
                        r.get("periodicite") or "aucune", r.get("id"),
                        "" if r.get("sans_rappel") else cloche_du_son(r.get("son"))))
        except Exception:
            continue
    return sorted(res, key=lambda x: x[0])


# [AGENDA-TACHES-CATEGORIES] 15/12/2026 (demandé) : les tâches ont LEURS catégories, à part de
# celles de l'agenda : categories_taches.json = [{"id", "bg", "nom"}], vide au départ.
# Une tâche (agenda.json) garde l'identifiant de la sienne dans « categorie » : renommer ou
# recolorer une catégorie suffit, ses tâches suivent ; retirée, ses tâches n'en ont plus.
def lire_categories_taches(dossier_app, fichier="categories_taches.json"):
    try:
        with open(os.path.join(dossier_app, fichier), "r", encoding="utf-8") as f:
            brut = json.load(f)
    except Exception:
        return []
    return [e for e in brut if isinstance(e, dict) and e.get("id") and QColor(e.get("bg") or "").isValid()] \
        if isinstance(brut, list) else []


def ecrire_categories_taches(dossier_app, cats, fichier="categories_taches.json"):
    chemin = os.path.join(dossier_app, fichier)
    with open(chemin + ".tmp", "w", encoding="utf-8") as f:
        json.dump(cats, f, ensure_ascii=False, indent=1)
    os.replace(chemin + ".tmp", chemin)


# [AGENDA-NOTES-CATEGORIES] 15/12/2026 (demandé) : pareil pour les notes, avec LEURS
# catégories (categories_notes.json), jamais mêlées à celles des tâches ni de l'agenda.
FICHIER_CATEGORIES_NOTES = "categories_notes.json"


def _fichier_separateurs(dossier_app, genre):
    """[AGENDA-SEPARATEURS] separateurs_taches.json / separateurs_notes.json."""
    return os.path.join(dossier_app, f"separateurs_{genre}.json")


def lire_separateurs(dossier_app, genre):
    try:
        with open(_fichier_separateurs(dossier_app, genre), encoding="utf-8") as fh:
            seps = json.load(fh)
        return [s for s in seps if isinstance(s, dict) and s.get("id")]
    except (OSError, ValueError, TypeError):
        return []


def ecrire_separateurs(dossier_app, genre, seps):
    chemin = _fichier_separateurs(dossier_app, genre)
    try:
        with open(chemin + ".tmp", "w", encoding="utf-8") as fh:
            json.dump(seps, fh, ensure_ascii=False, indent=1)
        os.replace(chemin + ".tmp", chemin)
    except OSError:
        pass


def lire_categories_notes(dossier_app):
    return lire_categories_taches(dossier_app, FICHIER_CATEGORIES_NOTES)


def couleur_de_tache(r, cats):
    """Couleur de la catégorie de la tâche (ou de la note) r, ou None."""
    c = r.get("categorie")
    bg = next((e["bg"] for e in cats if c and e.get("id") == c), None)
    return None if est_sans_couleur(bg) else bg


def couleurs_des_taches(dossier_app):
    """{id de la tâche: couleur de sa catégorie}."""
    cats = {e["id"]: e for e in lire_categories_taches(dossier_app)}
    try:
        with open(os.path.join(dossier_app, "agenda.json"), "r", encoding="utf-8") as f:
            brut = json.load(f)
    except Exception:
        return {}
    res = {}
    for r in brut if isinstance(brut, list) else []:
        e = cats.get(r.get("categorie")) if isinstance(r, dict) and r.get("id") else None
        if e and not est_sans_couleur(e["bg"]):
            res[r["id"]] = e["bg"]
    return res


def rappels_du_jour(rappels, d):
    """rappels : (date_heure, texte, périodicité[, id]) ; rendus tels quels."""
    res = []
    for r in rappels:
        dt, per = r[0], r[2]
        j = dt.date()
        ok = (j == d or (per == "an" and (j.month, j.day) == (d.month, d.day))
              or (per == "mois" and j.day == d.day and d >= j)
              or (per == "semaine" and j.weekday() == d.weekday() and d >= j)
              or (per == "jour" and d >= j))
        if ok:
            res.append(r)
    return res


def lire_date(texte, an_defaut):
    m = re.match(r"^\s*(\d{1,2})\s*[/.\- ]\s*(\d{1,2})(?:\s*[/.\- ]\s*(\d{2,4}))?\s*$", texte or "")
    if not m:
        return None
    an = int(m.group(3)) if m.group(3) else an_defaut
    if an < 100:
        an += 2000
    try:
        return date(an, int(m.group(2)), int(m.group(1)))
    except ValueError:
        return None


def _vider_layout(lay):
    """Retire et détruit tout de suite les widgets d'un layout (sinon les
    anciens restent affichés par-dessus les nouveaux jusqu'au prochain tour)."""
    while lay.count():
        it = lay.takeAt(0)
        w = it.widget()
        if w is not None:
            w.hide()
            w.setParent(None)
            w.deleteLater()
        elif it.layout() is not None:
            _vider_layout(it.layout())


def _montrer_layout(lay):
    """Affiche tout de suite les widgets ajoutés à un layout : Qt ne le fait qu'au tour
    suivant, et d'ici là ils comptent pour zéro (fenêtre repliée, ascenseur remonté).
    Un widget caché exprès (setVisible(False)) le reste."""
    for i in range(lay.count()):
        it = lay.itemAt(i)
        w = it.widget()
        if w is None:
            if it.layout() is not None:
                _montrer_layout(it.layout())
        elif w.isHidden() and not w.testAttribute(Qt.WidgetAttribute.WA_WState_ExplicitShowHide):
            w.show()


def _maj_d_un_coup(nom_layout=None):
    """[MAJ-D-UN-COUP] 19/12/2026 (demandé) : décorateur des méthodes qui vident puis
    refont une liste. Avant, on voyait la fenêtre se replier puis se rouvrir. L'affichage
    est figé pendant la reconstruction, puis montré une seule fois, déjà en place."""
    def decorer(methode):
        @functools.wraps(methode)
        def f(self, *a, **k):
            fige = self.isVisible() and self.updatesEnabled()     # déjà figé par un appelant : il s'en charge
            if fige:
                self.setUpdatesEnabled(False)
            try:
                return methode(self, *a, **k)
            finally:
                try:
                    lay = getattr(self, nom_layout, None) if nom_layout else None
                    if lay is not None:
                        _montrer_layout(lay)
                        w = lay.parentWidget()
                        while w is not None:          # du contenu vers la fenêtre
                            if w.layout() is not None:
                                w.layout().activate()
                            if w is self:
                                break
                            w = w.parentWidget()
                finally:
                    if fige:
                        self.setUpdatesEnabled(True)
        return f
    return decorer


def _titre_section(texte):
    q = QLabel(texte)
    q.setStyleSheet(f"color:{OR};font-weight:bold;letter-spacing:1px;margin-top:10px;")
    return q


def _px_qui_tient(texte, place, px, mini):
    """[AGENDA-NOM-DU-JOUR] 21/12/2026 : la plus grande taille (de px à mini) où
    le texte, en Verdana gras, tient dans place pixels."""
    f = QFont("Verdana")
    f.setBold(True)
    while px > mini:
        f.setPixelSize(px)
        if QFontMetrics(f).horizontalAdvance(texte) <= place:
            break
        px -= 1
    return px


def _barre_du_jour(texte):
    """[AGENDA-NOM-DU-JOUR] _barre_section de la fiche du jour (318 px) : police
    un peu réduite si le nom du jour rend le texte trop long."""
    q = _barre_section(texte)
    px = _px_qui_tient(texte, 300, 12, 10)
    if px < 12:
        q.setStyleSheet(q.styleSheet().replace("font-size:9pt;", f"font-size:{px}px;"))
    return q


def _barre_section(texte):
    """[AGENDA-BARRE-ROUGE] 12/12 (demandé) : même barre rouge que les séparateurs
    de date de la liste des mails de COURRIER (#A52A2A, Verdana 9 gras, 26 px)."""
    q = QLabel(texte)
    q.setFixedHeight(26)
    q.setStyleSheet("QLabel{background:#A52A2A;color:white;font-family:Verdana;font-size:9pt;"
                    "font-weight:bold;padding-left:10px;}")
    return q


STYLE_PETIT_CALENDRIER = """
    QCalendarWidget QAbstractItemView {
        selection-background-color: #A52A2A;   /* jour choisi en rouge */
        selection-color: white;
        font-family: Verdana; font-size: 11px;
    }
    QCalendarWidget QWidget#qt_calendar_navigationbar {
        background-color: #1a1a1a;
    }
    QCalendarWidget QToolButton {
        background-color: #1a1a1a; color: white;
        font-family: Verdana; font-size: 11px; font-weight: bold;
    }
    QCalendarWidget QToolButton::menu-indicator { image: none; }
    QCalendarWidget QToolButton:hover { background-color: #A52A2A; }
    QCalendarWidget QToolButton#qt_calendar_prevmonth,
    QCalendarWidget QToolButton#qt_calendar_nextmonth {
        background-color: #A52A2A; border: none;
        min-width: 22px; min-height: 20px;
    }
    QCalendarWidget QToolButton#qt_calendar_prevmonth:hover,
    QCalendarWidget QToolButton#qt_calendar_nextmonth:hover {
        background-color: #DAA520;
    }
    QCalendarWidget QMenu { background-color: #1e1e1e; color: white; }
    QCalendarWidget QMenu::item:selected { background-color: #A52A2A; }
    QCalendarWidget QSpinBox {
        background-color: #1e1e1e; color: white;
        border: 1px solid #5a5a5a; font-family: Verdana; font-size: 11px;
    }
"""


class JourActuelEnOr(QObject):
    """[CALENDRIER-JOUR-OR] 21/12/2026 (demandé) : dans un petit calendrier, le jour
    actuel en jaune or. Le jour choisi (rouge de la feuille de style) passe devant,
    aussi quand c'est le jour actuel. Recalculé à chaque ouverture : COURRIER
    reste souvent ouvert après minuit.
    Même classe dans courrier.py."""

    def __init__(self, cal):
        super().__init__(cal)
        self._cal, self._jour = cal, None
        cal.installEventFilter(self)
        self.maj()

    def maj(self):
        from PySide6.QtCore import QDate
        from PySide6.QtGui import QTextCharFormat
        jour = QDate.currentDate()
        if jour == self._jour:
            return
        if self._jour is not None:
            self._cal.setDateTextFormat(self._jour, QTextCharFormat())
        fmt = QTextCharFormat()
        fmt.setBackground(QColor("#DAA520"))
        fmt.setForeground(QColor("black"))
        fmt.setFontWeight(700)
        self._cal.setDateTextFormat(jour, fmt)
        self._jour = jour

    def eventFilter(self, obj, event):
        if event.type() == QEvent.Type.Show:
            self.maj()
        return False


def habiller_calendrier(champ_date):
    """[CALENDRIER-JOUR-OR] Calendrier déroulant d'un QDateEdit de l'agenda, comme
    celui de TÂCHES : jour choisi en rouge, jour actuel en or, week-ends en rouge."""
    from PySide6.QtGui import QTextCharFormat
    cal = champ_date.calendarWidget()
    cal.setStyleSheet(STYLE_PETIT_CALENDRIER)
    hdr = QTextCharFormat()
    hdr.setForeground(QColor("black"))
    hdr.setFontWeight(700)
    cal.setHeaderTextFormat(hdr)
    rouge = QTextCharFormat()
    rouge.setForeground(QColor(COULEUR_MINICAL_DEFAUT))
    rouge.setFontWeight(700)
    cal.setWeekdayTextFormat(Qt.DayOfWeek.Saturday, rouge)
    cal.setWeekdayTextFormat(Qt.DayOfWeek.Sunday, rouge)
    cal.setGridVisible(False)
    JourActuelEnOr(cal)


class MiniCalendrier(QCalendarWidget):
    """[AGENDA-MINICAL] Même calendrier que la fenêtre TODO de COURRIER
    (copie de habiller_calendrier dans courrier.py) : navigation sombre,
    flèches rouges, sélection rouge, samedis et dimanches en rouge."""
    choisi = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        from PySide6.QtGui import QTextCharFormat
        self.setVerticalHeaderFormat(QCalendarWidget.VerticalHeaderFormat.NoVerticalHeader)
        self.setGridVisible(False)
        self.setFixedHeight(190)
        self.setStyleSheet(STYLE_PETIT_CALENDRIER)
        hdr = QTextCharFormat()
        hdr.setForeground(QColor("black"))
        hdr.setFontWeight(700)
        self.setHeaderTextFormat(hdr)
        # [AGENDA-MINICAL-REPOS] couleur des jours : samedi-dimanche en rouge, ou les
        # jours de repos des RÉGLAGES ; source_repos est posé par le volet de gauche
        self.source_repos = None
        self.jours_colores = {5: True, 6: True}     # jour de la semaine -> journée entière ?
        self.couleur_jours = COULEUR_MINICAL_DEFAUT
        self._appliquer_repos()
        self.clicked.connect(lambda qd: self.choisi.emit(date(qd.year(), qd.month(), qd.day()).isoformat()))
        # [AGENDA-MINICAL-MAJ] 09/12 (demandé) : nom du mois en majuscules ; Qt
        # réécrit le bouton à chaque changement de page, d'où le singleShot
        self.currentPageChanged.connect(lambda *_: QTimer.singleShot(0, self._majuscules))
        QTimer.singleShot(0, self._majuscules)

    def paintCell(self, p, rect, qd):
        """[CALENDRIER-JOUR-OR] Le jour actuel toujours en or, même quand il est le
        jour affiché (c'est le cas à l'ouverture) ; un autre jour choisi est en rouge."""
        if qd != QDate.currentDate():
            super().paintCell(p, rect, qd)
            return
        p.save()
        p.fillRect(rect, QColor(OR))
        p.setPen(QColor("black"))
        police = p.font()
        police.setBold(True)
        p.setFont(police)
        p.drawText(rect, Qt.AlignmentFlag.AlignCenter, str(qd.day()))
        p.restore()

    def _majuscules(self):
        try:
            b = self.findChild(QToolButton, "qt_calendar_monthbutton")
        except RuntimeError:
            return
        if b is None:
            return
        b.setText(MOIS[self.monthShown() - 1])
        if b.menu() is not None:
            for k, act in enumerate(b.menu().actions()[:12]):
                act.setText(MOIS[k])

    def afficher(self, cur, sel=None):
        """cur = mois montré ; sel = jour allumé (aujourd'hui ou le jour cliqué)."""
        from PySide6.QtCore import QDate
        s = sel or cur
        qd = QDate(s.year, s.month, s.day)
        # signaux coupés : sinon le changement de page renverrait l'agenda ici (boucle)
        self.blockSignals(True)
        if self.selectedDate() != qd:
            self.setSelectedDate(qd)
        self.setCurrentPage(cur.year, cur.month)
        self.blockSignals(False)
        self._majuscules()
        self._appliquer_repos()
        self._marquer_periode()

    def _appliquer_repos(self):
        """[AGENDA-MINICAL-REPOS] Option cochée : les jours ayant une demi-journée
        de repos prennent la couleur choisie (gras = journée entière, italique =
        demi-journée) ; décochée : samedi et dimanche en rouge, comme avant."""
        from PySide6.QtGui import QTextCharFormat
        jours, couleur = {5: True, 6: True}, COULEUR_MINICAL_DEFAUT
        if self.source_repos is not None:
            try:
                actif, coul, demis = self.source_repos()
            except Exception:
                actif = False
            if actif:
                couleur = coul
                jours = {}
                for j in range(7):
                    m, a = f"{j}M" in demis, f"{j}A" in demis
                    if m or a:
                        jours[j] = m and a
        self.jours_colores, self.couleur_jours = jours, couleur
        qt_jours = (Qt.DayOfWeek.Monday, Qt.DayOfWeek.Tuesday, Qt.DayOfWeek.Wednesday,
                    Qt.DayOfWeek.Thursday, Qt.DayOfWeek.Friday, Qt.DayOfWeek.Saturday,
                    Qt.DayOfWeek.Sunday)
        for j, qj in enumerate(qt_jours):
            fmt = QTextCharFormat()
            if j in jours:
                fmt.setForeground(QColor(couleur))
                fmt.setFontWeight(700)
                fmt.setFontItalic(not jours[j])
            else:
                fmt.setForeground(QColor("#000000"))
            self.setWeekdayTextFormat(qj, fmt)

    def _marquer_periode(self):
        """[AGENDA-MINICAL-SEMAINE] 09/12 (demandé) : vues SEMAINE et SEMAINES,
        les jours affichés en blé (#F5DEB3) ; le jour choisi reste en rouge
        (couleur de sélection). self.periode = (premier jour, nombre de jours)
        ou None, posé par la fenêtre à chaque rafraîchissement."""
        from PySide6.QtCore import QDate
        from PySide6.QtGui import QTextCharFormat
        self.setDateTextFormat(QDate(), QTextCharFormat())     # efface l'ancienne période
        periode = getattr(self, "periode", None)
        if not periode:
            return
        debut, nb = periode
        for k in range(nb):
            d = debut + timedelta(k)
            fmt = QTextCharFormat()
            fmt.setBackground(QColor(BLE))
            entier = self.jours_colores.get(d.weekday())     # [AGENDA-MINICAL-REPOS]
            fmt.setForeground(QColor(self.couleur_jours if entier is not None else "#000000"))
            if entier is not None:
                fmt.setFontWeight(700)
                fmt.setFontItalic(not entier)
            self.setDateTextFormat(QDate(d.year, d.month, d.day), fmt)


class _BoutonOnglet(QPushButton):
    """[REGLAGES-TACHES-NOTES] onglet TÂCHES / NOTES : double-clic = ses réglages."""
    double_clic = Signal()

    def mouseDoubleClickEvent(self, e):
        if e.button() == Qt.MouseButton.LeftButton:
            self.double_clic.emit()
            e.accept()
            return
        super().mouseDoubleClickEvent(e)


class PanneauGauche(QScrollArea):
    def __init__(self, fenetre):
        super().__init__()
        self.f = fenetre
        self.setWidgetResizable(True)
        self.setFixedWidth(290)   # le calendrier de COURRIER (lun. … dim.) demande ~270 px
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setStyleSheet("QScrollArea{border:none;border-right:1px solid #3a3a3a;background:#222;}"
                           "QWidget#fond{background:#222;}"
                           "QCheckBox{color:white;font-family:Verdana;font-size:11px;spacing:6px;}"
                           "QCheckBox::indicator{width:12px;height:12px;border:1px solid #888;background:#1e1e1e;}"
                           f"QCheckBox::indicator:checked{{background:{OR};border:1px solid {OR};}}"
                           "QLabel{color:white;}")
        fond = QWidget()
        fond.setObjectName("fond")
        self.lay = QVBoxLayout(fond)
        self.lay.setContentsMargins(8, 8, 8, 8)
        self.lay.setSpacing(3)
        self.cal = MiniCalendrier()
        self.cal.source_repos = lambda: self.f.base.reglage_minical()   # [AGENDA-MINICAL-REPOS]
        self.cal.choisi.connect(lambda di: self.f.selectionner(di, None, naviguer=True))
        self.cal.currentPageChanged.connect(lambda an, mois: QTimer.singleShot(0, lambda: self.f.aller_au_mois(an, mois)))
        self.lay.addWidget(self.cal)
        self.zone = QVBoxLayout()
        self.zone.setSpacing(3)
        self.lay.addLayout(self.zone)
        self.lay.addStretch(1)
        self.setWidget(fond)
        # [AGENDA-PANNEAU-ASCENSEUR] 13/12 : beaucoup de tâches → ascenseur vertical ;
        # il prenait sa place sur les 290 px et cachait la colonne « dim. » du
        # calendrier. Le panneau s'élargit de la largeur de l'ascenseur à la place.
        self.verticalScrollBar().rangeChanged.connect(
            lambda *_: QTimer.singleShot(0, self._largeur_selon_ascenseur))
        # [AGENDA-TACHES-SUPPR] 11/12/2026 (demandé) : tâche sélectionnée au
        # clic (fond blé), Suppr la supprime, clic droit → Modifier / Supprimer.
        self._tache_sel = None        # id de la tâche sélectionnée
        self._boutons_taches = {}     # id → bouton (refaits à chaque maj)
        self._couleurs_taches = {}    # [AGENDA-TACHES-CATEGORIES] id → couleur de catégorie
        self._b_modif = self._b_supp = None
        # [AGENDA-NOTES] 13/12 : onglet affiché (TÂCHES / NOTES) et note sélectionnée
        self._onglet = "taches"
        self._note_sel = None
        self._boutons_notes = {}
        self._couleurs_notes = {}     # [AGENDA-NOTES-CATEGORIES] id → couleur de catégorie
        self._b_modif_note = self._b_supp_note = None
        self._b_monter_note = self._b_descendre_note = None
        self._sep_sel = None          # [AGENDA-SEPARATEURS] id du séparateur sélectionné
        self._seps_widgets = {}
        self._cible_glisse = None
        sc = QShortcut(QKeySequence(Qt.Key.Key_Delete), self, self._suppr_clavier)
        sc.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)   # [SUPPR-AMBIGU]
        # [REGLAGES-TACHES-NOTES] catégories changées dans RÉGLAGES TÂCHES / NOTES
        signaux_categories().taches.connect(self._categories_relues)
        signaux_categories().notes.connect(self._categories_relues)

    def _categories_relues(self):
        try:
            self.f.rafraichir(ligne_id=self.f.sel_id, d_iso=self.f.sel_date or self.f.cur.isoformat())
        except RuntimeError:
            pass

    def _ouvrir_reglages(self, genre):
        """[REGLAGES-TACHES-NOTES] bouton ⚙ ou double-clic sur l'onglet."""
        ouvrir_reglages(genre, self.f, self.f.style_bouton, self.f.style_jaune, self.f.style_scrollbar)

    def _barre_actions(self, genre, nouveau, modifier, supprimer, monter=None, descendre=None):
        """[BARRE-CODES-COURRIER] 18/12/2026 (demandé) : la ligne sous TÂCHES / NOTES reprend les
        codes de la barre du compte de COURRIER : boutons rouges serrés, or au survol, RÉGLAGES et
        MODIF. en toutes lettres, puis + (nouvelle) − (supprimer) ▮ (séparateur).
        [BARRE-NOTES-ORDRE] 20/12/2026 (demandé) : pour les NOTES, pas de MODIF. ; même ordre que
        la barre du compte : RÉGLAGES + − = (modifier) ▮ α ▲ ▼.
        Rend (MODIF. ou =, −, ▲, ▼) ; ▲ ▼ None pour les tâches."""
        un, une = ("note", _T('la note')) if genre == "notes" else (_T('tâche'), _T('la tâche'))
        style = ("QPushButton{background-color:#A52A2A;color:white;border:none;"
                 "border-bottom:3px solid #6b1a1a;font-family:Verdana;font-size:%dpx;font-weight:bold;"
                 "padding:0px 4px;}"
                 "QPushButton:hover{background-color:#DAA520;color:black;}"
                 "QPushButton:pressed{background-color:#8a1a1a;padding-top:2px;}"
                 # 11/12 (demandé) : rouge même sans sélection
                 "QPushButton:disabled{background-color:#A52A2A;color:#d9a9a9;}")
        ligne = QHBoxLayout()
        ligne.setSpacing(2)

        def bouton(texte, bulle, slot, taille=13, large=None, part=1):
            b = QPushButton(texte)
            b.setStyleSheet(style % taille)
            b.setFixedHeight(28)
            if large:
                b.setFixedWidth(large)
                b.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)
            else:
                b.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            b.setToolTip(bulle)
            b.clicked.connect(lambda _=False: slot())
            ligne.addWidget(b, 0 if large else part)
            return b
        bouton(_T('RÉGLAGES'), (_T('RÉGLAGES NOTES : catégories, son proposé, tri alphabétique, achats courses') if genre == "notes"
                            else _T('RÉGLAGES TÂCHES : catégories, son proposé'))
               + _T('\n(aussi : double-clic sur le bouton ') + ("NOTES" if genre == "notes" else _T('TÂCHES')) + ")",
               lambda: self._ouvrir_reglages(genre), taille=10)
        bulle_modif = _TF('Modifier {0} sélectionnée (aussi : double-clic ou clic droit)', (une))
        if genre != "notes":
            b_modif = bouton(_T('MODIF.'), bulle_modif, modifier, taille=10)
        bouton("+", _TF('Nouvelle {0}', (un)), nouveau, large=24)
        b_supp = bouton("−", _TF('Supprimer {0} sélectionnée (aussi : touche Suppr ou clic droit)', (une)),
                        supprimer, large=24)
        if genre == "notes":
            b_modif = bouton("=", bulle_modif, modifier, large=24)
        bouton("▮", _T('Insérer une ligne de séparation avant la ligne sélectionnée'),
               lambda: self._inserer_sep(genre), large=22)
        b_monter = b_descendre = None
        if monter is not None:
            # [NOTES-TRI-ALPHA] 19/12/2026 (demandé) : le « α » de l'arbo, aussi dans cette barre
            bouton("α", _T('Trier toutes les notes par ordre alphabétique\n(une note se déplace ensuite avec ▲ ▼, ou en la glissant)'
),
                   self._trier_notes_alpha, large=22)
            b_monter = bouton("▲", _TF("Monter {0} sélectionnée d'un cran", (une)), monter, taille=10, large=22)
            b_descendre = bouton("▼", _TF("Descendre {0} sélectionnée d'un cran", (une)), descendre, taille=10, large=22)
        self.zone.addLayout(ligne)
        return b_modif, b_supp, b_monter, b_descendre

    def _bouton_reglages(self, ligne, genre):
        b = QPushButton("⚙")
        b.setStyleSheet("QPushButton{background-color:#A52A2A;color:white;border:none;"
                        "border-bottom:3px solid #6b1a1a;padding:0px;font-family:Verdana;"
                        "font-size:13px;font-weight:bold;}"
                        "QPushButton:hover{background-color:#DAA520;color:black;}")
        b.setFixedWidth(24)
        b.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Preferred)
        b.setCursor(Qt.CursorShape.PointingHandCursor)
        b.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        b.setToolTip((_T('RÉGLAGES NOTES') if genre == "notes" else _T('RÉGLAGES TÂCHES'))
                     + _T(' : catégories, son proposé') + (_T(', tri alphabétique, achats courses') if genre == "notes" else "")
                     + _T("\n(aussi : double-clic sur l'onglet)"))
        b.clicked.connect(lambda _=False: self._ouvrir_reglages(genre))
        ligne.addWidget(b, 0)

    def _largeur_selon_ascenseur(self):
        """[AGENDA-PANNEAU-ASCENSEUR] 290 px de contenu, ascenseur visible ou non."""
        try:
            vb = self.verticalScrollBar()
            w = 290 + (vb.sizeHint().width() if vb.maximum() > 0 else 0)
            if self.width() != w:
                self.setFixedWidth(w)
        except RuntimeError:
            pass

    # ── [AGENDA-TACHES-SUPPR] sélection, modification, suppression ──
    def _style_tache(self, b, passee, choisie, cat=None):
        large = 3
        if choisie:   # blé = sélectionné (trio de couleurs de COURRIER)
            fond, couleur, bord, survol = "#F5DEB3", "black", cat or OR, "#F5DEB3"
            large = 8 if cat else 3
        elif cat:     # [AGENDA-TACHES-CATEGORIES] 15/12 (demandé) : couleur exacte, opaque
            fond, survol, couleur = cat, cat, couleur_texte_auto(cat)
            bord = "transparent" if passee else OR
        else:
            fond, survol = "#2e2e2e", "#3a3a3a"
            # [AGENDA-TACHES-PASSEES-BLANC] 12/12 (demandé) : tâche passée en blanc,
            # sans barre marron (bord transparent : le texte reste aligné)
            couleur, bord = ("white", "transparent") if passee else ("white", OR)
        b.setStyleSheet(f"QPushButton{{text-align:left;background:{fond};color:{couleur};border:none;"
                        f"border-left:{large}px solid {bord};padding:4px 6px;font-family:Verdana;font-size:11px;"
                        # [AGENDA-TACHES-GRAS] 12/12 (demandé) : tâches à venir en gras
                        + ("" if passee else "font-weight:bold;") + "}"
                        f"QPushButton:hover{{background:{survol};}}")

    def _deselectionner_sep(self):
        """[AGENDA-SEPARATEURS] une ligne choisie : plus de séparateur sélectionné."""
        if self._sep_sel is not None:
            self._sep_sel = None
            for w in list(self._seps_widgets.values()):
                try:
                    w.choisie = False
                    w.update()
                except RuntimeError:
                    pass
            self._maj_boutons_seps()

    def _choisir_tache(self, tid):
        self._tache_sel = tid if tid in self._boutons_taches else None
        if self._tache_sel is not None:
            self._deselectionner_sep()
        for i, (b, passee) in self._boutons_taches.items():
            self._style_tache(b, passee, i == self._tache_sel, self._couleurs_taches.get(i))
        for b in (self._b_modif, self._b_supp):
            if b is not None:
                b.setEnabled(self._tache_sel is not None)

    def _clic_tache(self, tid, d_iso):
        self._choisir_tache(tid)
        # [AGENDA-TACHES-DOUBLE-CLIC] la liste reste en place (seul le jour change) : refaite
        # au 1er clic, le 2e tombait sur un bouton disparu
        self._garder_liste = True
        try:
            self.f.selectionner(d_iso, None, naviguer=True)
        finally:
            self._garder_liste = False
        # la navigation peut refaire la liste et déplacer le clavier :
        # on le rend à la tâche choisie pour que Suppr marche aussitôt
        QTimer.singleShot(0, self._focus_tache_sel)

    def _ouvrir_tache(self, tid):
        self._choisir_tache(tid)
        self._modifier_tache_sel()

    def _focus_tache_sel(self):
        try:
            b = self._boutons_taches.get(self._tache_sel, (None,))[0]
            if b is not None:
                b.setFocus()
        except RuntimeError:
            pass

    def _menu_tache(self, tid, b, pos):
        self._choisir_tache(tid)
        m = QMenu(self)
        m.setStyleSheet("QMenu{background:#2a2a2a;color:white;border:1px solid #5a5a5a;"
                        "font-family:Verdana;font-size:11px;}"
                        "QMenu::item{padding:6px 20px;}QMenu::item:selected{background:#A52A2A;}")
        a_mod = m.addAction(_T('Modifier la tâche…'))
        # [AGENDA-TACHES-CATEGORIES] 15/12 (demandé) : catégorie au clic droit
        courrier = getattr(self.f, "_parent_courrier", None)
        cats = {}
        liste_cats = lire_categories_taches(self.f.dossier_app)
        if liste_cats and hasattr(courrier, "definir_categorie_tache"):
            sm = m.addMenu(_T('Catégorie'))
            sm.setStyleSheet(m.styleSheet())
            cats[sm.addAction(_pastille(None), _T('Aucune'))] = None
            for e in liste_cats:
                cats[sm.addAction(_pastille(e["bg"]), e.get("nom") or e["bg"])] = e["id"]
        a_sup = m.addAction(_T('Supprimer la tâche'))
        choix = m.exec(b.mapToGlobal(pos))
        if choix in cats:
            courrier.definir_categorie_tache(tid, cats[choix])
            self._apres_taches()
            return
        if choix is a_mod:
            self._modifier_tache_sel()
        elif choix is a_sup:
            self._supprimer_tache_sel()

    def _apres_taches(self):
        """[AGENDA-TACHES-CATEGORIES] liste de gauche et fiche du jour relues."""
        self.f.rafraichir(ligne_id=self.f.sel_id, d_iso=self.f.sel_date or self.f.cur.isoformat())

    def _modifier_tache_sel(self):
        courrier = getattr(self.f, "_parent_courrier", None)
        if self._tache_sel is None or courrier is None or not hasattr(courrier, "ouvrir_taches"):
            return
        if not hasattr(courrier, "supprimer_tache"):   # COURRIER pas encore relancé
            courrier.ouvrir_taches(apres=self._apres_taches)
            return
        courrier.ouvrir_taches(apres=self._apres_taches, id_modifier=self._tache_sel)

    def _supprimer_tache_sel(self):
        courrier = getattr(self.f, "_parent_courrier", None)
        tid = self._tache_sel
        if tid is None or courrier is None or not hasattr(courrier, "supprimer_tache"):
            return
        b = self._boutons_taches.get(tid, (None,))[0]
        libelle = (b.property("bulle_brute") or "") if b is not None else ""
        if QMessageBox.question(self.f, _T('SUPPRIMER'), _TF('Supprimer cette tâche ?\n\n{0}', (libelle))) \
                != QMessageBox.StandardButton.Yes:
            return
        courrier.supprimer_tache(tid)
        self._tache_sel = None
        self.f.rafraichir(ligne_id=self.f.sel_id,   # rappels redessinés dans les vues
                          d_iso=self.f.sel_date or self.f.cur.isoformat())
        self.maj()

    @_maj_d_un_coup("zone")
    def maj(self):
        sel = date.fromisoformat(self.f.sel_date) if self.f.sel_date else None
        self.cal.afficher(self.f.cur, sel)
        if getattr(self, "_garder_liste", False):
            return
        _vider_layout(self.zone)
        self._seps_widgets = {}           # [AGENDA-SEPARATEURS] refaits ci-dessous
        # [AGENDA-TACHES] 11/12/2026 (demandé) : l'ancien TODO de COURRIER,
        # rebaptisé TÂCHES, est branché ici. NOUVELLE TÂCHE ouvre sa fenêtre
        # (DialogueAgenda de courrier.py, inchangé) ; à sa fermeture la liste
        # ci-dessous est relue.
        # 11/12 (demandé) : même lettrage que la date du jour (lbl_periode, [AGENDA-TITRE-OR])
        # [AGENDA-NOTES] 13/12 (demandé) : le titre TÂCHES devient deux boutons,
        # TÂCHES et NOTES, qui choisissent ce que montre la colonne.
        # [MODE-AGENDA] 17/12 (demandé) : onglets cachés par le MODE de COURRIER
        visibles = [c for c in ("taches", "notes") if c not in getattr(self, "onglets_caches", set())]
        if not visibles:
            self._boutons_taches = {}
            self._b_modif = self._b_supp = None
            return
        if self._onglet not in visibles:
            self._onglet = visibles[0]
        self._ajouter_onglets()
        if self._onglet == "notes":
            self._boutons_taches = {}
            self._b_modif = self._b_supp = None
            self._maj_notes()
            return
        courrier = getattr(self.f, "_parent_courrier", None)
        self._boutons_taches = {}
        self._b_modif = self._b_supp = None
        if courrier is not None and hasattr(courrier, "ouvrir_taches"):
            # [AGENDA-TACHES-SUPPR] 11/12/2026 (demandé) : la ligne est divisée
            # en 3 boutons ; MODIFIER et SUPPRIMER agissent sur la tâche
            # sélectionnée (grisés tant qu'aucune ne l'est).
            # [BARRE-CODES-COURRIER] 18/12 (demandé) : codes de la barre du compte de COURRIER
            self._b_modif, self._b_supp = self._barre_actions(
                "taches", lambda: courrier.ouvrir_taches(apres=self._apres_taches),
                self._modifier_tache_sel, self._supprimer_tache_sel)[:2]
        maintenant = datetime.now()
        # 11/12/2026 (demandé) : toutes les tâches, anciennes comprises, dans
        # l'ordre de la fenêtre TÂCHES ; les passées en grisé (bord marron).
        toutes = lire_taches_avec_id(self.f.dossier_app)
        self._couleurs_taches = couleurs_des_taches(self.f.dossier_app)
        if not toutes:
            vide = QLabel(_T('Aucune tâche'))
            vide.setStyleSheet("color:#888;")
            self.zone.addWidget(vide)
        places = self._places_seps("taches")         # [AGENDA-SEPARATEURS]
        for n, (dt, texte, per, tid, rappel) in enumerate(toutes):
            passee = dt < maintenant
            for sid in places.get(n, []):
                self._ajouter_barre("taches", sid)
            court = texte if len(texte) <= 30 else texte[:29] + "…"
            jour = f"{dt:%d/%m}" if dt.year == maintenant.year else f"{dt:%d/%m/%y}"
            b = BoutonTache((rappel if rappel and not passee else "") + f"{jour} {court}")     # [AGENDA-CLOCHE]
            b.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
            bulle = (f"{dt:%d/%m/%Y %H:%M} · {texte}" + (_T(' · tous les ans') if per == "an" else "")
                     + (_T(' · passée') if passee else ""))
            b.setToolTip(sans_html(bulle))
            b.setProperty("bulle_brute", bulle)      # relue par _supprimer_tache_sel
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            if tid:
                self._boutons_taches[tid] = (b, passee)
                b.clicked.connect(lambda _=False, i=tid, d=dt.date().isoformat(): self._clic_tache(i, d))
                # [AGENDA-TACHES-DOUBLE-CLIC] 16/12 (demandé) : ouvre la tâche, comme les notes ;
                # différé : le 1er clic a pu refaire la liste (donc ce bouton)
                b.double_clic.connect(lambda i=tid: QTimer.singleShot(0, lambda: self._ouvrir_tache(i)))
                b.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
                b.customContextMenuRequested.connect(
                    lambda pos, i=tid, bb=b: self._menu_tache(i, bb, pos))
            else:
                b.clicked.connect(lambda _=False, d=dt.date().isoformat(): self.f.selectionner(d, None, naviguer=True))
            self._style_tache(b, passee, False, self._couleurs_taches.get(tid))
            self.zone.addWidget(b)
        for sid in places.get(len(toutes), []):
            self._ajouter_barre("taches", sid)
        # garde la sélection d'une relecture à l'autre (si la tâche existe encore)
        self._choisir_tache(self._tache_sel)
        self._maj_boutons_seps()
        # [AGENDA-SANS-ABONNEMENTS] 13/12/2026 (demandé) : section ABONNEMENTS
        # retirée. Par sécurité, COURRIER et l'agenda ne communiquent qu'avec
        # COURRIER ADRIEN ANDROID : aucun abonnement (.ics, webcal…) à un agenda extérieur.

    # ── [AGENDA-SEPARATEURS] 17/12/2026 (demandé) : le séparateur de l'arbo des dossiers
    # (inserer_separateur de courrier.py), dans les listes TÂCHES et NOTES. Création : ▮
    # devant la ligne sélectionnée ; suppression : clic droit sur la barre ; déplacement :
    # glisser (pas de ▲ ▼, comme dans l'arbo). Barre deux fois plus épaisse
    # que dans l'arbo (10 px au lieu de 5). Rangés à part (separateurs_taches.json,
    # separateurs_notes.json) : tâches et notes du téléphone ne sont pas touchées.
    # Chaque séparateur = {"id", "avant": id de la ligne qu'il précède (None = en bas),
    # "cle": date de cette tâche} ; tâche disparue → place gardée par la date.
    def _ordre_lignes(self, genre):
        """(ids des lignes dans l'ordre affiché, clés de date ou None)."""
        if genre == "taches":
            toutes = lire_taches_avec_id(self.f.dossier_app)
            return ([t[3] or f"#{n}" for n, t in enumerate(toutes)],
                    [t[0].isoformat() for t in toutes])
        import notes_ag
        return [n["id"] for n in notes_ag.lire_notes(self.f.dossier_app)], None

    def _places_seps(self, genre):
        """{rang de la ligne qu'il précède (len = en bas) : [ids des séparateurs]}."""
        ids, cles = self._ordre_lignes(genre)
        places = {}
        for s in lire_separateurs(self.f.dossier_app, genre):
            places.setdefault(self._rang_sep(s, ids, cles), []).append(s["id"])
        return places

    @staticmethod
    def _rang_sep(s, ids, cles):
        if s.get("avant") in ids:
            return ids.index(s["avant"])
        if cles and s.get("cle"):
            return next((k for k, c in enumerate(cles) if c >= s["cle"]), len(ids))
        return len(ids)

    @staticmethod
    def _ancrer_sep(s, rang, ids, cles):
        s["avant"] = ids[rang] if rang < len(ids) else None
        s["cle"] = cles[rang] if cles and rang < len(ids) else None

    def _boutons_seps(self, ligne, genre):
        """▮ au bout de la ligne (17/12, demandé : pas de ▲ ▼, comme dans l'arbo ;
        le séparateur se déplace en le glissant)."""
        style = ("QPushButton{background-color:#A52A2A;color:white;border:none;"
                 "border-bottom:3px solid #6b1a1a;padding:0px;font-family:Verdana;"
                 "font-size:%dpx;font-weight:bold;}"
                 "QPushButton:hover{background-color:#DAA520;color:black;}"
                 "QPushButton:disabled{background-color:#CD853F;color:#eee;}")
        elements = [("▮", 13, _T('Insérer une ligne de séparation avant la ligne sélectionnée'),
                     lambda: self._inserer_sep(genre))]
        for texte, taille, bulle, slot in elements:
            b = QPushButton(texte)
            b.setStyleSheet(style % taille)
            b.setFixedWidth(22)
            b.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Preferred)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            b.setToolTip(bulle)
            b.clicked.connect(slot)
            ligne.addWidget(b, 0)

    def _maj_boutons_seps(self):
        if self._sep_sel not in self._seps_widgets:      # retiré, ou autre onglet
            self._sep_sel = None

    def _ajouter_barre(self, genre, sid):
        w = BarreSeparateur()
        w.choisie = sid == self._sep_sel
        w.clic.connect(lambda s=sid: self._choisir_sep(s))
        w.menu.connect(lambda pg, s=sid, g=genre: self._menu_sep(g, s, pg))
        w.glisse_deplace.connect(lambda pg, s=sid, g=genre: self._glisse_sep(g, s, pg))
        w.glisse_fini.connect(lambda pg, s=sid, g=genre: self._glisse_sep(g, s, pg, fini=True))
        self._seps_widgets[sid] = w
        self.zone.addWidget(w)

    def _choisir_sep(self, sid):
        """Séparateur sélectionné (fond blé) ; la tâche ou la note ne l'est plus."""
        self._sep_sel = sid if sid in self._seps_widgets else None
        for i, w in list(self._seps_widgets.items()):
            try:
                w.choisie = i == self._sep_sel
                w.update()
            except RuntimeError:
                pass
        if self._sep_sel is not None:
            if self._onglet == "notes":
                self._choisir_note(None)
            else:
                self._choisir_tache(None)
        self._maj_boutons_seps()

    def _inserer_sep(self, genre):
        import uuid
        ids, cles = self._ordre_lignes(genre)
        seps = lire_separateurs(self.f.dossier_app, genre)
        nouveau = {"id": uuid.uuid4().hex[:8]}
        ref = next((s for s in seps if s["id"] == self._sep_sel), None)
        if ref is not None:        # séparateur sélectionné : le nouveau se met juste avant lui
            nouveau["avant"], nouveau["cle"] = ref.get("avant"), ref.get("cle")
            seps.insert(seps.index(ref), nouveau)
        else:
            sel = self._tache_sel if genre == "taches" else self._note_sel
            if not sel or sel not in ids:
                quoi = _T('la tâche') if genre == "taches" else _T('la note')
                QMessageBox.information(self.f, _T('Insérer un séparateur'),
                                        _TF("Sélectionnez d'abord {0} devant laquelle insérer le séparateur.", (quoi)))
                return
            self._ancrer_sep(nouveau, ids.index(sel), ids, cles)
            seps.append(nouveau)
        ecrire_separateurs(self.f.dossier_app, genre, seps)
        QTimer.singleShot(0, self.maj)      # différé : le bouton cliqué est refait

    def _deplacer_sep(self, genre, sens, rang=None):
        """D'un cran (sens) ou à un rang précis (glisser) parmi les lignes."""
        ids, cles = self._ordre_lignes(genre)
        seps = lire_separateurs(self.f.dossier_app, genre)
        s = next((x for x in seps if x["id"] == self._sep_sel), None)
        if s is None:
            return
        if rang is None:
            rang = self._rang_sep(s, ids, cles) + sens
        if not 0 <= rang <= len(ids):
            return
        self._ancrer_sep(s, rang, ids, cles)
        ecrire_separateurs(self.f.dossier_app, genre, seps)
        self.maj()
        w = self._seps_widgets.get(self._sep_sel)
        if w is not None:
            QTimer.singleShot(0, lambda: self.ensureWidgetVisible(w, 0, 30))

    def _menu_sep(self, genre, sid, pos_globale):
        self._choisir_sep(sid)
        m = QMenu(self)
        m.setStyleSheet("QMenu{background:#2a2a2a;color:white;border:1px solid #5a5a5a;"
                        "font-family:Verdana;font-size:11px;}"
                        "QMenu::item{padding:6px 20px;}QMenu::item:selected{background:#A52A2A;}")
        action = m.addAction(_T('Supprimer ce séparateur'))
        if m.exec(pos_globale) == action:
            ecrire_separateurs(self.f.dossier_app, genre,
                               [s for s in lire_separateurs(self.f.dossier_app, genre) if s["id"] != sid])
            self._sep_sel = None
            QTimer.singleShot(0, self.maj)

    def _boutons_lignes(self, genre):
        if genre == "taches":
            return {i: b for i, (b, _p) in self._boutons_taches.items()}
        return dict(self._boutons_notes)

    def _glisse_sep(self, genre, sid, pos_globale, fini=False):
        """Comme _glisse_note : trait blanc sur la ligne visée, posé au lâcher."""
        boutons = self._boutons_lignes(genre)
        cible, dessous = None, False
        for i, b in boutons.items():
            p = b.mapFromGlobal(pos_globale)
            if b.rect().contains(p):
                cible, dessous = i, p.y() > b.height() / 2
                break
        if fini:
            self._cible_glisse = None
            if cible:
                ids, _cles = self._ordre_lignes(genre)
                if cible in ids:
                    self._sep_sel = sid
                    self._deplacer_sep(genre, 0, rang=ids.index(cible) + (1 if dessous else 0))
                    return
            self._choisir_sep(sid)
            return
        vp = self.viewport()
        y = vp.mapFromGlobal(pos_globale).y()
        sb = self.verticalScrollBar()
        if y < 25:
            sb.setValue(sb.value() - 12)
        elif y > vp.height() - 25:
            sb.setValue(sb.value() + 12)
        if (cible, dessous) == self._cible_glisse:
            return
        self._cible_glisse = (cible, dessous)
        self._choisir_sep(sid)
        if cible:
            b = boutons[cible]
            b.setStyleSheet(b.styleSheet() + f"QPushButton{{border-{'bottom' if dessous else 'top'}:2px solid white;}}")

    def _rangs_seps(self, genre):
        """Place de chaque séparateur, à reposer après un déplacement de note : comme
        dans l'arbo, le séparateur reste où il est quand une ligne bouge autour."""
        ids, cles = self._ordre_lignes(genre)
        return {s["id"]: self._rang_sep(s, ids, cles) for s in lire_separateurs(self.f.dossier_app, genre)}

    def _reposer_seps(self, genre, rangs):
        if not rangs:
            return
        ids, cles = self._ordre_lignes(genre)
        seps = lire_separateurs(self.f.dossier_app, genre)
        for s in seps:
            if s["id"] in rangs:
                self._ancrer_sep(s, min(rangs[s["id"]], len(ids)), ids, cles)
        ecrire_separateurs(self.f.dossier_app, genre, seps)

    def _reancrer_seps_note(self, nid):
        """Note supprimée ici : ses séparateurs passent devant la note suivante."""
        ids, _c = self._ordre_lignes("notes")
        if nid not in ids:
            return
        k = ids.index(nid)
        suivante = ids[k + 1] if k + 1 < len(ids) else None
        seps = lire_separateurs(self.f.dossier_app, "notes")
        if any(s.get("avant") == nid for s in seps):
            for s in seps:
                if s.get("avant") == nid:
                    s["avant"] = suivante
            ecrire_separateurs(self.f.dossier_app, "notes", seps)

    # ── [AGENDA-NOTES] 13/12 (demandé) : boutons TÂCHES / NOTES et liste des notes ──
    def _ajouter_onglets(self):
        ligne = QHBoxLayout()
        ligne.setSpacing(8)          # [ONGLETS-BOUTONS] 18/12 : deux boutons bien séparés
        ligne.setContentsMargins(0, 10, 0, 6)
        for cle, nom, bulle in (("taches", _T('TÂCHES'), _T('Rappels programmés (fenêtre TÂCHES de COURRIER)')),
                                ("notes", "NOTES", _T('Bloc-notes : notes libres, avec ou sans rappel'))):
            if cle in getattr(self, "onglets_caches", set()):     # [MODE-AGENDA]
                continue
            b = _BoutonOnglet(nom)
            b.setToolTip(bulle + _T('\nDouble-clic : RÉGLAGES ') + nom)
            b.double_clic.connect(lambda c=cle: self._ouvrir_reglages(c))   # [REGLAGES-TACHES-NOTES]
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            b.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
            # [ONGLETS-BOUTONS] 18/12 (demandé) : deux vrais boutons, en volume comme les
            # autres ; celui affiché en or (allumé), l'autre rouge (or au survol)
            actif = cle == self._onglet
            fond, texte, ombre = (OR, "black", "#8B6914") if actif else ("#A52A2A", "white", "#6b1a1a")
            b.setStyleSheet(
                f"QPushButton{{background-color:{fond};color:{texte};font-family:Verdana;font-weight:bold;"
                "font-size:15px;letter-spacing:2px;padding:6px 0 5px 0;border:none;"
                f"border-bottom:3px solid {ombre};border-right:2px solid {ombre};}}"
                f"QPushButton:hover{{background-color:{OR};color:black;}}")
            b.clicked.connect(lambda _=False, c=cle: self._changer_onglet(c))
            ligne.addWidget(b, 1)
        self.zone.addLayout(ligne)

    def _changer_onglet(self, cle):
        if cle != self._onglet:
            self._onglet = cle
            self._sep_sel = None          # [AGENDA-SEPARATEURS]
            self.maj()

    def _suppr_clavier(self):
        if self._onglet == "notes":
            self._supprimer_note_sel()
        else:
            self._supprimer_tache_sel()

    def _maj_notes(self):
        import notes_ag
        # [BARRE-CODES-COURRIER] 18/12 (demandé) : codes de la barre du compte de COURRIER ;
        # ▲ ▼ = note sélectionnée (on peut aussi la glisser à sa place) [AGENDA-NOTES-TRI]
        (self._b_modif_note, self._b_supp_note, self._b_monter_note,
         self._b_descendre_note) = self._barre_actions(
            "notes", lambda: self._ouvrir_note(None), lambda: self._ouvrir_note(self._note_sel),
            self._supprimer_note_sel, lambda: self._deplacer_note_sel(-1), lambda: self._deplacer_note_sel(1))
        self._boutons_notes = {}
        self._cible_glisse = None
        notes = notes_ag.lire_notes(self.f.dossier_app)
        cats = lire_categories_notes(self.f.dossier_app)      # [AGENDA-NOTES-CATEGORIES]
        self._couleurs_notes = {n["id"]: couleur_de_tache(n, cats) for n in notes}
        if not notes:
            vide = QLabel(_T('Aucune note'))
            vide.setStyleSheet("color:#888;")
            self.zone.addWidget(vide)
        places = self._places_seps("notes")          # [AGENDA-SEPARATEURS]
        for rang, n in enumerate(notes):
            for sid in places.get(rang, []):
                self._ajouter_barre("notes", sid)
            nid = n["id"]
            titre = notes_ag.titre_affiche(n)
            court = titre if len(titre) <= 34 else titre[:33] + "…"
            # [AGENDA-NOTES-RAPPELS] 15/12 (demandé) : 🔔 = rappel à venir
            rappel = notes_ag.texte_rappel(n)
            b = BoutonNote((cloche_du_son(n.get("son")) if rappel and not n.get("declenche") else "") + court)
            b.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
            extrait = (n.get("texte") or "").strip()
            if len(extrait) > 400:
                extrait = extrait[:400] + "…"
            b.setToolTip(sans_html(titre + (_TF('\nRappel : {0}', (rappel)) if rappel else "") + ("\n\n" + extrait if extrait and extrait != titre else "")))
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(lambda _=False, i=nid, bb=b: (self._choisir_note(i), bb.setFocus()))
            b.double_clic.connect(lambda i=nid: self._ouvrir_note(i))
            b.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
            b.customContextMenuRequested.connect(lambda pos, i=nid, bb=b: self._menu_note(i, bb, pos))
            b.glisse_deplace.connect(lambda pg, i=nid: self._glisse_note(i, pg))
            b.glisse_fini.connect(lambda pg, i=nid: self._glisse_note(i, pg, fini=True))
            self._boutons_notes[nid] = b
            self.zone.addWidget(b)
        for sid in places.get(len(notes), []):
            self._ajouter_barre("notes", sid)
        self._choisir_note(self._note_sel)
        self._maj_boutons_seps()

    def _choisir_note(self, nid):
        self._note_sel = nid if nid in self._boutons_notes else None
        if self._note_sel is not None:
            self._deselectionner_sep()       # [AGENDA-SEPARATEURS]
        for i, b in self._boutons_notes.items():
            # notes : toujours le style d'une tâche à venir (bord or, gras)
            self._style_tache(b, False, i == self._note_sel, self._couleurs_notes.get(i))
        for b in (self._b_modif_note, self._b_supp_note, self._b_monter_note, self._b_descendre_note):
            if b is not None:
                b.setEnabled(self._note_sel is not None)

    # ── [AGENDA-NOTES-TRI] A→Z, ▲ ▼, glisser-déposer ──
    def _trier_notes_alpha(self, parent=None):
        import notes_ag
        if QMessageBox.question(parent or self.f, "A → Z",
                                _T("Trier toutes les notes par ordre alphabétique ?\n\nL'ordre actuel sera remplacé."
)) != QMessageBox.StandardButton.Yes:
            return
        rangs = self._rangs_seps("notes")            # [AGENDA-SEPARATEURS]
        notes_ag.trier_alpha(self.f.dossier_app)
        self._reposer_seps("notes", rangs)
        self.maj()
        self._relire_fenetre_notes()

    def _deplacer_note_sel(self, sens):
        import notes_ag
        rangs = self._rangs_seps("notes")
        if self._note_sel and notes_ag.deplacer_note(self.f.dossier_app, self._note_sel, sens):
            self._reposer_seps("notes", rangs)
            self.maj()
            self._montrer_note_sel()
            self._relire_fenetre_notes()

    def _montrer_note_sel(self):
        b = self._boutons_notes.get(self._note_sel)
        if b is not None:
            self.ensureWidgetVisible(b, 0, 30)
            b.setFocus()

    def _bouton_note_sous(self, pos_globale):
        """(id, dessous) de la note sous le pointeur, ou (None, False)."""
        for i, b in self._boutons_notes.items():
            p = b.mapFromGlobal(pos_globale)
            if b.rect().contains(p):
                return i, p.y() > b.height() / 2
        return None, False

    def _glisse_note(self, nid, pos_globale, fini=False):
        import notes_ag
        cible, dessous = self._bouton_note_sous(pos_globale)
        if fini:
            self._cible_glisse = None
            if cible and cible != nid:
                self._note_sel = nid
                rangs = self._rangs_seps("notes")        # [AGENDA-SEPARATEURS]
                notes_ag.placer_note(self.f.dossier_app, nid, cible, dessous)
                self._reposer_seps("notes", rangs)
                self.maj()
                QTimer.singleShot(0, self._montrer_note_sel)
                self._relire_fenetre_notes()
            else:
                self._choisir_note(self._note_sel)
            return
        # défilement automatique près des bords de la colonne
        vp = self.viewport()
        y = vp.mapFromGlobal(pos_globale).y()
        sb = self.verticalScrollBar()
        if y < 25:
            sb.setValue(sb.value() - 12)
        elif y > vp.height() - 25:
            sb.setValue(sb.value() + 12)
        if (cible, dessous) == self._cible_glisse:
            return
        self._cible_glisse = (cible, dessous)
        self._choisir_note(nid)
        if cible and cible != nid:      # trait blanc là où la note va se poser
            b = self._boutons_notes[cible]
            cote = "bottom" if dessous else "top"
            b.setStyleSheet(b.styleSheet() + f"QPushButton{{border-{cote}:2px solid white;}}")

    def _menu_note(self, nid, b, pos):
        self._choisir_note(nid)
        m = QMenu(self)
        m.setStyleSheet("QMenu{background:#2a2a2a;color:white;border:1px solid #5a5a5a;"
                        "font-family:Verdana;font-size:11px;}"
                        "QMenu::item{padding:6px 20px;}QMenu::item:selected{background:#A52A2A;}")
        a_mod = m.addAction(_T('Modifier la note…'))
        # [AGENDA-NOTES-CATEGORIES] 15/12 (demandé) : catégorie au clic droit, comme les tâches
        cats = {}
        liste_cats = lire_categories_notes(self.f.dossier_app)
        if liste_cats:
            sm = m.addMenu(_T('Catégorie'))
            sm.setStyleSheet(m.styleSheet())
            cats[sm.addAction(_pastille(None), _T('Aucune'))] = None
            for e in liste_cats:
                cats[sm.addAction(_pastille(e["bg"]), e.get("nom") or e["bg"])] = e["id"]
        a_sup = m.addAction(_T('Supprimer la note'))
        choix = m.exec(b.mapToGlobal(pos))
        if choix in cats:
            import notes_ag
            notes_ag.definir_categorie_note(self.f.dossier_app, nid, cats[choix])
            self.maj()
            self._relire_fenetre_notes()
            return
        if choix is a_mod:
            self._ouvrir_note(nid)
        elif choix is a_sup:
            self._supprimer_note_sel()

    def _ouvrir_note(self, nid):
        import notes_ag
        note = notes_ag.note_par_id(self.f.dossier_app, nid) if nid else None
        if nid and note is None:
            self.maj()           # supprimée entre-temps
            return
        # [AGENDA-NOTES-CATEGORIES] 15/12 (demandé) : fenêtre NOTES sur le modèle de TÂCHES,
        # une seule à la fois (gardée par COURRIER : elle survit à la fermeture de l'agenda)
        courrier = getattr(self.f, "_parent_courrier", None)
        dlg = self._fenetre_notes()
        if dlg is None:
            dlg = notes_ag.FenetreNotes(self.f.dossier_app, self.f.style_bouton, self.f.style_jaune,
                                        self.f.style_scrollbar, courrier=courrier)
            (courrier if courrier is not None else self)._fenetre_notes_ag = dlg
            dlg.show()
            if hasattr(courrier, "_conserver_fenetre_secondaire"):
                courrier._conserver_fenetre_secondaire(dlg)
        else:
            if dlg.isMinimized():
                dlg.showNormal()
            dlg.raise_()
            dlg.activateWindow()
        dlg.apres = self._apres_notes
        dlg.ouvrir_note(nid)

    def _fenetre_notes(self):
        """La fenêtre NOTES si elle est ouverte, sinon None."""
        courrier = getattr(self.f, "_parent_courrier", None)
        dlg = getattr(courrier if courrier is not None else self, "_fenetre_notes_ag", None)
        try:
            return dlg if dlg is not None and dlg.isVisible() else None
        except RuntimeError:     # détruite côté Qt
            return None

    def _apres_notes(self, nid=None):
        """Appelé par la fenêtre NOTES après chaque changement."""
        if nid:
            self._note_sel = nid
        if self._onglet == "notes":
            self.maj()

    def _relire_fenetre_notes(self):
        dlg = self._fenetre_notes()
        if dlg is not None:
            dlg.relire()

    def _supprimer_note_sel(self):
        import notes_ag
        nid = self._note_sel
        if nid is None:
            return
        n = notes_ag.note_par_id(self.f.dossier_app, nid)
        titre = notes_ag.titre_affiche(n) if n else ""
        if QMessageBox.question(self.f, _T('SUPPRIMER'), _TF('Supprimer cette note ?\n\n{0}', (titre))) \
                != QMessageBox.StandardButton.Yes:
            return
        self._reancrer_seps_note(nid)        # [AGENDA-SEPARATEURS]
        notes_ag.supprimer_note(self.f.dossier_app, nid)
        self._note_sel = None
        self.maj()
        self._relire_fenetre_notes()


class BarreSeparateur(QWidget):
    """[AGENDA-SEPARATEURS] 17/12/2026 (demandé) : la ligne rouge de l'arbo des
    dossiers (#c0392b, 22 px de haut), barre deux fois plus épaisse (10 px).
    Clic = sélection (fond blé), clic droit = menu, glisser = déplacer
    (comme BoutonNote : la souris reste à la barre, le panneau suit)."""
    clic = Signal()
    menu = Signal(QPoint)
    glisse_deplace = Signal(QPoint)
    glisse_fini = Signal(QPoint)

    def __init__(self):
        super().__init__()
        self.choisie = False
        self._depart = None
        self._glisse = False
        self.setFixedHeight(22)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setToolTip(_T('Séparateur : glisser pour le déplacer, clic droit pour le supprimer'))
        self.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.customContextMenuRequested.connect(lambda pos: self.menu.emit(self.mapToGlobal(pos)))

    def paintEvent(self, e):
        p = QPainter(self)
        if self.choisie:
            p.fillRect(self.rect(), QColor("#F5DEB3"))      # blé = sélectionné
        p.fillRect(self.rect().adjusted(4, 6, -4, -6), QColor("#c0392b"))
        p.end()

    def mousePressEvent(self, e):
        if e.button() == Qt.MouseButton.LeftButton:
            self._depart = e.position().toPoint()
            self._glisse = False
        e.accept()

    def mouseMoveEvent(self, e):
        if self._depart is not None and e.buttons() & Qt.MouseButton.LeftButton:
            if not self._glisse and (e.position().toPoint() - self._depart).manhattanLength() \
                    >= QApplication.startDragDistance():
                self._glisse = True
                self.setCursor(Qt.CursorShape.ClosedHandCursor)
            if self._glisse:
                self.glisse_deplace.emit(e.globalPosition().toPoint())

    def mouseReleaseEvent(self, e):
        if e.button() != Qt.MouseButton.LeftButton:
            return
        glisse, self._glisse, self._depart = self._glisse, False, None
        if glisse:
            self.setCursor(Qt.CursorShape.PointingHandCursor)
            self.glisse_fini.emit(e.globalPosition().toPoint())
        else:
            self.clic.emit()


class BoutonTache(QPushButton):
    """[AGENDA-TACHES-DOUBLE-CLIC] ligne de la liste des tâches : le double-clic ouvre la tâche."""
    double_clic = Signal()

    def mouseDoubleClickEvent(self, e):
        if e.button() == Qt.MouseButton.LeftButton:
            self.double_clic.emit()


class BoutonNote(QPushButton):
    """[AGENDA-NOTES] ligne de la liste des notes : le double-clic ouvre la note.
    [AGENDA-NOTES-TRI] 14/12 : on la glisse sur une autre pour la déplacer
    (pas de QDrag : la souris reste au bouton, le panneau suit la position)."""
    double_clic = Signal()
    glisse_deplace = Signal(QPoint)
    glisse_fini = Signal(QPoint)

    def __init__(self, texte):
        super().__init__(texte)
        self._depart = None
        self._glisse = False

    def mouseDoubleClickEvent(self, e):
        self.double_clic.emit()

    def mousePressEvent(self, e):
        if e.button() == Qt.MouseButton.LeftButton:
            self._depart = e.position().toPoint()
            self._glisse = False
        super().mousePressEvent(e)

    def mouseMoveEvent(self, e):
        if self._depart is not None and e.buttons() & Qt.MouseButton.LeftButton:
            if not self._glisse and (e.position().toPoint() - self._depart).manhattanLength() \
                    >= QApplication.startDragDistance():
                self._glisse = True
                self.setDown(False)
                self.setCursor(Qt.CursorShape.ClosedHandCursor)
            if self._glisse:
                self.glisse_deplace.emit(e.globalPosition().toPoint())
                return
        super().mouseMoveEvent(e)

    def mouseReleaseEvent(self, e):
        if self._glisse and e.button() == Qt.MouseButton.LeftButton:
            self._glisse = False
            self._depart = None
            self.setCursor(Qt.CursorShape.PointingHandCursor)
            self.setDown(False)
            self.glisse_fini.emit(e.globalPosition().toPoint())   # pas de clic
            return
        self._depart = None
        super().mouseReleaseEvent(e)


# ── [AGENDA-NUANCIERS] 10/12 : FOND et TEXTE copiés de TABLEUR ──
# Palette d'Excel 2003 (5 rangées de 8, dans l'ordre de son nuancier).
COULEURS_2003 = [
    (_T('Noir'), "#000000"), (_T('Brun'), "#993300"), (_T('Vert olive'), "#333300"), (_T('Vert foncé'), "#003300"),
    (_T('Bleu-vert foncé'), "#003366"), (_T('Bleu foncé'), "#000080"), ("Indigo", "#333399"), (_T('Gris 80 %'), "#333333"),
    (_T('Rouge foncé'), "#800000"), ("Orange", "#FF6600"), (_T('Jaune foncé'), "#808000"), (_T('Vert'), "#008000"),
    (_T('Bleu-vert'), "#008080"), (_T('Bleu'), "#0000FF"), (_T('Bleu-gris'), "#666699"), (_T('Gris 50 %'), "#808080"),
    (_T('Rouge'), "#FF0000"), (_T('Orange clair'), "#FF9900"), (_T('Citron vert'), "#99CC00"), (_T("Vert d'eau"), "#339966"),
    ("Aqua", "#33CCCC"), (_T('Bleu clair'), "#3366FF"), ("Violet", "#800080"), (_T('Gris 40 %'), "#969696"),
    (_T('Rose'), "#FF00FF"), (_T('Or', 'Gold'), "#FFCC00"), (_T('Jaune'), "#FFFF00"), (_T('Vert vif'), "#00FF00"),
    ("Turquoise", "#00FFFF"), (_T('Bleu ciel'), "#00CCFF"), (_T('Prune'), "#993366"), (_T('Gris 25 %'), "#C0C0C0"),
    (_T('Rose clair'), "#FF99CC"), (_T('Brun clair'), "#FFCC99"), (_T('Jaune clair'), "#FFFF99"), (_T('Vert clair'), "#CCFFCC"),
    (_T('Turquoise clair'), "#CCFFFF"), (_T('Bleu pâle'), "#99CCFF"), (_T('Lavande'), "#CC99FF"), (_T('Blanc'), "#FFFFFF"),
]


class PanneauPalette(QWidget):
    """Les 40 couleurs d'Excel 2003, plus « aucune » en tête (comme TABLEUR)."""
    choisi = Signal(object)

    def __init__(self, libelle_aucune, style_bouton):
        super().__init__()
        from PySide6.QtWidgets import QGridLayout, QToolButton
        self.setStyleSheet("background-color:#2a2a2a;")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(6, 6, 6, 6)
        lay.setSpacing(6)
        tete = [(libelle_aucune, None)] if isinstance(libelle_aucune, str) else libelle_aucune
        rangee = QHBoxLayout()
        rangee.setSpacing(4)
        for libelle, valeur in tete:
            b = QPushButton(libelle)
            b.setStyleSheet(style_bouton)
            b.clicked.connect(lambda _=False, v=valeur: self.choisi.emit(v))
            rangee.addWidget(b)
        lay.addLayout(rangee)
        grille = QGridLayout()
        grille.setSpacing(3)
        for i, (nom, couleur) in enumerate(COULEURS_2003):
            c = QToolButton()
            c.setFixedSize(18, 18)
            c.setToolTip(nom)
            c.setStyleSheet(f"QToolButton {{ background-color: {couleur}; border: 1px solid #808080; }}"
                            " QToolButton:hover { border: 2px solid black; }")
            c.clicked.connect(lambda _=False, v=couleur: self.choisi.emit(v))
            grille.addWidget(c, i // 8, i % 8)
        lay.addLayout(grille)


STYLE_CHAMP = ("QComboBox, QFontComboBox, QLineEdit { background-color: white; color: black;"
                       " border: 1px solid #888; font-family: Verdana; font-size: 11px; padding: 2px 3px; }"
                       " QComboBox QWidget { background-color: white; color: black; }"
                       " QComboBox QAbstractItemView { background-color: white; color: black; border: 1px solid #888;"
                       " outline: none; selection-background-color: #A52A2A; selection-color: white; }")
TAILLE_XLSX = 8          # points : la taille ordinaire des cases (11 px à l'écran)


def exporter_xlsx(base, chemin):
    """[AGENDA-EXPORT-XLSX] 09/12 : copie en .xlsx, pour Excel ou LibreOffice :
    une feuille par année (« 2026 »), titres sur la ligne 11, pour chaque mois une ligne
    titre (nom du mois en B), les lignes du mois (jour de la semaine en B, numéro en C,
    lignes ajoutées dessous) puis le total en formules =SOMME (calculé à l'ouverture)."""
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    compteurs = compteurs_de(base.donnees)
    cols = [("", 36), ("", 84), ("", 28)] + [("HEURE", 100), (_T('MATIN'), 230), ("LIEU", 128)] \
        + [("HEURE", 100), (_T('APRÈS-MIDI'), 230), ("LIEU", 128)] \
        + [(titre_compteur(base.donnees, e["col"]), 64) for e in compteurs]
    gris = Side(style="thin", color="BDBDBD")
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    wb.properties.title = MARQUE_XLSX
    wb.properties.creator = "COURRIER"

    def fond(x, couleur):
        if couleur:
            x.fill = PatternFill("solid", fgColor=couleur.lstrip("#").upper())

    def en_texte(x):
        # 22/12/2026 (audit de sécurité) : un texte commençant par « = » reste du texte, jamais une formule
        if x.data_type == "f":
            x.data_type = "s"
        return x

    for an in sorted({l["date"][:4] for l in base.lignes}):
        ws = wb.create_sheet(an)
        couleur_jour = (base.donnees.get("annees", {}).get(an) or {}).get("couleur_jour")
        ws.cell(1, 1, f"{MARQUE_XLSX} — {base.nom} {an}").font = Font(name="Verdana", size=12, bold=True)
        for j, (titre, larg) in enumerate(cols, 1):
            x = en_texte(ws.cell(11, j, titre or None))
            x.font = Font(name="Verdana", size=TAILLE_XLSX, bold=True)
            fond(x, "#CCFFFF")
            x.alignment = Alignment(horizontal="center")
            ws.column_dimensions[get_column_letter(j)].width = (larg - 5) / 7
        r = 12
        for m in range(1, 13):
            lm = base.lignes_mois(int(an), m)
            if not lm:
                continue
            for j in range(1, len(cols) + 1):
                fond(ws.cell(r, j), "#A52A2A")
            x = ws.cell(r, 2, MOIS[m - 1])
            x.font = Font(name="Verdana", size=11, bold=True, color="FFFFFF")
            x.alignment = Alignment(horizontal="center")
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=len(cols))
            ws.row_dimensions[r].height = 20
            r += 1
            debut = r
            for l in lm:
                for j, (v, bg, fg, gras, centre) in enumerate(Rangement.ligne_export(l, compteurs, couleur_jour), 1):
                    x = en_texte(ws.cell(r, j, v))
                    sans = est_sans_couleur(bg)      # [SANS-COULEUR] case blanche, texte noir
                    if not sans:
                        fond(x, bg)
                    fg = fg or "#000000"
                    if sans and fg.upper() == "#FFFFFF":
                        fg = "#000000"
                    x.font = Font(name="Verdana", size=TAILLE_XLSX, bold=gras, color=fg.lstrip("#"))
                    if centre:
                        x.alignment = Alignment(horizontal="center", vertical="center")
                    x.border = Border(top=gris, bottom=gris, left=gris, right=gris)
                r += 1
            x = ws.cell(r, 9, f"total {MOIS[m - 1].lower()}")
            x.font = Font(name="Verdana", size=TAILLE_XLSX, bold=True)
            x.alignment = Alignment(horizontal="right")
            for j in range(10, len(cols) + 1):
                lettre = get_column_letter(j)
                x = ws.cell(r, j, f"=SUM({lettre}{debut}:{lettre}{r - 1})")
                x.font = Font(name="Verdana", size=TAILLE_XLSX, bold=True)
                x.alignment = Alignment(horizontal="center")
            for j in range(1, len(cols) + 1):
                fond(ws.cell(r, j), "#E8E8E8")
            r += 1
        ws.freeze_panes = "A12"
    wb.save(chemin)


class _RangeeCategorie(QWidget):
    """[AGENDA-TRI-CATEGORIES] 10/12 : une rangée de la fenêtre CATÉGORIES,
    qu'on saisit par la poignée ou le nom pour la glisser à une autre place
    (trait doré, comme les dossiers et les comptes de COURRIER)."""
    PREFIXE_MIME = "categorie_agenda:"

    def __init__(self, zone, numero):
        super().__init__()
        self.zone = zone
        self.numero = numero
        self._depart = None
        self.au_clic = None      # [CATEGORIES-FLECHES-BAS] clic simple = choisir la rangée

    def mousePressEvent(self, e):
        self._depart = e.position().toPoint() if e.button() == Qt.MouseButton.LeftButton else None
        super().mousePressEvent(e)

    def mouseReleaseEvent(self, e):
        clic = self._depart is not None
        self._depart = None
        super().mouseReleaseEvent(e)
        if clic and self.au_clic:
            self.au_clic(self.numero)

    def mouseMoveEvent(self, e):
        if self._depart is not None and e.buttons() & Qt.MouseButton.LeftButton:
            seuil = max(QApplication.startDragDistance(), 8)
            if (e.position().toPoint() - self._depart).manhattanLength() >= seuil:
                self._depart = None
                self._glisser()
                return
        super().mouseMoveEvent(e)

    def _glisser(self):
        from PySide6.QtCore import QMimeData
        from PySide6.QtGui import QDrag
        mime = QMimeData()
        mime.setText(f"{self.PREFIXE_MIME}{self.numero}")
        drag = QDrag(self)
        drag.setMimeData(mime)
        pix = self.grab()
        pix_t = QPixmap(pix.size())
        pix_t.fill(Qt.GlobalColor.transparent)
        p = QPainter(pix_t)
        p.setOpacity(0.6)
        p.drawPixmap(0, 0, pix)
        p.end()
        drag.setPixmap(pix_t)
        drag.setHotSpot(QPoint(10, pix_t.height() // 2))
        self.zone.glissee = self.numero
        try:
            drag.exec(Qt.DropAction.MoveAction)
        finally:
            self.zone.glissee = -1
            self.zone.cible = None
            self.zone.trait.hide()


class _ZoneCategories(QWidget):
    """[AGENDA-TRI-CATEGORIES] fond des rangées : montre la place d'arrivée
    par un trait doré et, au lâcher, demande le déplacement."""

    def __init__(self, rappel):
        super().__init__()
        self.setObjectName("fond")
        self.setAcceptDrops(True)
        self.rappel = rappel            # rappel(origine, cible)
        self.rangees = []
        self.glissee = -1
        self.cible = None
        self.trait = QFrame(self)
        self.trait.setStyleSheet("background-color:#DAA520;")
        self.trait.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
        self.trait.hide()

    def _est_le_notre(self, e):
        md = e.mimeData()
        return (self.glissee >= 0 and md.hasText()
                and md.text().startswith(_RangeeCategorie.PREFIXE_MIME))

    def _calculer_cible(self, pos):
        if not self.rangees:
            return False
        # défilement automatique près des bords de la zone visible
        # 13/12 : l'ascenseur est celui de toute la fenêtre RÉGLAGES (plus haut)
        defil = self.parentWidget()
        while defil is not None and not isinstance(defil, QScrollArea):
            defil = defil.parentWidget()
        if isinstance(defil, QScrollArea):
            vp = defil.viewport().mapFrom(self, pos)
            barre = defil.verticalScrollBar()
            if vp.y() < 20:
                barre.setValue(barre.value() - 4)
            elif vp.y() > defil.viewport().height() - 20:
                barre.setValue(barre.value() + 4)
        place = len(self.rangees)
        for i, r in enumerate(self.rangees):
            if pos.y() < r.geometry().center().y():
                place = i
                break
        if place < len(self.rangees):
            y = self.rangees[place].geometry().top() - 1
        else:
            y = self.rangees[-1].geometry().bottom() + 1
        self.trait.setGeometry(0, max(0, y - 1), self.width(), 3)
        self.trait.show()
        self.trait.raise_()
        self.cible = place - 1 if place > self.glissee else place
        return True

    def dragEnterEvent(self, e):
        if self._est_le_notre(e):
            e.acceptProposedAction()
        else:
            e.ignore()

    def dragMoveEvent(self, e):
        if self._est_le_notre(e) and self._calculer_cible(e.position().toPoint()):
            e.acceptProposedAction()
        else:
            self.trait.hide()
            e.ignore()

    def dragLeaveEvent(self, e):
        self.trait.hide()
        e.accept()

    def dropEvent(self, e):
        self.trait.hide()
        if not self._est_le_notre(e):
            e.ignore()
            return
        origine, cible = self.glissee, self.cible
        e.acceptProposedAction()
        if cible is not None and cible != origine:
            # différé : laisser drag.exec() se terminer avant de refaire les rangées
            QTimer.singleShot(0, lambda o=origine, c=cible: self.rappel(o, c))


class SectionCategoriesTaches(QWidget):
    """[AGENDA-TACHES-CATEGORIES] 15/12/2026 (demandé) : section CATÉGORIES de la fenêtre
    TÂCHES, comme celle des RÉGLAGES, avec les catégories des tâches seulement.
    La case cochée (une au plus) = catégorie de la tâche du formulaire de gauche :
    choisie() la donne, choisir(id ou None) la pose."""
    change = Signal()
    # [AGENDA-NOTES-CATEGORIES] ce qui change pour les notes (SectionCategoriesNotes)
    FICHIER = "categories_taches.json"
    DE_L_ELEMENT, A_L_ELEMENT = _T('de la tâche'), _T('à la tâche')
    SES_ELEMENTS = _T('ses tâches restent, sans catégorie')

    GENRE = "taches"     # [REGLAGES-TACHES-NOTES]
    # [ACHATS-COURSES] ce qui change pour les produits (SectionCourses)
    TITRE, NOUVEAU = _T('CATÉGORIES'), _T('+ NOUVELLE CATÉGORIE')
    TITRE_COULEUR, QUESTION_NOM = _T('Couleur de la catégorie'), _T('Nom de la catégorie :')
    BULLE_MONTER, BULLE_DESCENDRE = _T('Monter la catégorie choisie'), _T('Descendre la catégorie choisie')
    COULEUR_UNIQUE = True
    LARGEUR_AVEC_CASES = 440

    def __init__(self, dossier_app, style_bouton="", style_jaune="", avec_cases=True):
        super().__init__()
        self.dossier_app = dossier_app
        self.style_bouton = style_bouton
        self._choisie = None
        self._cases = {}
        # [REGLAGES-TACHES-NOTES] 18/12 : sans cases dans RÉGLAGES TÂCHES / NOTES
        self.avec_cases = avec_cases
        if avec_cases and self.LARGEUR_AVEC_CASES:
            self.setFixedWidth(self.LARGEUR_AVEC_CASES)
        self.setStyleSheet("QCheckBox::indicator{width:13px;height:13px;border:1px solid #888;background:#1e1e1e;}"
                           "QCheckBox::indicator:checked{background:#DAA520;border:1px solid #DAA520;}")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(6)
        self.ligne_titre = QHBoxLayout()     # [REGLAGES-ENREGISTRER-HAUT] ENREGISTRER peut s'y ajouter
        self.ligne_titre.setSpacing(10)
        self.ligne_titre.addWidget(_barre_section(self.TITRE), 1)
        lay.addLayout(self.ligne_titre)
        aide = QLabel(self._aide_case()
                      + _T('Carré de couleur = changer la couleur  ·  ✎ = renommer  ·  ✕ = retirer\nOrdre : clic sur le nom puis MONTER / DESCENDRE, ou glisser par le nom'
))
        aide.setWordWrap(True)
        aide.setStyleSheet("color:#888;")
        lay.addWidget(aide)
        self.fond = _ZoneCategories(self._deplacer)
        self.zone = QVBoxLayout(self.fond)
        self.zone.setContentsMargins(0, 0, 0, 0)
        self.zone.setSpacing(2)
        defil = QScrollArea()
        defil.setWidgetResizable(True)
        defil.setFrameShape(QFrame.Shape.NoFrame)
        defil.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        defil.setWidget(self.fond)
        lay.addWidget(defil, 1)
        # [CATEGORIES-FLECHES-BAS] 17/12/2026 (demandé) : plus de petites flèches par
        # rangée ; on clique sur le nom, puis MONTER / DESCENDRE sous la liste.
        self._selection = None
        style_fleche = style_bouton + "QPushButton:disabled{background-color:#4a3030;color:#888;}"
        ligne_ordre = QHBoxLayout()
        ligne_ordre.setSpacing(6)
        self.b_monter = self._bouton(_T('▲  MONTER'), style_fleche, lambda: self._bouger_selection(-1),
                                     self.BULLE_MONTER)
        self.b_descendre = self._bouton(_T('▼  DESCENDRE'), style_fleche, lambda: self._bouger_selection(1),
                                        self.BULLE_DESCENDRE)
        ligne_ordre.addWidget(self.b_monter)
        ligne_ordre.addWidget(self.b_descendre)
        lay.addLayout(ligne_ordre)
        self.b_nouv = self._bouton(self.NOUVEAU, style_jaune, lambda: self._nouvelle())
        lay.addWidget(self.b_nouv)
        self.maj()

    # [ACHATS-COURSES] les trois points où la case d'un produit diffère de celle d'une catégorie
    def _aide_case(self):
        return _TF('Case cochée = catégorie {0}\n', (self.DE_L_ELEMENT)) if self.avec_cases else ""

    def _est_cochee(self, i):
        return i == self._choisie

    def _cocher(self, i, on):
        self.choisir(i if on else None)

    def _bulle_case(self):
        return _TF('Cocher = donner cette catégorie {0}', (self.A_L_ELEMENT))

    def _style_nom(self, e, choisi):
        if choisi:                   # blé = sélectionné (trio de couleurs de COURRIER)
            return "color:black;background:#F5DEB3;font-family:Verdana;font-size:11px;padding:1px 4px;"
        return "color:white;font-family:Verdana;font-size:11px;padding:1px 4px;"

    def _bouton(self, texte, style, slot, bulle=""):
        b = QPushButton(texte)
        b.setAutoDefault(False)      # Entrée reste au bouton Ajouter / Modifier de la fenêtre
        b.setStyleSheet(style)
        b.setCursor(Qt.CursorShape.PointingHandCursor)
        b.setToolTip(bulle)
        b.clicked.connect(slot)
        return b

    @_maj_d_un_coup("zone")
    def maj(self):
        _vider_layout(self.zone)
        self.fond.rangees = []
        self._cases = {}
        cats = self._lire()
        if self._choisie not in [e["id"] for e in cats]:
            self._choisie = None
        ids = [e["id"] for e in cats]
        if self._selection not in ids:
            self._selection = None
        for n, e in enumerate(cats):
            rangee = _RangeeCategorie(self.fond, n)
            rangee.au_clic = lambda num, ident=e["id"]: self._selectionner(ident)
            self.fond.rangees.append(rangee)
            lr = QHBoxLayout(rangee)
            lr.setContentsMargins(0, 0, 0, 0)
            lr.setSpacing(4)
            i, nom = e["id"], e.get("nom") or e["bg"]
            if self.avec_cases:
                cb = QCheckBox()
                cb.setToolTip(self._bulle_case())
                cb.setChecked(self._est_cochee(i))
                cb.clicked.connect(lambda on, i=i: self._cocher(i, on))
                self._cases[i] = cb
                lr.addWidget(cb)
            carre = self._bouton("", f"QPushButton{{background:{e['bg']};border:1px solid #888;}}"
                                 "QPushButton:hover{border:2px solid white;}", lambda: None,
                                 _TF('Changer la couleur de « {0} »', (nom)))
            carre.setFixedSize(34, 18)
            carre.clicked.connect(lambda _=False, i=i, w=carre: self._couleur(i, w))
            lr.addWidget(carre)
            lbl = QLabel(nom)
            lbl.setStyleSheet(self._style_nom(e, i == self._selection))
            lbl.setToolTip(_T('Clic = choisir (puis MONTER / DESCENDRE) · glisser = changer de place'))
            lr.addWidget(lbl, 1)
            for texte, bulle, slot in (("✎", _T('Renommer'), lambda _=False, i=i, nom=nom: self._renommer(i, nom)),
                                       ("✕", _TF('Retirer ({0})', (self.SES_ELEMENTS)),
                                        lambda _=False, i=i, nom=nom: self._retirer(i, nom))):
                b = self._bouton(texte, "QPushButton{background:#A52A2A;color:white;border:none;font-weight:bold;"
                                 "padding:0px;margin:0px;min-width:24px;min-height:20px;font-size:11px;}"
                                 f"QPushButton:hover{{background:{OR};color:black;}}", slot, bulle)
                b.setFixedSize(24, 20)
                lr.addWidget(b)
            self.zone.addWidget(rangee)
        self.zone.addStretch(1)
        self._maj_fleches(cats)

    def _lire(self):
        return lire_categories_taches(self.dossier_app, self.FICHIER)

    def _ecrire(self, cats):
        try:
            ecrire_categories_taches(self.dossier_app, cats, self.FICHIER)
        except OSError as e:
            QMessageBox.warning(self.window(), _T('CATÉGORIES'), _TF('Enregistrement impossible :\n{0}', (e)))
        QTimer.singleShot(0, self.maj)      # différé : le bouton cliqué est refait
        self.change.emit()
        _emettre_categories(self.GENRE)     # [REGLAGES-TACHES-NOTES] listes relues partout

    def _poser(self, i, cle, valeur):
        cats = self._lire()
        for e in cats:
            if e["id"] == i:
                e[cle] = valeur
        self._ecrire(cats)

    def choisie(self):
        """Identifiant de la catégorie cochée, ou None."""
        return self._choisie

    def choisir(self, i):
        self._choisie = i if i in self._cases else None
        for k, cb in self._cases.items():
            cb.setChecked(k == self._choisie)

    def _deplacer(self, origine, cible):
        cats = self._lire()
        if 0 <= origine < len(cats) and 0 <= cible < len(cats) and origine != cible:
            self._selection = cats[origine]["id"]     # la catégorie glissée reste choisie
            cats.insert(cible, cats.pop(origine))
            self._ecrire(cats)

    def _selectionner(self, ident):
        """[CATEGORIES-FLECHES-BAS] clic sur une rangée : elle devient la catégorie à déplacer."""
        self._selection = ident
        QTimer.singleShot(0, self.maj)

    def _maj_fleches(self, cats):
        ids = [e["id"] for e in cats]
        n = ids.index(self._selection) if self._selection in ids else -1
        self.b_monter.setEnabled(n > 0)
        self.b_descendre.setEnabled(0 <= n < len(ids) - 1)

    def _bouger_selection(self, delta):
        ids = [e["id"] for e in self._lire()]
        if self._selection in ids:
            n = ids.index(self._selection)
            self._deplacer(n, n + delta)

    def _choisir_couleur(self, widget, suite, sauf=None):
        from PySide6.QtWidgets import QWidgetAction
        menu = QMenu(widget)
        pal = PanneauPalette([(SANS_COULEUR, None), (_T('AUTRE COULEUR…'), "__autre__")], self.style_bouton)
        act = QWidgetAction(menu)
        act.setDefaultWidget(pal)
        menu.addAction(act)

        def choix(c):
            menu.close()
            if c == "__autre__":
                q = QColorDialog.getColor(QColor("#FFFFFF"), self.window(), self.TITRE_COULEUR)
                if not q.isValid():
                    return
                c = q.name()
            c = (c or SANS_COULEUR_LIGNE).upper()         # [SANS-COULEUR]
            prise = next((e for e in self._lire()
                          if e["bg"].upper() == c and e["id"] != sauf), None)
            if prise and self.COULEUR_UNIQUE and not est_sans_couleur(c):
                QMessageBox.warning(self.window(), _T('CATÉGORIES'),
                                    _TF('Cette couleur est déjà celle de la catégorie « {0} ».', (prise.get('nom', ''))))
                return
            suite(c)
        pal.choisi.connect(choix)
        menu.exec(widget.mapToGlobal(QPoint(0, widget.height())))

    def _couleur(self, i, widget):
        self._choisir_couleur(widget, lambda c: self._poser(i, "bg", c), sauf=i)

    def _demander_nom(self, titre, nom=""):
        from PySide6.QtWidgets import QInputDialog
        texte, ok = QInputDialog.getText(self.window(), titre, self.QUESTION_NOM, text=nom)
        return texte.strip().upper() if ok else ""

    def _nouvelle(self):
        import uuid
        nom = self._demander_nom(_T('NOUVELLE CATÉGORIE'))
        if nom:
            self._choisir_couleur(self.b_nouv, lambda c: self._ecrire(
                self._lire() + [{"id": uuid.uuid4().hex, "bg": c, "nom": nom}]))

    def _renommer(self, i, nom):
        nouveau = self._demander_nom(_T('RENOMMER'), nom)
        if nouveau:
            self._poser(i, "nom", nouveau)

    def _retirer(self, i, nom):
        if QMessageBox.question(self.window(), _T('CATÉGORIES'),
                                _TF('Retirer la catégorie « {0} » ?\n\n{1}.', (nom), (self.SES_ELEMENTS.capitalize()))) \
                == QMessageBox.StandardButton.Yes:
            self._ecrire([e for e in self._lire() if e["id"] != i])


class SectionCategoriesNotes(SectionCategoriesTaches):
    """[AGENDA-NOTES-CATEGORIES] 15/12/2026 (demandé) : la même, pour la fenêtre NOTES."""
    FICHIER = FICHIER_CATEGORIES_NOTES
    GENRE = "notes"
    DE_L_ELEMENT, A_L_ELEMENT = _T('de la note'), _T('à la note')
    SES_ELEMENTS = _T('ses notes restent, sans catégorie')
    TITRE = _T('COULEURS CATÉGORIES NOTES')     # 19/12/2026 (demandé)


class SectionCourses(SectionCategoriesTaches):
    """[ACHATS-COURSES] 19/12/2026 (demandé) : les produits habituels, dans RÉGLAGES NOTES.
    [LISTE-COURSES] case cochée = le produit a sa ligne dans la note ACHATS COURSES (créée toute
    seule), décochée = il n'y est pas. Ici, seulement des réglages : c'est dans la liste elle-même
    (notes_ag._ListeCourses) qu'on coche une ligne pour l'éclairer."""
    GENRE = "courses"
    TITRE, NOUVEAU = _T('COURSES : produits et couleurs'), _T('+ NOUVEAU PRODUIT')
    TITRE_COULEUR, QUESTION_NOM = _T('Couleur du produit'), _T('Nom du produit :')
    BULLE_MONTER, BULLE_DESCENDRE = _T('Monter le produit choisi'), _T('Descendre le produit choisi')
    SES_ELEMENTS = _T('sa ligne disparaît de la note')
    COULEUR_UNIQUE = False
    LARGEUR_AVEC_CASES = 0

    def __init__(self, dossier_app, style_bouton="", style_jaune=""):
        import notes_ag
        self._coches = set()
        self.ed_titre = None
        notes_ag.convertir_courses(dossier_app)
        super().__init__(dossier_app, style_bouton, style_jaune, avec_cases=True)
        # [TITRE-COURSES] 29/12/2026 (demandé) : le titre de la liste, sous le bandeau
        self.ligne_nom = QWidget()
        ln = QHBoxLayout(self.ligne_nom)
        ln.setContentsMargins(0, 0, 0, 0)
        ln.addWidget(QLabel(_T('Titre de la liste :')))
        self.ed_titre = QLineEdit()
        self.ed_titre.setMinimumHeight(self.ed_titre.sizeHint().height())
        self.ed_titre.setToolTip(_T('Nom de la liste des courses dans les NOTES, ici et sur le téléphone'))
        self.ed_titre.editingFinished.connect(self.ecrire_titre)
        ln.addWidget(self.ed_titre, 1)
        self.layout().insertWidget(1, self.ligne_nom)
        self._maj_titre()
        signaux_categories().courses.connect(self._note_changee)

    def _note_changee(self):
        """Liste changée dans la note elle-même : différé, la section n'est pas refaite en plein clic."""
        QTimer.singleShot(0, self, self.maj)

    def maj(self):
        import notes_ag
        self._coches = notes_ag.produits_dans_liste(self.dossier_app)
        super().maj()
        self._maj_titre()

    def _maj_titre(self):
        """[TITRE-COURSES] relu, sauf pendant la frappe ; caché tant que la liste n'existe pas."""
        if self.ed_titre is None:
            return
        import notes_ag
        titre = notes_ag.titre_courses(self.dossier_app)
        self.ligne_nom.setVisible(titre is not None)
        if not self.ed_titre.isModified() and self.ed_titre.text() != (titre or ""):
            self.ed_titre.setText(titre or "")

    def ecrire_titre(self):
        """[TITRE-COURSES] Enregistre le titre tapé (Entrée, sortie du champ, ENREGISTRER, fermeture)."""
        import notes_ag
        if self.ed_titre is None or not self.ed_titre.isModified():
            return
        self.ed_titre.setModified(False)
        fen = fenetre_notes_ouverte()
        # case cochée pas encore enregistrée dans la note ouverte : gardée d'abord
        if fen is not None and fen.edite_les_courses():
            fen.enregistrer_sur_place()
        try:
            change = notes_ag.renommer_courses(self.dossier_app, self.ed_titre.text())
        except OSError as e:
            self.ed_titre.setModified(True)
            QMessageBox.warning(self.window(), _T('ACHATS COURSES'), _TF('Enregistrement impossible :\n{0}', (e)))
            return
        self._maj_titre()
        if change:
            self.change.emit()
            _emettre_categories("notes")        # listes de notes relues
            if fen is not None:
                fen.relire()

    def _aide_case(self):
        return _T('Case cochée = produit affiché dans la liste des courses\n')

    def _est_cochee(self, i):
        return i in self._coches

    def _bulle_case(self):
        return _T("Cocher = mettre le produit dans la liste des courses\nDécocher = l'en retirer")

    def _lire(self):
        import notes_ag
        return notes_ag.lire_courses(self.dossier_app)["produits"]

    def _cocher(self, i, on):
        self._appliquer(self._lire(), **{"ajoute" if on else "retire": {i}})

    def _ecrire(self, produits):
        # un nouveau produit va tout de suite dans la liste (ligne éteinte)
        self._appliquer(produits, ajoute={e["id"] for e in produits} - {e["id"] for e in self._lire()})

    def _appliquer(self, produits, ajoute=frozenset(), retire=frozenset()):
        import notes_ag
        fen = fenetre_notes_ouverte()
        # note ouverte et en cours de saisie : gardée d'abord, sinon l'un écraserait l'autre
        if fen is not None and fen.edite_les_courses() and not fen.enregistrer_sur_place():
            QMessageBox.warning(self.window(), _T('ACHATS COURSES'),
                                _T("La note ACHATS COURSES est en cours de modification dans la fenêtre NOTES : enregistrez-la d'abord."
))
            QTimer.singleShot(0, self, self.maj)
            return
        try:
            # relu ici : la note vient peut-être d'être enregistrée juste au-dessus
            dans_liste = notes_ag.produits_dans_liste(self.dossier_app)
            notes_ag.ecrire_courses(self.dossier_app, produits, (dans_liste | ajoute) - retire)
        except OSError as e:
            QMessageBox.warning(self.window(), _T('ACHATS COURSES'), _TF('Enregistrement impossible :\n{0}', (e)))
        QTimer.singleShot(0, self, self.maj)      # différé : le bouton cliqué est refait
        self.change.emit()
        _emettre_categories("notes")        # listes de notes relues
        if fen is not None:
            fen.relire()

    def _nom_pris(self, nom, sauf=None):
        if any(e["nom"].casefold() == nom.casefold() and e["id"] != sauf for e in self._lire()):
            QMessageBox.warning(self.window(), _T('ACHATS COURSES'), _TF('Le produit « {0} » existe déjà.', (nom)))
            return True
        return False

    def _nouvelle(self):
        import uuid
        nom = self._demander_nom(_T('NOUVEAU PRODUIT'))
        if nom and not self._nom_pris(nom):
            self._choisir_couleur(self.b_nouv, lambda c: self._ecrire(
                self._lire() + [{"id": uuid.uuid4().hex, "bg": c, "nom": nom}]))

    def _renommer(self, i, nom):
        nouveau = self._demander_nom(_T('RENOMMER'), nom)
        if nouveau and not self._nom_pris(nouveau, sauf=i):
            self._poser(i, "nom", nouveau)

    def _retirer(self, i, nom):
        if QMessageBox.question(self.window(), _T('ACHATS COURSES'),
                                _TF('Retirer le produit « {0} » ?\n\nSa ligne disparaîtra de la note.', (nom))) \
                == QMessageBox.StandardButton.Yes:
            self._ecrire([e for e in self._lire() if e["id"] != i])


# ───────────── [REGLAGES-TACHES-NOTES] 18/12/2026 (demandé) ─────────────
# Les catégories des tâches et des notes se règlent dans leur propre fenêtre,
# RÉGLAGES TÂCHES / RÉGLAGES NOTES (bouton ⚙ ou double-clic sur l'onglet), comme
# sur le téléphone ; la fenêtre d'une tâche ou d'une note n'a plus qu'une liste
# « Catégorie ». Un changement de catégories est annoncé partout par SIGNAUX.

class _SignauxCategories(QObject):
    taches = Signal()
    notes = Signal()
    courses = Signal()       # [ACHATS-COURSES] note enregistrée dans la fenêtre NOTES


_SIGNAUX = []


def signaux_categories():
    if not _SIGNAUX:
        _SIGNAUX.append(_SignauxCategories())
    return _SIGNAUX[0]


def _emettre_categories(genre):
    try:
        getattr(signaux_categories(), genre).emit()
    except Exception:
        pass


_FENETRES_REGLAGES = {}


def ouvrir_reglages(genre, parent=None, style_bouton="", style_jaune="", style_scrollbar=""):
    """Ouvre (ou ramène devant) RÉGLAGES TÂCHES (genre « taches ») ou RÉGLAGES NOTES."""
    from PySide6.QtWidgets import QApplication
    fen = _FENETRES_REGLAGES.get(genre)
    try:
        if fen is not None and fen.isVisible():
            fen.raise_()
            fen.activateWindow()
            return fen
    except RuntimeError:
        pass
    dossier = None
    for w in QApplication.topLevelWidgets():        # dossier de l'appli : celui de l'agenda ouvert
        if isinstance(w, FenetreAgenda):
            dossier = w.dossier_app
    if dossier is None and parent is not None:
        dossier = getattr(parent, "dossier_app", None) or getattr(parent, "_dossier_app", None)
    if dossier is None:
        return None
    fen = FenetreReglagesTachesNotes(genre, dossier, parent, style_bouton, style_jaune, style_scrollbar)
    _FENETRES_REGLAGES[genre] = fen
    fen.show()
    fen.raise_()
    fen.activateWindow()
    return fen


def agenda_ouvert():
    from PySide6.QtWidgets import QApplication
    for w in QApplication.topLevelWidgets():
        try:
            if isinstance(w, FenetreAgenda) and w.isVisible():
                return w
        except RuntimeError:
            pass
    return None


def fenetre_notes_ouverte():
    """[ACHATS-COURSES] la fenêtre NOTES si elle est ouverte, sinon None."""
    import notes_ag
    for w in QApplication.topLevelWidgets():
        try:
            if isinstance(w, notes_ag.FenetreNotes) and w.isVisible():
                return w
        except RuntimeError:
            pass
    return None


class _FenetreReglages(QDialog):
    """[REGLAGES-MESSAGE-FERMETURE] 19/12/2026 (demandé) : les réglages sont écrits à chaque
    changement, sans bouton de validation ; à la fermeture (FERMER, croix, Échap),
    « ✓ Réglages enregistrés » s'affiche si quelque chose a changé depuis l'ouverture."""
    _etat_ouverture = None       # None = pas de message
    _minuteur_fermeture = None
    _voile = None

    def _etat_reglages(self):
        """À redéfinir : les réglages de cette fenêtre, comparables avec ==."""
        return None

    def _erreur_reglages(self):
        """Le message si l'écriture a échoué (on n'annonce pas un enregistrement), sinon None."""
        return None

    def noter_etat_reglages(self):
        self._etat_ouverture = self._etat_reglages()

    def showEvent(self, e):
        super().showEvent(e)
        if not e.spontaneous():          # pas au retour d'une fenêtre réduite
            self._retirer_voile()
            self.noter_etat_reglages()

    def _bouton_enregistrer(self, style, bulle=""):
        """[REGLAGES-ENREGISTRER-HAUT] 20/12/2026 (demandé) : ENREGISTRER en haut à droite des
        4 fenêtres de réglages, comme sur le téléphone, en plus de la sauvegarde automatique.
        Sur la ligne de la barre rouge (même hauteur), ou du titre dans RÉGLAGES."""
        b = QPushButton(_T('ENREGISTRER'))
        b.setStyleSheet(style)
        b.setAutoDefault(False)
        b.setCursor(Qt.CursorShape.PointingHandCursor)
        b.setToolTip(bulle)
        b.clicked.connect(lambda _=False: self._enregistrer())
        b.setFixedHeight(26)             # comme _barre_section
        return b

    def _ecrire_reglages(self):
        """À redéfinir : écrit tous les réglages de la fenêtre."""

    def _enregistrer(self):
        if self._voile is not None:      # fermeture en cours : déjà annoncé
            return
        champ = self.focusWidget()
        if isinstance(champ, QLineEdit):
            champ.clearFocus()           # saisie en cours validée
        self._ecrire_reglages()
        erreur = self._erreur_reglages()
        if erreur:
            QMessageBox.warning(self, _T('ENREGISTRER'), str(erreur))
            return
        voile = annoncer_sur(self, _T('✓   Réglages enregistrés'))
        QTimer.singleShot(DUREE_MESSAGE_REGLAGES_MS, voile, voile.deleteLater)
        self.noter_etat_reglages()       # déjà annoncé : pas une 2e fois à la fermeture

    def _retirer_voile(self):
        if self._minuteur_fermeture is not None:
            self._minuteur_fermeture.stop()
            self._minuteur_fermeture = None
        if self._voile is not None:
            self._voile.hide()
            self._voile.deleteLater()
            self._voile = None

    def done(self, r):
        if self._voile is None and self.isVisible():
            champ = self.focusWidget()
            if isinstance(champ, QLineEdit):
                champ.clearFocus()       # saisie en cours validée (croix, Échap)
            if (self._etat_ouverture is not None and not self._erreur_reglages()
                    and self._etat_reglages() != self._etat_ouverture):
                self._voile = annoncer_sur(self, _T('✓   Réglages enregistrés'))
                self._minuteur_fermeture = QTimer(self)
                self._minuteur_fermeture.setSingleShot(True)
                self._minuteur_fermeture.timeout.connect(lambda: self.done(r))
                self._minuteur_fermeture.start(DUREE_MESSAGE_REGLAGES_MS)
                return
        self._retirer_voile()            # la même fenêtre resservira
        super().done(r)


def _etat_reglages_agenda(f):
    """Tout l'agenda sauf les évènements et les largeurs de colonnes."""
    d = {k: v for k, v in f.base.donnees.items() if k not in ("lignes", "fiches", "annees")}
    return json.dumps(d, sort_keys=True, ensure_ascii=False, default=str), getattr(f, "ouverture", "")


class FenetreReglagesTachesNotes(_FenetreReglages):
    """[REGLAGES-TACHES-NOTES] catégories, son proposé et, pour les notes, tri alphabétique (α),
    ACHATS COURSES, boutons ENREGISTRER et SYNCHRO TÉL."""

    def __init__(self, genre, dossier_app, parent=None, style_bouton="", style_jaune="", style_scrollbar=""):
        super().__init__(parent)
        self.genre = genre
        self.dossier_app = dossier_app
        self.style_bouton = style_bouton
        notes = genre == "notes"
        self.setWindowTitle(_T('RÉGLAGES NOTES') if notes else _T('RÉGLAGES TÂCHES'))
        self.setModal(False)
        self.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        self.setWindowFlags(Qt.WindowType.Window | Qt.WindowType.WindowTitleHint
                            | Qt.WindowType.WindowCloseButtonHint)
        self.setStyleSheet("QDialog{background:#222;}"
                           "QWidget{background-color:#222;color:white;font-family:Verdana;font-size:11px;}"
                           "QLabel{color:white;}"
                           "QLineEdit{background:#1e1e1e;color:white;border:1px solid #5a5a5a;padding:4px;}"
                           + style_scrollbar)
        cadre = QVBoxLayout(self)
        cadre.setContentsMargins(12, 12, 12, 12)
        cadre.setSpacing(10)
        colonnes = QHBoxLayout()
        colonnes.setSpacing(16)
        cadre.addLayout(colonnes, 1)
        lay = QVBoxLayout()
        lay.setSpacing(10)
        colonnes.addLayout(lay, 1)
        classe = SectionCategoriesNotes if notes else SectionCategoriesTaches
        self.section = classe(dossier_app, style_bouton, style_jaune, avec_cases=False)
        lay.addWidget(self.section, 1)
        # son proposé pour une nouvelle tâche / note (le dernier choisi, comme avant)
        lay.addWidget(_barre_section(_T('SON DE RAPPEL')))
        aide = QLabel(_T('Son proposé pour une nouvelle ') + ("note" if notes else _T('tâche'))
                      + _T(' (chacune peut ensuite avoir le sien, dans sa fenêtre).'))
        aide.setWordWrap(True)
        aide.setStyleSheet("color:#888;")
        lay.addWidget(aide)
        ligne_son = QHBoxLayout()
        self.ed_son = QLineEdit(self._lire_son().get("chemin", ""))
        self.ed_son.setPlaceholderText(_T('Aucun fichier sélectionné'))
        self.ed_son.editingFinished.connect(self._ecrire_son)
        ligne_son.addWidget(self.ed_son, 1)
        for texte, slot, bulle in ((_T(' Fichier '), self._choisir_son, _T('Choisir un fichier .wav')),
                                   (" ▶ ", self._ecouter, _T('Écouter'))):
            b = QPushButton(texte)
            b.setStyleSheet(style_bouton)
            b.setAutoDefault(False)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setToolTip(bulle)
            b.clicked.connect(lambda _=False, s=slot: s())
            ligne_son.addWidget(b)
        lay.addLayout(ligne_son)
        if notes:
            # [NOTES-TRI-ALPHA] 19/12/2026 (demandé) : le « α » de l'arbo des mails, à la place
            # de « RANGER LES NOTES DE A À Z » (pas compris)
            ligne_tri = QHBoxLayout()
            alpha = QPushButton("α")
            alpha.setStyleSheet("QPushButton{background-color:#A52A2A;color:white;border:none;"
                                "border-bottom:3px solid #6b1a1a;font-family:Verdana;font-size:13px;"
                                "font-weight:bold;padding:0px;}"
                                "QPushButton:hover{background-color:#DAA520;color:black;}"
                                "QPushButton:pressed{background-color:#8a1a1a;padding-top:2px;}")
            alpha.setFixedSize(22, 28)
            alpha.setAutoDefault(False)
            alpha.setCursor(Qt.CursorShape.PointingHandCursor)
            alpha.setToolTip(_T('Trier toutes les notes par ordre alphabétique\n(une note se déplace ensuite avec ▲ ▼, ou en la glissant)'
))
            alpha.clicked.connect(lambda _=False: self._trier_alpha())
            ligne_tri.addWidget(alpha)
            ligne_tri.addWidget(QLabel(_T('Trier les notes par ordre alphabétique')), 1)
            lay.addLayout(ligne_tri)
            self.courses = SectionCourses(dossier_app, style_bouton, style_jaune)     # [ACHATS-COURSES]
            colonnes.addWidget(self.courses, 1)
        (self.courses if notes else self.section).ligne_titre.addWidget(self._bouton_enregistrer(
            style_jaune or style_bouton,
            _T('Enregistrer les réglages des notes') if notes else _T('Enregistrer les réglages des tâches')))
        bas = QHBoxLayout()

        def bouton_bas(texte, style, slot, bulle=""):
            b = QPushButton(texte)
            b.setStyleSheet(style)
            b.setAutoDefault(False)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setToolTip(bulle)
            b.clicked.connect(lambda _=False: slot())
            bas.addWidget(b)
        # [TACHES-SYNCHRO-REGLAGES] 19/12/2026 (demandé) : mêmes boutons dans RÉGLAGES TÂCHES
        bouton_bas(_T('SYNCHRO TÉL.'), style_bouton, self._synchro_tel,
                   _T('Synchroniser les notes, leurs catégories et la liste de courses\navec COURRIER ADRIEN ANDROID'
) if notes else
                   _T('Synchroniser les tâches et leurs catégories\navec COURRIER ADRIEN ANDROID'
))
        bas.addStretch(1)
        bouton_bas(_T('FERMER'), style_bouton, self.close)
        cadre.addLayout(bas)
        self.resize(920 if notes else 460, 600)

    def _ecrire_reglages(self):
        """Catégories et produits sont déjà écrits à chaque changement ; restent le son et le titre."""
        self._ecrire_son()
        self._ecrire_titre()

    def _ecrire_titre(self):
        if self.genre == "notes":
            self.courses.ecrire_titre()          # [TITRE-COURSES]

    def _synchro_tel(self):
        """[NOTES-SYNCHRO-REGLAGES] 19/12/2026 (demandé) : la synchro des NOTES ou des TÂCHES, d'ici."""
        notes = self.genre == "notes"
        courrier = None
        for w in (self.parent(), agenda_ouvert(), fenetre_notes_ouverte()):
            courrier = courrier or getattr(w, "_parent_courrier", None) or getattr(w, "_courrier", None)
        if not hasattr(courrier, "_synchro_android"):
            QMessageBox.information(self, _T('SYNCHRO TÉL.'), _T("Ouvrez l'AGENDA depuis COURRIER pour synchroniser."))
            return
        fen = fenetre_notes_ouverte() if notes else None
        if fen is not None and not fen._peut_quitter():     # saisie en cours gardée d'abord
            fen.raise_()
            return
        self._ecrire_reglages()

        def relire():
            _emettre_categories(self.genre)      # listes (notes ou tâches) et catégories relues
            if notes:
                _emettre_categories("courses")
            f = fenetre_notes_ouverte() if notes else None
            if f is not None:
                f.relire()
            try:
                self.section.maj()
            except RuntimeError:                 # fenêtre fermée entre-temps
                pass
        courrier._synchro_android(self, ["notes" if notes else "todo"], apres=relire)

    def _lire_son(self):
        if self.genre == "notes":
            import notes_ag
            return notes_ag.lire_son(self.dossier_app)
        return lire_son_agenda(self.dossier_app)

    def _ecrire_son(self):
        config = {"actif": False, "chemin": self.ed_son.text().strip()}
        if self.genre == "notes":
            import notes_ag
            notes_ag.ecrire_son(self.dossier_app, config)
        else:
            ecrire_son_agenda(self.dossier_app, config)

    def _choisir_son(self):
        from PySide6.QtWidgets import QFileDialog
        chemin, _ = QFileDialog.getOpenFileName(self, _T('Choisir un son'),
                                                os.path.dirname(self.ed_son.text()) or self.dossier_app,
                                                _T('Fichiers son (*.wav)'))
        if chemin:
            self.ed_son.setText(chemin)
            self._ecrire_son()

    def _ecouter(self):
        chemin = self.ed_son.text().strip()
        if chemin and os.path.isfile(chemin):
            try:
                from PySide6.QtMultimedia import QSoundEffect
                from PySide6.QtCore import QUrl
                self._effet = QSoundEffect(self)
                self._effet.setSource(QUrl.fromLocalFile(chemin))
                self._effet.play()
            except Exception:
                pass

    def _trier_alpha(self):
        """A → Z : par l'agenda ouvert (séparateurs gardés à leur rang), sinon ici."""
        f = agenda_ouvert()
        if f is not None and hasattr(f, "gauche"):
            f.gauche._trier_notes_alpha(parent=self)
            return
        if QMessageBox.question(self, "A → Z", _T("Trier toutes les notes par ordre alphabétique ?\n\nL'ordre actuel sera remplacé."
)) != QMessageBox.StandardButton.Yes:
            return
        import notes_ag
        notes_ag.trier_alpha(self.dossier_app)
        _emettre_categories("notes")             # les listes de notes se relisent

    def _etat_reglages(self):
        etat = [self.section._lire(), self._lire_son()["chemin"]]
        if self.genre == "notes":
            import notes_ag
            etat += [notes_ag.lire_courses(self.dossier_app)["produits"], notes_ag.titre_courses(self.dossier_app),
                     notes_ag.produits_dans_liste(self.dossier_app),
                     [n.get("id") for n in notes_ag.lire_notes(self.dossier_app)]]      # tri α
        return etat

    def done(self, r):
        self._ecrire_reglages()
        super().done(r)


class ChoixCategorie(QWidget):
    """[REGLAGES-TACHES-NOTES] « Catégorie : [liste] ⚙ » de la fenêtre d'une tâche ou d'une
    note. Même usage que l'ancienne section à cases : choisie(), choisir(id ou None),
    signal change (liste des catégories modifiée dans RÉGLAGES)."""
    change = Signal()
    GENRE = "taches"

    def __init__(self, dossier_app, style_bouton="", style_jaune="", style_scrollbar=""):
        super().__init__()
        self.dossier_app = dossier_app
        self._styles = (style_bouton, style_jaune, style_scrollbar)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(6)
        lay.addWidget(QLabel(_T('Catégorie :')))
        self.combo = QComboBox()
        self.combo.setMinimumWidth(180)
        self.combo.setToolTip(_T('Catégorie ') + (_T('de la note') if self.GENRE == "notes" else _T('de la tâche'))
                              + _T(' (les catégories se règlent avec ⚙)'))
        lay.addWidget(self.combo)
        b = QPushButton(" ⚙ ")
        b.setStyleSheet(style_bouton)
        b.setAutoDefault(False)
        b.setCursor(Qt.CursorShape.PointingHandCursor)
        b.setToolTip(_T('RÉGLAGES ') + ("NOTES" if self.GENRE == "notes" else _T('TÂCHES'))
                     + _T(' : créer, renommer, recolorer ou trier les catégories'))
        b.clicked.connect(lambda _=False: ouvrir_reglages(self.GENRE, self.window(), *self._styles))
        lay.addWidget(b)
        lay.addStretch(1)
        getattr(signaux_categories(), self.GENRE).connect(self._relu)
        self.maj()

    def _lire(self):
        return (lire_categories_notes(self.dossier_app) if self.GENRE == "notes"
                else lire_categories_taches(self.dossier_app))

    def maj(self):
        garde = self.combo.currentData()
        self.combo.blockSignals(True)
        self.combo.clear()
        self.combo.addItem(_pastille(None), _T('Aucune'), None)
        for e in self._lire():
            self.combo.addItem(_pastille(e["bg"]), e.get("nom") or e["bg"], e["id"])
        self.combo.setCurrentIndex(max(0, self.combo.findData(garde)))
        self.combo.blockSignals(False)

    def _relu(self):
        try:
            self.maj()
            self.change.emit()
        except RuntimeError:
            pass

    def choisie(self):
        return self.combo.currentData()

    def choisir(self, i):
        self.combo.setCurrentIndex(max(0, self.combo.findData(i)) if i else 0)


class ChoixCategorieNotes(ChoixCategorie):
    GENRE = "notes"


def _hauteur_ecran(fen):
    """[REGLAGES-HAUTEUR-ECRAN] 12/12 (demandé) : la fenêtre prend toute la hauteur
    utile de l'écran (barre des tâches exclue), sans bouger à gauche ou à droite.
    Mesures prises à Windows (rcWork + cadre visible DWM) : chez lui, barre des
    tâches en haut à 150 %, le coin de availableGeometry() de Qt est faux."""
    if fen is None or not fen.isVisible():
        return
    if os.name != "nt":
        ecran = fen.screen()
        if ecran is not None:
            z = ecran.availableGeometry()
            cadre = fen.frameGeometry().height() - fen.height()
            fen.setGeometry(fen.x(), z.y() + cadre, fen.width(), z.height() - cadre)
        return
    try:
        import ctypes
        from ctypes import wintypes       # jamais au niveau du module (voir PARTAGER)

        class MONITORINFO(ctypes.Structure):
            _fields_ = [("cbSize", wintypes.DWORD), ("rcMonitor", wintypes.RECT),
                        ("rcWork", wintypes.RECT), ("dwFlags", wintypes.DWORD)]

        user32 = ctypes.windll.user32
        hwnd = wintypes.HWND(int(fen.winId()))
        r = wintypes.RECT()
        user32.GetWindowRect(hwnd, ctypes.byref(r))
        v = wintypes.RECT()                       # cadre visible (sans bordures invisibles)
        if ctypes.windll.dwmapi.DwmGetWindowAttribute(hwnd, 9, ctypes.byref(v), ctypes.sizeof(v)) != 0:
            v = r
        info = MONITORINFO()
        info.cbSize = ctypes.sizeof(MONITORINFO)
        user32.GetMonitorInfoW(user32.MonitorFromWindow(hwnd, 2), ctypes.byref(info))
        zone = info.rcWork
        haut_invisible = v.top - r.top
        bas_invisible = r.bottom - v.bottom
        y = zone.top - haut_invisible
        h = (zone.bottom - zone.top) + haut_invisible + bas_invisible
        # SWP_NOZORDER | SWP_NOACTIVATE : position x et largeur gardées
        user32.SetWindowPos(hwnd, None, r.left, y, r.right - r.left, h, 0x0004 | 0x0010)
    except Exception:
        pass


class FenetreCategories(_FenetreReglages):
    """[AGENDA-CATEGORIES] [AGENDA-REGLAGES] 09/12 : fenêtre RÉGLAGES (ancien bouton
    CATÉGORIES) : jours de repos par demi-journée et leur couleur, puis les catégories
    (cocher/décocher, couleur, renommer, retirer)."""

    def __init__(self, fenetre):
        super().__init__(fenetre)
        self.f = fenetre
        self.setWindowTitle(_T('AGENDA — RÉGLAGES'))
        self.setModal(False)
        self.setStyleSheet("QDialog{background:#222;}"
                           "QCheckBox{color:white;font-family:Verdana;font-size:11px;spacing:6px;padding:2px 0;}"
                           "QCheckBox::indicator{width:12px;height:12px;border:1px solid #888;background:#1e1e1e;}"
                           f"QCheckBox::indicator:checked{{background:{OR};border:1px solid {OR};}}"
                           "QLabel{color:white;}"
                           "QScrollArea{border:none;background:#222;} QWidget#fond{background:#222;}"
                           + self.f.style_scrollbar)
        # [AGENDA-REGLAGES-ASCENSEUR] 13/12 (demandé) : un seul ascenseur pour toute
        # la fenêtre ; la liste des catégories n'a plus le sien (elle rapetissait à
        # chaque rubrique ajoutée). FERMER reste en bas, hors ascenseur.
        externe = QVBoxLayout(self)
        externe.setContentsMargins(0, 0, 0, 10)
        externe.setSpacing(6)
        le = QHBoxLayout()
        titre = QLabel(_T("Réglages de l'Agenda"))
        titre.setStyleSheet("color:white;font-family:Verdana;font-size:15px;font-weight:bold;")
        le.addWidget(titre, 1)
        le.addWidget(self._bouton_enregistrer(self.f.style_jaune, _T("Enregistrer tous les réglages de l'agenda")))
        le.setContentsMargins(10, 10, 10, 0)      # hors ascenseur : toujours visible
        externe.addLayout(le)
        defil_tout = QScrollArea()
        defil_tout.setWidgetResizable(True)
        defil_tout.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        contenu = QWidget()
        contenu.setObjectName("fond")
        defil_tout.setWidget(contenu)
        externe.addWidget(defil_tout, 1)
        self.defil_tout = defil_tout
        lay = QVBoxLayout(contenu)
        lay.setContentsMargins(10, 10, 10, 4)
        lay.setSpacing(6)
        # ── [AGENDA-REPOS] jours de repos : 7 jours × matin / après-midi ──
        lay.addWidget(_barre_section(_T('1/2 JOURNÉES DE REPOS HEBDOMADAIRES')))
        aide_r = QLabel(_T('Demi-journées de repos de chaque semaine (clic sur le jour = les deux)'))
        aide_r.setStyleSheet("color:#888;")
        lay.addWidget(aide_r)
        from PySide6.QtWidgets import QGridLayout
        grille = QGridLayout()
        grille.setHorizontalSpacing(14)
        grille.setVerticalSpacing(2)
        for c, t in ((1, _T('MATIN')), (2, _T('APRÈS-MIDI'))):
            q = QLabel(t)
            q.setStyleSheet("color:#BBBBBB;font-family:Verdana;font-size:10px;font-weight:bold;")
            grille.addWidget(q, 0, c, Qt.AlignmentFlag.AlignHCenter)
        self.cases_repos = {}
        for j, nom in enumerate(JOURS):
            b = QPushButton(nom.upper())
            b.setFlat(True)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setToolTip(_TF('Cocher ou décocher le {0} entier', (nom)))
            b.setStyleSheet("QPushButton{color:white;font-family:Verdana;font-size:11px;border:none;"
                            "text-align:left;padding:1px 0;}"
                            f"QPushButton:hover{{color:{OR};}}")
            b.clicked.connect(lambda _=False, j=j: self.f.basculer_jour_repos(j))
            grille.addWidget(b, j + 1, 0)
            for c, demi in ((1, "M"), (2, "A")):
                from PySide6.QtWidgets import QCheckBox
                cb = QCheckBox()
                cb.setToolTip(_TF('{0} {1} : repos', (nom), (_T('matin') if demi == 'M' else _T('après-midi'))))
                cb.toggled.connect(lambda _on, code=f"{j}{demi}": self.f.basculer_repos(code))
                grille.addWidget(cb, j + 1, c, Qt.AlignmentFlag.AlignHCenter)
                self.cases_repos[f"{j}{demi}"] = cb
        grille.setColumnStretch(3, 1)
        lay.addLayout(grille)
        lc = QHBoxLayout()
        lc.setSpacing(6)
        self.carre_repos = QPushButton()
        self.carre_repos.setFixedSize(34, 18)
        self.carre_repos.setCursor(Qt.CursorShape.PointingHandCursor)
        self.carre_repos.setToolTip(_T('Changer la couleur des demi-journées de repos hebdomadaire'))
        self.carre_repos.clicked.connect(lambda: self.f.couleur_repos(self.carre_repos))
        lc.addWidget(self.carre_repos)
        lbl_c = QLabel(_T('Couleur des demi-journées de repos hebdomadaire'))
        lbl_c.setStyleSheet("color:white;font-family:Verdana;font-size:11px;")
        lc.addWidget(lbl_c, 1)
        lay.addLayout(lc)
        # [AGENDA-LIBELLE-REPOS] 10/12 (demandé) : texte écrit sur toutes les demi-journées
        # de repos hebdomadaire, toute l'année (JOUR, SEMAINE, SEMAINES, MOIS)
        ll = QHBoxLayout()
        ll.setSpacing(6)
        lbl_l = QLabel(_T('Libellé des repos hebdomadaires :'))
        lbl_l.setStyleSheet("color:white;font-family:Verdana;font-size:11px;")
        ll.addWidget(lbl_l)
        from PySide6.QtWidgets import QLineEdit
        self.ed_libelle_repos = QLineEdit()
        self.ed_libelle_repos.setPlaceholderText(_T('ex. REPOS'))
        self.ed_libelle_repos.setToolTip(_T("Écrit sur chaque demi-journée de repos hebdomadaire, toute l'année\n(vide = rien) ; pris en compte en appuyant sur Entrée ou en quittant la case"
))
        self.ed_libelle_repos.setStyleSheet("QLineEdit{background:white;color:black;border:1px solid #888;"
                                            "font-family:Verdana;font-size:11px;padding:2px 3px;}")
        self.ed_libelle_repos.setMinimumHeight(self.ed_libelle_repos.sizeHint().height())
        self.ed_libelle_repos.editingFinished.connect(self._libelle_repos_saisi)
        ll.addWidget(self.ed_libelle_repos, 1)
        lay.addLayout(ll)
        from PySide6.QtWidgets import QCheckBox
        # ── [AGENDA-REPOS-CASE-ENTIERE] 17/12 (demandé) : barre ou case remplie ──
        self.cb_repos_case = QCheckBox(_T('Toute la journée'))
        self.cb_repos_case.setToolTip(_T('Comme pour un nouvel évènement, dans toutes les vues.\nCoché : le repos est une barre en haut de la journée.\nDécoché : le repos est un évènement qui couvre toute la journée\nde sa couleur (la moitié pour une demi-journée).'


))
        self.cb_repos_case.toggled.connect(lambda on: self.f.regler_minical(case_entiere=not on))
        lay.addWidget(self.cb_repos_case)
        # ── [AGENDA-MINICAL-REPOS] 10/12 (demandé) : jours de repos dans le mini calendrier ──
        self.cb_minical = QCheckBox(_T('Montrer les jours de repos hebdomadaire dans le mini calendrier'))
        self.cb_minical.setToolTip(_T('Coché : les jours de repos cochés ci-dessus prennent la couleur\nci-dessous dans le mini calendrier (gras = journée entière,\nitalique = demi-journée)\nDécoché : samedi et dimanche en rouge'


))
        self.cb_minical.toggled.connect(lambda on: self.f.regler_minical(minical=on))
        lay.addWidget(self.cb_minical)
        lm = QHBoxLayout()
        lm.setSpacing(6)
        self.carre_minical = QPushButton()
        self.carre_minical.setFixedSize(34, 18)
        self.carre_minical.setCursor(Qt.CursorShape.PointingHandCursor)
        self.carre_minical.setToolTip(_T('Changer la couleur des jours de repos hebdomadaire dans le mini calendrier'))
        self.carre_minical.clicked.connect(
            lambda: self.f._choisir_couleur(self.carre_minical,
                                            lambda c: self.f.regler_minical(couleur_minical=c or "#000000")))
        lm.addWidget(self.carre_minical)
        lbl_m = QLabel(_T('Couleur des jours de repos hebdomadaire dans le mini calendrier'))
        lbl_m.setStyleSheet("color:white;font-family:Verdana;font-size:11px;")
        lm.addWidget(lbl_m, 1)
        lay.addLayout(lm)
        # ── [AGENDA-JOUR-ACTUEL] 18/12 (demandé) : cadre et fond du jour actuel ──
        self.r_auj = self._rubrique_cadre_fond(
            lay, _T('JOUR ACTUEL (SEMAINE, SEMAINES, MOIS)'), _T('du jour actuel'),
            _T('Couleur du cadre et du numéro'), self.f.regler_jour_actuel)
        # ── [AGENDA-LIGNE-JOURNEE] 18/12 (demandé) : mêmes réglages pour la ligne JOURNÉE ──
        self.r_journee = self._rubrique_cadre_fond(
            lay, _T('LIGNE JOURNÉE (JOUR, SEMAINE)'), _T('de la ligne JOURNÉE'),
            _T('Couleur du cadre'), self.f.regler_ligne_journee)
        self._rubrique_couleurs_vues(lay)                      # [AGENDA-COULEURS-VUES]
        if planning_disponible():
            self._rubrique_planning(lay)
        # ── [AGENDA-VUES-AFFICHEES] 22/12 (demandé) : boutons de vues affichés ou masqués ──
        lay.addSpacing(6)
        lay.addWidget(_barre_section(_T('VUES AFFICHÉES')))
        self.cb_vues = {}
        for cle, texte in (("jour", _T('JOUR')), ("semaine", _T('SEMAINE')), ("semaines", _T('SEMAINES')), ("mois", _T('MOIS')),
                           ("annee", _T('ANNÉE'))) + ((("planning", "PLANNING"),) if planning_disponible() else ()):
            cb = QCheckBox(texte)
            cb.setToolTip(_T("Coché : le bouton de cette vue est affiché en haut de l'agenda\nIl reste toujours au moins une vue"
))
            cb.toggled.connect(lambda on, c=cle: self.f.regler_vue_affichee(c, on))
            lay.addWidget(cb)
            self.cb_vues[cle] = cb
        # ── [AGENDA-OUVERTURE] 19/12 (demandé) : vue affichée à l'ouverture ──
        from PySide6.QtWidgets import QComboBox
        lay.addSpacing(6)
        lay.addWidget(_barre_section(_T("OUVERTURE DE L'AGENDA")))
        lo = QHBoxLayout()
        lo.setSpacing(6)
        lbl_o = QLabel(_T("Ouvrir l'agenda sur :"))
        lbl_o.setStyleSheet("color:white;font-family:Verdana;font-size:11px;")
        lo.addWidget(lbl_o)
        self.choix_ouverture = QComboBox()
        for texte, cle in ((_T('DERNIÈRE VUE UTILISÉE'), ""), (_T('JOUR'), "jour"), (_T('SEMAINE'), "semaine"),
                           (_T('SEMAINES'), "semaines"), (_T('MOIS'), "mois")) \
                + ((("PLANNING", "planning"),) if planning_disponible() else ()):
            self.choix_ouverture.addItem(texte, cle)
        self.choix_ouverture.setToolTip(_T("Vue affichée à chaque ouverture de l'agenda\nDernière vue utilisée : celle qui était affichée à la fermeture"
))
        self.choix_ouverture.setStyleSheet(STYLE_CHAMP)
        self.choix_ouverture.setMinimumWidth(200)
        self.choix_ouverture.setMinimumHeight(self.choix_ouverture.sizeHint().height())
        self.choix_ouverture.wheelEvent = lambda e: e.ignore()   # la roulette fait défiler la fenêtre
        self.choix_ouverture.activated.connect(
            lambda _i: self.f.regler_ouverture(self.choix_ouverture.currentData()))
        lo.addWidget(self.choix_ouverture)
        lo.addStretch(1)
        lay.addLayout(lo)
        # ── [AGENDA-REVENIR-SAUVEGARDE] 22/12 (demandé) : était dans les barres du tableur, retiré ──
        lay.addSpacing(6)
        lay.addWidget(_barre_section(_T('SAUVEGARDES')))
        ls = QHBoxLayout()
        self.btn_sauvegardes = self.f._bouton(_T('REVENIR À UNE SAUVEGARDE…'), self.f.style_bouton, self._menu_sauvegardes)
        self.btn_sauvegardes.setToolTip(_T("Remettre l'agenda tel qu'il était à une date passée\n(une copie est faite toute seule pendant le travail et à la fermeture)"
))
        ls.addWidget(self.btn_sauvegardes)
        ls.addStretch(1)
        lay.addLayout(ls)
        # ── [AGENDA-AFFICHAGE-JOURNEE] 12/12 (demandé) : heures des vues JOUR et SEMAINE ──
        lay.addSpacing(6)
        lay.addWidget(_barre_section(_T('AFFICHAGE DE LA JOURNÉE')))
        self.cb_toute_journee = QCheckBox(_T('Toute la journée (de 0 h à 24 h)'))
        self.cb_toute_journee.setToolTip(_T("Coché : les vues JOUR et SEMAINE montrent les 24 heures\nDécoché : elles s'ouvrent sur les heures choisies ci-dessous ;\nle reste se voit avec l'ascenseur, ou en tirant avec la souris"

))
        self.cb_toute_journee.toggled.connect(lambda on: self.f.regler_affichage_journee(toute=on))
        lay.addWidget(self.cb_toute_journee)
        from PySide6.QtWidgets import QComboBox
        lh = QHBoxLayout()
        lh.setSpacing(6)
        self.choix_heures = {}
        for cle, texte, heures in (("debut", _T('Début de journée :'), range(0, 24)),
                                   ("fin", _T('Fin de journée :'), range(1, 25))):
            lbl = QLabel(texte)
            lbl.setStyleSheet("color:white;font-family:Verdana;font-size:11px;")
            lh.addWidget(lbl)
            cb = QComboBox()
            for h in heures:
                cb.addItem(f"{h} h", h)
            cb.setToolTip(_T("Heure du haut de la grille à l'ouverture") if cle == "debut"
                          else _T("Heure du bas de la grille à l'ouverture"))
            # 12/12 : liste déroulante illisible (blanc sur blanc, fond noir) avec le
            # style de la fenêtre : celui des autres listes
            cb.setStyleSheet(STYLE_CHAMP)
            # 12/12 (2e) : la liste ouverte avait la largeur de la case, mangée par la
            # grosse barre de défilement rouge de la fenêtre → « … » à la place des
            # heures. Les 24 heures d'un coup (pas de barre) et une largeur minimale.
            cb.setMaxVisibleItems(24)
            cb.setMinimumWidth(70)
            cb.view().setMinimumWidth(80)
            cb.view().setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
            cb.setMinimumHeight(cb.sizeHint().height())
            cb.activated.connect(lambda _i, c=cle, w=cb: self._heure_journee(c, w.currentData()))
            lh.addWidget(cb)
            lh.addSpacing(12)
            self.choix_heures[cle] = cb
        lh.addStretch(1)
        lay.addLayout(lh)
        # ── [AGENDA-UN-AN-OPTION] 12/12 (demandé) ──
        lay.addSpacing(6)
        lay.addWidget(_barre_section(_T('IL Y A UN AN')))
        self.cb_un_an = QCheckBox(_T("Montrer « Il y a un an » (même jour, l'année d'avant)"))
        self.cb_un_an.setToolTip(_T("Coché : la fiche du jour montre, au-dessus des compteurs,\nce qui était noté le même jour l'année précédente"
))
        self.cb_un_an.toggled.connect(lambda on: self.f.regler_fiche(un_an=on))
        lay.addWidget(self.cb_un_an)
        # [AGENDA-REGLAGES-COMPTEURS] 17/12 (demandé) : la rubrique COMPTEURS est
        # partie dans sa propre fenêtre (bouton RÉGLAGES COMPTEURS, au début des cartes)
        lay.addSpacing(6)
        lay.addWidget(_barre_section(_T('CATÉGORIES')))
        aide = QLabel(_T('Case cochée = catégorie affichée dans les vues\nCarré de couleur = changer la couleur  ·  ✎ = renommer  ·  ✕ = retirer\nOrdre : flèches ▲ ▼, ou glisser la catégorie par son nom'

))
        aide.setStyleSheet("color:#888;")
        lay.addWidget(aide)
        fond = _ZoneCategories(self.f.deplacer_categorie)    # [AGENDA-TRI-CATEGORIES]
        self.fond_categories = fond
        self.zone = QVBoxLayout(fond)
        self.zone.setContentsMargins(0, 0, 0, 0)
        self.zone.setSpacing(2)
        lay.addWidget(fond)                 # [AGENDA-REGLAGES-ASCENSEUR] toute sa hauteur
        ligne = QHBoxLayout()
        for texte, tout in ((_T('TOUT AFFICHER'), True), (_T('TOUT CACHER'), False)):
            b = QPushButton(texte)
            b.setStyleSheet(self.f.style_bouton)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(lambda _=False, t=tout: self.f.tout_categories(t))
            ligne.addWidget(b)
        lay.addLayout(ligne)
        nouv = QPushButton(_T('+ NOUVELLE CATÉGORIE'))
        nouv.setStyleSheet(self.f.style_jaune)
        nouv.setCursor(Qt.CursorShape.PointingHandCursor)
        nouv.clicked.connect(lambda: self.f.nouvelle_categorie(nouv))
        lay.addWidget(nouv)
        lay.addStretch(1)
        fermer = QPushButton(_T('FERMER'))
        fermer.setStyleSheet(self.f.style_bouton)
        fermer.setCursor(Qt.CursorShape.PointingHandCursor)
        fermer.clicked.connect(self.close)
        lf = QHBoxLayout()                  # [AGENDA-REGLAGES-ASCENSEUR] hors ascenseur
        lf.setContentsMargins(10, 0, 10, 0)
        lf.addWidget(fermer)
        externe.addLayout(lf)
        self.maj()
        # [AGENDA-REGLAGES-ASCENSEUR] sans ascenseur horizontal : la fenêtre est au
        # moins aussi large que son contenu + la barre de défilement
        larg = (contenu.minimumSizeHint().width()
                + defil_tout.verticalScrollBar().sizeHint().width() + 6)
        self.setMinimumWidth(larg)
        self.resize(max(400, larg), 800)

    def _menu_sauvegardes(self):
        menu = self.menu_sauvegardes()
        menu.exec(self.btn_sauvegardes.mapToGlobal(QPoint(0, self.btn_sauvegardes.height())))

    def menu_sauvegardes(self):
        """[AGENDA-REVENIR-SAUVEGARDE] les dernières copies datées, puis leur dossier."""
        b = self.f.base
        menu = QMenu(self.btn_sauvegardes)
        menu.setStyleSheet("QMenu{background-color:#2a2a2a;color:white;font-family:Verdana;font-size:11px;}"
                           "QMenu::item{padding:5px 18px;}QMenu::item:selected{background-color:#A52A2A;color:white;}"
                           "QMenu::item:disabled{color:#777777;}")
        copies = b.lister_sauvegardes()[:NB_SAUVEGARDES_MENU]
        for copie in copies:
            menu.addAction(_TF('Revenir à la sauvegarde du {0}', (libelle_sauvegarde(copie))),
                           lambda c=copie: self.f.revenir_a_sauvegarde(c))
        if not copies:
            menu.addAction(_T("(aucune sauvegarde pour l'instant)")).setEnabled(False)
        menu.addSeparator()
        menu.addAction(_T('Ouvrir le dossier des sauvegardes'), lambda: os.startfile(b.dossier_sauvegardes()))
        return menu

    def _heure_journee(self, cle, h):
        """[AGENDA-AFFICHAGE-JOURNEE] début ou fin choisi : l'autre heure suit
        si besoin (fin toujours après début) ; choisir une heure décoche
        « Toute la journée »."""
        _t, h0, h1 = self.f.base.affichage_journee()
        if cle == "debut":
            h0 = h
            h1 = max(h1, h0 + 1)
        else:
            h1 = h
            h0 = min(h0, h1 - 1)
        self.f.regler_affichage_journee(toute=False, debut=h0, fin=h1)

    def _libelle_repos_saisi(self):
        """[AGENDA-LIBELLE-REPOS] enregistré seulement s'il a changé."""
        t = self.ed_libelle_repos.text().strip()
        if t != self.f.base.libelle_repos():
            self.f.regler_minical(libelle=t)

    def _ligne_couleur(self, lay, texte, appliquer, sans):
        """Une ligne « carré de couleur + texte » ; renvoie le carré."""
        l = QHBoxLayout()
        l.setSpacing(6)
        carre = QPushButton()
        carre.setFixedSize(34, 18)
        carre.setCursor(Qt.CursorShape.PointingHandCursor)
        carre.setToolTip(f"{texte}\n(SANS COULEUR = {sans})")
        carre.clicked.connect(lambda: self.f._choisir_couleur(carre, appliquer))
        l.addWidget(carre)
        lbl = QLabel(texte)
        lbl.setStyleSheet("color:white;font-family:Verdana;font-size:11px;")
        l.addWidget(lbl, 1)
        lay.addLayout(l)
        return carre

    @staticmethod
    def _peindre_carre(carre, coul):
        carre.setStyleSheet(f"QPushButton{{background:{coul};border:1px solid #888;}}"
                            "QPushButton:hover{border:2px solid white;}")

    def _rubrique_couleurs_vues(self, lay):
        """[AGENDA-COULEURS-VUES] 22/12 (demandé) : fond et caractères des vues JOUR, SEMAINE et MOIS."""
        lay.addSpacing(6)
        lay.addWidget(_barre_section(_T('COULEURS DES VUES')))
        self.carres_vues = {}
        for cle, texte, sans in (("jour_fond", _T('Vue JOUR : couleur de fond'), _T("couleur d'origine")),
                                 ("jour_texte", _T('Vue JOUR : couleur des caractères'), "noir ou blanc selon le fond"),
                                 ("semaine_fond", _T('Vue SEMAINE : couleur de fond'), _T("couleur d'origine")),
                                 ("semaine_texte", _T('Vue SEMAINE : couleur des caractères'), "noir ou blanc selon le fond"),
                                 ("mois_fond", _T('Vue MOIS : couleur de fond'), _T("couleur d'origine")),
                                 ("mois_texte", _T('Vue MOIS : couleur des caractères'), "noir ou blanc selon le fond")):
            self.carres_vues[cle] = self._ligne_couleur(
                lay, texte, lambda c, k=cle: self.f.regler_couleurs_vues(**{k: c or ""}), sans)

    def _maj_couleurs_vues(self):
        for vue in ("jour", "semaine", "mois"):
            for cle, coul in zip(("fond", "texte"), self.f.base.couleurs_vue(vue)):
                self._peindre_carre(self.carres_vues[f"{vue}_{cle}"], coul)

    def _rubrique_planning(self, lay):
        """[AGENDA-REGLAGES-PLANNING] 22/12 (demandé) : couleurs de la vue PLANNING."""
        from PySide6.QtWidgets import QCheckBox
        lay.addSpacing(6)
        lay.addWidget(_barre_section("PLANNING"))
        self.carres_planning = {}
        # [AGENDA-PLANNING-BANDEAUX] 22/12 (demandé) : chacun choisit de les afficher ou non
        self.cb_bandeaux = {}
        for cle, texte, bulle in (
                ("bandeau_debut", _T('Début de mois : titres des colonnes et reste à consommer'),
                 _T('Sous le nom du mois : heure, matin, lieu… et, pour chaque compteur, ce qui reste\nsur sa période (mois, année…). Sans plafond : le consommé.\nPériode et plafond se choisissent dans RÉGLAGES COMPTEURS.'

)),
                ("bandeau_fin", _T('Fin de mois : consommé du mois'), _T('Sous le dernier jour : le total du mois de chaque compteur'))):
            cb = QCheckBox(texte)
            cb.setToolTip(bulle)
            cb.toggled.connect(lambda on, k=cle: self.f.regler_planning(**{k: on}))
            lay.addWidget(cb)
            self.cb_bandeaux[cle] = cb

        def ligne(cle, texte, appliquer, sans):
            self.carres_planning[cle] = self._ligne_couleur(lay, texte, appliquer, sans)

        self.cb_passes = QCheckBox(_T('Colorier automatiquement les jours passés'))
        self.cb_passes.setToolTip(_T("Les colonnes de date (mois, jour, numéro) des jours avant\naujourd'hui prennent les couleurs ci-dessous"
))
        self.cb_passes.toggled.connect(lambda on: self.f.regler_jours_passes(actif=on))
        lay.addWidget(self.cb_passes)
        # choisir une couleur coche aussi la case
        ligne("passes_bg", _T('Couleur de fond des jours passés'),
              lambda c: self.f.regler_jours_passes(**({"bg": c, "actif": True} if c else {"actif": False})),
              _T('jours passés non coloriés'))
        ligne("passes_fg", _T('Couleur du texte des jours passés'),
              lambda c: self.f.regler_jours_passes(fg=c or "", **({"actif": True} if c else {})), _T('blanc'))
        for cle, texte in (("fond", _T('Couleur de fond du planning')),
                           ("texte", _T('Couleur des caractères du planning')),
                           ("mois_fond", _T('Séparation des mois : couleur de fond')),
                           ("mois_texte", _T('Séparation des mois : couleur du texte')),
                           ("semaine_fond", _T('Séparation des semaines : couleur de fond')),
                           ("semaine_texte", _T('Séparation des semaines : couleur du texte'))):
            ligne(cle, texte, lambda c, k=cle: self.f.regler_planning(**{k: c or ""}), _T("couleur d'origine"))

    def _maj_planning(self):
        if not planning_disponible():
            return
        actif, p_bg, p_fg = self.f.base.jours_passes()
        self.cb_passes.blockSignals(True)
        self.cb_passes.setChecked(actif)
        self.cb_passes.blockSignals(False)
        for cb, on in zip(self.cb_bandeaux.values(), self.f.base.bandeaux_planning()):
            cb.blockSignals(True)
            cb.setChecked(on)
            cb.blockSignals(False)
        for cle, coul in {"passes_bg": p_bg, "passes_fg": p_fg, **self.f.base.couleurs_planning()}.items():
            self._peindre_carre(self.carres_planning[cle], coul)

    def _rubrique_cadre_fond(self, lay, titre, sujet, texte_cadre, regler):
        """Rubrique « cadre et fond » du jour actuel et de la ligne JOURNÉE ;
        renvoie (liste du cadre, case du fond, {clé: carré de couleur})."""
        from PySide6.QtWidgets import QComboBox
        style_lbl = "color:white;font-family:Verdana;font-size:11px;"
        lay.addSpacing(6)
        lay.addWidget(_barre_section(titre))
        lc = QHBoxLayout()
        lc.setSpacing(6)
        lbl = QLabel(_T('Cadre :'))
        lbl.setStyleSheet(style_lbl)
        lc.addWidget(lbl)
        choix = QComboBox()
        for texte, ep in ((_T('aucun', 'none'), 0), (_T('fin', 'thin'), 2), (_T('moyen', 'medium'), 4), (_T('épais', 'thick'), 6)):
            choix.addItem(texte, ep)
        choix.setToolTip(_TF('Épaisseur du cadre {0}', (sujet)))
        choix.setStyleSheet(STYLE_CHAMP)
        choix.setMinimumWidth(90)
        choix.setMinimumHeight(choix.sizeHint().height())
        choix.wheelEvent = lambda e: e.ignore()   # la roulette fait défiler la fenêtre
        choix.activated.connect(lambda _i: regler(cadre=choix.currentData()))
        lc.addWidget(choix)
        lc.addStretch(1)
        lay.addLayout(lc)
        carres = {}

        def ligne_couleur(cle, texte, suite):
            lj = QHBoxLayout()
            lj.setSpacing(6)
            carre = QPushButton()
            carre.setFixedSize(34, 18)
            carre.setCursor(Qt.CursorShape.PointingHandCursor)
            carre.setToolTip(f"{texte} ({sujet.split(' ', 1)[1]})")
            carre.clicked.connect(lambda: self.f._choisir_couleur(carre, suite))
            lj.addWidget(carre)
            lbl_j = QLabel(texte)
            lbl_j.setStyleSheet(style_lbl)
            lj.addWidget(lbl_j, 1)
            lay.addLayout(lj)
            carres[cle] = carre
        ligne_couleur("couleur", texte_cadre, lambda c: regler(couleur=c) if c else regler(couleur="", cadre=0))
        case = QCheckBox(_TF('Colorier le fond {0}', (sujet)))
        case.setToolTip(_T('Les évènements gardent leur couleur'))
        case.toggled.connect(lambda on: regler(fond=on))
        lay.addWidget(case)
        # choisir une couleur de fond coche aussi la case
        ligne_couleur("couleur_fond", _T('Couleur du fond'), lambda c: regler(couleur_fond=c, fond=True) if c else regler(fond=False))
        return choix, case, carres

    @_maj_d_un_coup("zone")
    def maj(self):
        from PySide6.QtWidgets import QCheckBox
        # [AGENDA-REPOS] cases et couleur des jours de repos
        demis = self.f.base.repos_demis()
        for code, cb in self.cases_repos.items():
            cb.blockSignals(True)
            cb.setChecked(code in demis)
            cb.blockSignals(False)
        coul = self.f.base.couleur_repos()
        self.carre_repos.setStyleSheet(f"QPushButton{{background:{coul};border:1px solid #888;}}"
                                       "QPushButton:hover{border:2px solid white;}")
        if not self.ed_libelle_repos.hasFocus():              # [AGENDA-LIBELLE-REPOS]
            self.ed_libelle_repos.setText(self.f.base.libelle_repos())
        self.cb_repos_case.blockSignals(True)                  # [AGENDA-REPOS-CASE-ENTIERE]
        self.cb_repos_case.setChecked(not self.f.base.repos_case_entiere())
        self.cb_repos_case.blockSignals(False)
        m_actif, m_coul, _ = self.f.base.reglage_minical()    # [AGENDA-MINICAL-REPOS]
        self.cb_minical.blockSignals(True)
        self.cb_minical.setChecked(m_actif)
        self.cb_minical.blockSignals(False)
        self.carre_minical.setStyleSheet(f"QPushButton{{background:{m_coul};border:1px solid #888;}}"
                                         "QPushButton:hover{border:2px solid white;}")
        # [AGENDA-JOUR-ACTUEL] [AGENDA-LIGNE-JOURNEE]
        for (choix, case, carres), r in ((self.r_auj, self.f.base.reglage_jour_actuel()),
                                         (self.r_journee, self.f.base.reglage_ligne_journee())):
            choix.setCurrentIndex(choix.findData(r["cadre"]))
            case.blockSignals(True)
            case.setChecked(r["fond"])
            case.blockSignals(False)
            for cle, carre in carres.items():
                carre.setStyleSheet(f"QPushButton{{background:{r[cle] or 'transparent'};border:1px solid #888;}}"
                                    "QPushButton:hover{border:2px solid white;}")
        self._maj_couleurs_vues()
        self._maj_planning()                                   # [AGENDA-REGLAGES-PLANNING]
        visibles = self.f.vues_visibles()                      # [AGENDA-VUES-AFFICHEES]
        for cle, cb in self.cb_vues.items():
            cb.blockSignals(True)
            cb.setChecked(cle in visibles)
            cb.blockSignals(False)
            cb.setEnabled(visibles != [cle])                   # la dernière ne se masque pas
        self.cb_vues["semaines"].setText(_TF('{0} SEMAINES', (self.f.nb_semaines)))
        for i in range(self.choix_ouverture.count()):          # on n'ouvre pas sur une vue masquée
            cle = self.choix_ouverture.itemData(i)
            self.choix_ouverture.model().item(i).setEnabled(not cle or cle in visibles)
        self.choix_ouverture.setCurrentIndex(                  # [AGENDA-OUVERTURE]
            max(0, self.choix_ouverture.findData(self.f.ouverture)))
        toute, h0, h1 = self.f.base.affichage_journee()      # [AGENDA-AFFICHAGE-JOURNEE]
        self.cb_toute_journee.blockSignals(True)
        self.cb_toute_journee.setChecked(toute)
        self.cb_toute_journee.blockSignals(False)
        for cle, h in (("debut", h0), ("fin", h1)):
            cb = self.choix_heures[cle]
            cb.setCurrentIndex(cb.findData(h))
        self.cb_un_an.blockSignals(True)                       # [AGENDA-UN-AN-OPTION]
        self.cb_un_an.setChecked(self.f.base.fiche_un_an())
        self.cb_un_an.blockSignals(False)
        _vider_layout(self.zone)
        caches = self.f.base.caches()
        palette = [e for e in self.f.base.donnees.get("palette", []) if e.get("bg")]
        self.fond_categories.rangees = []
        for numero, e in enumerate(palette):
            rangee = _RangeeCategorie(self.fond_categories, numero)   # [AGENDA-TRI-CATEGORIES]
            self.fond_categories.rangees.append(rangee)
            lr = QHBoxLayout(rangee)
            lr.setContentsMargins(0, 0, 0, 0)
            lr.setSpacing(4)
            bg, nom = e["bg"], e.get("nom", "")
            # 12/12 (demandé) : plus de poignée ⠿ ; on glisse par le nom
            cb = QCheckBox()
            cb.setToolTip(_T('Coché = affichée dans les vues ; décoché = cachée'))
            cb.setChecked(bg not in caches)
            cb.toggled.connect(lambda _on, bg=bg: self.f.basculer_categorie(bg))
            lr.addWidget(cb)
            carre = QPushButton()
            carre.setFixedSize(34, 18)
            carre.setCursor(Qt.CursorShape.PointingHandCursor)
            carre.setToolTip(_TF('Changer la couleur de « {0} » ({1})', (nom), (bg)))
            carre.setStyleSheet(f"QPushButton{{background:{bg};border:1px solid #888;}}"
                                "QPushButton:hover{border:2px solid white;}")
            carre.clicked.connect(lambda _=False, bg=bg, w=carre: self.f.couleur_categorie(bg, w))
            lr.addWidget(carre)
            lbl = QLabel(nom or bg)
            lbl.setStyleSheet("color:white;font-family:Verdana;font-size:11px;")
            lbl.setToolTip(_T('Glisser pour changer la place de la catégorie'))
            lr.addWidget(lbl, 1)
            # [AGENDA-TRI-CATEGORIES] flèches monter / descendre
            for texte, bulle, delta in (("▲", _T('Monter'), -1), ("▼", _T('Descendre'), 1)):
                b = QPushButton(texte)
                b.setFixedSize(20, 20)
                b.setToolTip(bulle)
                b.setCursor(Qt.CursorShape.PointingHandCursor)
                b.setEnabled(0 <= numero + delta < len(palette))
                b.setStyleSheet("QPushButton{background:#444;color:white;border:none;font-size:9px;}"
                                f"QPushButton:hover{{background:{OR};color:black;}}"
                                "QPushButton:disabled{background:#2a2a2a;color:#555;}")
                b.clicked.connect(lambda _=False, n=numero, d=delta: self.f.deplacer_categorie(n, n + d))
                lr.addWidget(b)
            for texte, bulle, action in (
                    ("✎", _T('Renommer'), lambda _=False, bg=bg, nom=nom: self.f.renommer_categorie(bg, nom)),
                    ("✕", _T('Retirer de la liste (les cases gardent leur couleur)'),
                     lambda _=False, bg=bg, nom=nom: self.f.supprimer_categorie(bg, nom))):
                b = QPushButton(texte)
                b.setFixedSize(24, 20)
                b.setToolTip(bulle)
                b.setCursor(Qt.CursorShape.PointingHandCursor)
                b.setStyleSheet("QPushButton{background:#A52A2A;color:white;border:none;font-weight:bold;}"
                                f"QPushButton:hover{{background:{OR};color:black;}}")
                b.clicked.connect(action)
                lr.addWidget(b)
            self.zone.addWidget(rangee)
            rangee.setMinimumHeight(rangee.sizeHint().height())   # [AGENDA-REGLAGES-ASCENSEUR]
        self.zone.addStretch(1)

    def _etat_reglages(self):
        return _etat_reglages_agenda(self.f)

    def _erreur_reglages(self):
        return self.f.base.erreur

    def _ecrire_reglages(self):
        self.f.base.enregistrer()

    def done(self, r):
        super().done(r)
        QTimer.singleShot(0, self.f._maj_bouton_categories)


# ── [AGENDA-REGLAGES-COMPTEURS] 17/12/2026 (demandé) : fenêtre RÉGLAGES COMPTEURS,
# ouverte par le bouton au début des cartes (la rubrique a quitté RÉGLAGES AGENDA).
# Chaque utilisateur programme ses compteurs : nom, couleur, carte affichée, unité,
# période de la carte (semaine, mois, année), plafond par période (décompteur :
# repart de zéro à chaque période), ordre (▲ ▼). La valeur reste toujours tapée
# (fenêtre Évènement, fiche du jour) : aucune règle automatique.
PERIODES_COMPTEUR = [("jour", _T('par jour')), ("semaine", _T('par semaine')), ("mois", _T('par mois')), ("an", _T('par année'))]
NOMS_PERIODE = {"jour": _T('jour', 'day'), "semaine": _T('semaine', 'week'), "mois": _T('mois', 'month'), "an": _T('an', 'year')}
UNITES_COMPTEUR = [("", _T('sans unité')), ("j", _T('jours', 'days')), ("½ j", _T('1/2 journées')),   # 17/12 (demandé) : 1/2 journée
                   ("h", _T('heures', 'hours')), ("km", "km"), ("€", "€")]


# ── [AGENDA-UNITES-PERIODES] 19/12/2026 (demandé) : unités et périodes ajoutées par l'utilisateur, en plus de celles
# d'origine. donnees["unites_compteurs"] = ["repas", …] ; donnees["periodes_compteurs"] = clés « P|3|mois|2026-01-01|trimestre »
# (durée, unité de durée, début d'une des périodes, nom). Le compteur porte la clé entière : retirée de la liste,
# la période d'un compteur qui s'en sert marche toujours. Mêmes clés et même calcul dans CompteursAgenda.kt (téléphone).
BASES_PERIODE = list({"jour": _T('jour(s)'), "semaine": _T('semaine(s)'), "mois": _T('mois', 'month(s)'), "an": _T('année(s)')}.items())   # clés jamais traduites


def lire_periode(cle):
    """(nombre, base, début, nom) d'une période ajoutée, ou None."""
    m = re.fullmatch(r"P\|([1-9]\d{0,2})\|(jour|semaine|mois|an)\|(\d{4}-\d{2}-\d{2})\|([^|\x00-\x1f]{1,30})", str(cle or ""))
    if not m:
        return None
    try:
        debut = date.fromisoformat(m.group(3))
    except ValueError:
        return None
    return (int(m.group(1)), m.group(2), debut, m.group(4)) if 1950 <= debut.year <= 2150 else None


def nom_periode(per):
    """« mois », « an », « trimestre »…"""
    p = lire_periode(per)
    return p[3] if p else NOMS_PERIODE.get(per or "an", "an")


def _plus_mois(d, n):
    m = d.year * 12 + d.month - 1 + n
    an, mois = m // 12, m % 12 + 1
    return date(an, mois, min(d.day, calendar.monthrange(an, mois)[1]))


def bornes_periode(per, d):
    """(premier jour, dernier jour) de la période ajoutée « per » qui contient le jour d."""
    n, base, debut, _nom = lire_periode(per)
    if base in ("jour", "semaine"):
        lg = n * (7 if base == "semaine" else 1)
        d0 = debut + timedelta(days=(d - debut).days // lg * lg)
        return d0, d0 + timedelta(days=lg - 1)
    lg = n * (12 if base == "an" else 1)
    k = ((d.year * 12 + d.month) - (debut.year * 12 + debut.month)) // lg
    if _plus_mois(debut, k * lg) > d:
        k -= 1
    return _plus_mois(debut, k * lg), _plus_mois(debut, (k + 1) * lg) - timedelta(days=1)


def unite_valide(u):
    return isinstance(u, str) and u == u.strip() and re.fullmatch(r"[^|\x00-\x1f]{1,20}", u) is not None


def unites_ajoutees(donnees):
    return [u for u in (donnees or {}).get("unites_compteurs") or [] if unite_valide(u)]


def periodes_ajoutees(donnees):
    return [p for p in (donnees or {}).get("periodes_compteurs") or [] if lire_periode(p)]


def choix_unites(donnees, actuelle=""):
    """Choix de la liste UNITÉ ; l'unité en cours y est toujours, même retirée."""
    r = UNITES_COMPTEUR + [(u, u) for u in unites_ajoutees(donnees)]
    return r if any(c == actuelle for c, _n in r) else r + [(actuelle, actuelle)]


def choix_periodes(donnees, actuelle="an"):
    r = PERIODES_COMPTEUR + [(p, _T('par ', 'per ') + nom_periode(p)) for p in periodes_ajoutees(donnees)]
    return r if any(c == actuelle for c, _n in r) or not lire_periode(actuelle) else r + [(actuelle, _T('par ', 'per ') + nom_periode(actuelle))]


class FenetreAjoutCompteur(QDialog):
    """[AGENDA-UNITES-PERIODES] Ajouter une unité (« unites ») ou une période (« periodes »), et retirer celles ajoutées."""

    def __init__(self, parent, fenetre, sorte):
        super().__init__(parent)
        from PySide6.QtWidgets import QDateEdit, QSpinBox
        self.f, self.sorte = fenetre, sorte
        self.setWindowTitle(_T('AGENDA — ') + (_T('UNITÉS') if sorte == "unites" else _T('PÉRIODES')))
        self.setStyleSheet(FenetreEvenement.STYLE + fenetre.style_scrollbar)
        self.setMinimumWidth(430)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 12, 14, 12)
        lay.setSpacing(8)
        lay.addWidget(_barre_section(_T('AJOUTER UNE UNITÉ') if sorte == "unites" else _T('AJOUTER UNE PÉRIODE')))
        aide = QLabel(_T('Exemples : repas, nuits, séances.') if sorte == "unites" else
                      _T("Exemples : trimestre = 3 mois à partir du 1er janvier ; quinzaine = 2 semaines à partir\nd'un lundi ; année de congés = 12 mois à partir du 1er juin."
))
        aide.setStyleSheet("color:#BBBBBB;")
        lay.addWidget(aide)
        lg = QHBoxLayout()
        lg.addWidget(QLabel(_T('Nom', 'Name')))
        self.nom = QLineEdit()
        self.nom.setMaxLength(20 if sorte == "unites" else 30)
        lg.addWidget(self.nom, 1)
        lay.addLayout(lg)
        if sorte == "periodes":
            lg = QHBoxLayout()
            lg.addWidget(QLabel(_T('Durée')))
            self.nb = QSpinBox()
            self.nb.setRange(1, 999)
            lg.addWidget(self.nb)
            self.cb = QComboBox()
            for cle, n in BASES_PERIODE:
                self.cb.addItem(n, cle)
            self.cb.setCurrentIndex(2)
            lg.addWidget(self.cb)
            lg.addSpacing(12)
            lg.addWidget(QLabel(_T('à partir du')))
            self.debut = QDateEdit()
            self.debut.setDisplayFormat("dd/MM/yyyy")
            self.debut.setCalendarPopup(True)
            self.debut.setDateRange(QDate(1950, 1, 1), QDate(2150, 12, 31))
            habiller_calendrier(self.debut)
            lg.addWidget(self.debut)
            lg.addStretch(1)
            lay.addLayout(lg)
            self._touche = False
            self._defaut()
            self.debut.dateChanged.connect(lambda _d: setattr(self, "_touche", True))
            self.cb.currentIndexChanged.connect(lambda _i: self._defaut())
        self.erreur = QLabel("")
        self.erreur.setWordWrap(True)
        self.erreur.setStyleSheet("color:#FF8080;font-weight:bold;")
        lay.addWidget(self.erreur)
        self.zone = QVBoxLayout()
        self.zone.setSpacing(3)
        lay.addLayout(self.zone)
        lk = QHBoxLayout()
        b = QPushButton(_T('AJOUTER', 'ADD'))
        b.setStyleSheet(fenetre.style_jaune)
        b.setDefault(True)
        b.clicked.connect(lambda _=False: self._ajouter())
        lk.addWidget(b)
        lk.addStretch(1)
        b = QPushButton(_T('FERMER'))
        b.setStyleSheet(fenetre.style_bouton)
        b.setAutoDefault(False)
        b.clicked.connect(self.accept)
        lk.addWidget(b)
        lay.addLayout(lk)
        self._liste()
        self.nom.setFocus()

    def _defaut(self):
        """Début proposé : 1er janvier de cette année ; pour des semaines, le lundi de cette semaine-là."""
        if self._touche:
            return
        d = date(date.today().year, 1, 1)
        if self.cb.currentData() == "semaine":
            d -= timedelta(days=d.weekday())
        self.debut.blockSignals(True)
        self.debut.setDate(QDate(d.year, d.month, d.day))
        self.debut.blockSignals(False)

    def _ajoutees(self):
        d = self.f.base.donnees
        return unites_ajoutees(d) if self.sorte == "unites" else periodes_ajoutees(d)

    def _enregistrer(self, liste):
        self.f.base.memoriser(self.f.cur.year, self.f.cur.month)
        self.f.base.donnees[self.sorte + "_compteurs"] = liste
        self.f._apres_categories()
        self._liste()

    def _ajouter(self):
        nom = " ".join(self.nom.text().replace("|", " ").split())
        if self.sorte == "periodes" and nom.lower().startswith("par "):
            nom = nom[4:].strip()
        if not nom:
            self.erreur.setText(_T('Tapez un nom.'))
            return
        d = self.f.base.donnees
        if self.sorte == "unites":
            cle, pris = nom, [x for c in choix_unites(d) for x in c]
        else:
            q = self.debut.date()
            cle = f"P|{self.nb.value()}|{self.cb.currentData()}|{date(q.year(), q.month(), q.day()).isoformat()}|{nom}"
            pris = [nom_periode(c) for c, _n in choix_periodes(d)] + ["année"]
        if nom.lower() in [p.lower() for p in pris]:
            self.erreur.setText(_TF('« {0} » existe déjà.', (nom)))
            return
        self.erreur.setText("")
        self.nom.clear()
        self._enregistrer(self._ajoutees() + [cle])

    @_maj_d_un_coup("zone")
    def _liste(self):
        _vider_layout(self.zone)
        for cle in self._ajoutees():
            w = QWidget()
            h = QHBoxLayout(w)
            h.setContentsMargins(0, 0, 0, 0)
            texte = cle
            p = lire_periode(cle) if self.sorte == "periodes" else None
            if p:
                d0, d1 = bornes_periode(cle, date.today())
                texte = (_TF('{0} : {1} {2}  ·  en ce moment du {3} au {4}', (p[3]), (p[0]), (dict(BASES_PERIODE)[p[1]]), (d0.strftime('%d/%m/%Y')), (d1.strftime('%d/%m/%Y'))
))
            h.addWidget(QLabel(texte), 1)
            b = QPushButton("✕")
            b.setFixedSize(26, 22)
            b.setAutoDefault(False)
            b.setToolTip(_T("Retirer de la liste (les compteurs qui s'en servent la gardent)"))
            b.setStyleSheet("QPushButton{background:#A52A2A;color:white;border:none;font-weight:bold;}"
                            f"QPushButton:hover{{background:{OR};color:black;}}")
            b.clicked.connect(lambda _=False, c=cle: QTimer.singleShot(
                0, lambda: self._enregistrer([x for x in self._ajoutees() if x != c])))
            h.addWidget(b)
            self.zone.addWidget(w)


def avec_unite(texte, unite):
    """« 6 » + « j » → « 6 j » (rien si pas d'unité ou pas de nombre)."""
    # 17/12 (demandé) : « 6 ½ j » se lisait « six et demi » → « 6 demi-j. »
    unite = _T('demi-j.') if unite == "½ j" else _T("j", "d") if unite == "j" else unite
    return f"{texte} {unite}" if unite and texte not in ("", None) else texte


def sommes_entre(base, d0, d1):
    """Totaux des compteurs du jour d0 au jour d1 compris (dates ISO)."""
    s = {c: 0.0 for c in COLS_COMPTEURS}
    for l in base.lignes:
        if not (d0 <= l["date"] <= d1):
            continue
        for c in COLS_COMPTEURS:
            s[c] += Rangement.nombre(l, c) or 0
    return s


BULLE_SYNCHRO_AGENDA = (_T('Synchroniser les évènements, les catégories et les compteurs\navec COURRIER ADRIEN ANDROID'
))


class FenetreReglagesCompteurs(_FenetreReglages):
    def _etat_reglages(self):
        return _etat_reglages_agenda(self.f)

    def _erreur_reglages(self):
        return self.f.base.erreur

    def _ecrire_reglages(self):
        self.f.base.enregistrer()

    def __init__(self, fenetre):
        super().__init__(fenetre)
        self.f = fenetre
        self.setWindowTitle(_T('AGENDA — RÉGLAGES COMPTEURS'))
        self.setModal(False)
        self.setStyleSheet("QDialog{background:#222;}"
                           "QCheckBox{color:white;font-family:Verdana;font-size:11px;spacing:6px;padding:2px 0;}"
                           "QCheckBox::indicator{width:12px;height:12px;border:1px solid #888;background:#1e1e1e;}"
                           f"QCheckBox::indicator:checked{{background:{OR};border:1px solid {OR};}}"
                           "QLabel{color:white;}" + self.f.style_scrollbar)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(10, 10, 10, 10)
        lay.setSpacing(6)
        le = QHBoxLayout()
        le.setSpacing(10)
        le.addWidget(_barre_section(_T('COMPTEURS')), 1)
        le.addWidget(self._bouton_enregistrer(self.f.style_jaune, _T('Enregistrer les réglages des compteurs')))
        lay.addLayout(le)
        aide = QLabel(_T("Case cochée = carte affichée en haut de l'agenda  ·  carré = couleur  ·  ✎ = renommer\nPériode : ce que montre la carte (le jour, la semaine, le mois, l'année, ou une période ajoutée)\nPlafond : la carte décompte ce qui reste sur la période (ex. 25 jours de congés par an) ;\nil repart de zéro à chaque période. ▲ ▼ = ordre des cartes  ·  ✕ = supprimer\nLes nombres se tapent dans la fenêtre Évènement ou dans la fiche du jour."



))
        aide.setStyleSheet("color:#bbb;font-family:Verdana;font-size:10px;")
        lay.addWidget(aide)
        self.zone = QVBoxLayout()
        self.zone.setSpacing(3)
        lay.addLayout(self.zone)
        b_ajout = QPushButton(_T('+ AJOUTER UN COMPTEUR'))
        b_ajout.setCursor(Qt.CursorShape.PointingHandCursor)
        b_ajout.setStyleSheet(self.f.style_jaune)
        b_ajout.clicked.connect(lambda _=False: self.f.ajouter_compteur())
        lk = QHBoxLayout()
        lk.addWidget(b_ajout)
        # [AGENDA-UNITES-PERIODES] 19/12/2026 (demandé)
        # (puis, demandé : boutons rouges et courts, et un bouton « - » pour supprimer)
        for texte, sorte, bulle in ((_T('+ UNITÉ'), "unites", _T('Ajouter une unité')),
                                    (_T('- UNITÉ'), "unites", _T('Supprimer une unité ajoutée')),
                                    (_T('+ PÉRIODE'), "periodes", _T('Ajouter une période')),
                                    (_T('- PÉRIODE'), "periodes", _T('Supprimer une période ajoutée'))):
            b = QPushButton(texte)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setStyleSheet(self.f.style_bouton)
            b.setToolTip(bulle)
            b.setAutoDefault(False)
            if texte[0] == "+":
                b.clicked.connect(lambda _=False, s=sorte: FenetreAjoutCompteur(self, self.f, s).exec())
            else:
                b.clicked.connect(lambda _=False, s=sorte, w=b: self._menu_supprimer(s, w))
            lk.addWidget(b)
        lk.addStretch(1)
        # [AGENDA-BOUTON-SYNCHRO] 19/12/2026 (demandé) : comme RÉGLAGES TÂCHES et NOTES
        synchro = QPushButton(_T('SYNCHRO TÉL.'))
        synchro.setStyleSheet(self.f.style_bouton)
        synchro.setCursor(Qt.CursorShape.PointingHandCursor)
        synchro.setAutoDefault(False)
        synchro.setToolTip(BULLE_SYNCHRO_AGENDA)
        synchro.clicked.connect(lambda _=False: self.f.synchro_tel(self))
        lk.addWidget(synchro)
        fermer = QPushButton(_T('FERMER'))
        fermer.setStyleSheet(self.f.style_bouton)
        fermer.setCursor(Qt.CursorShape.PointingHandCursor)
        fermer.clicked.connect(self.close)
        lk.addWidget(fermer)
        lay.addStretch(1)
        if partage_possible(self.f):              # [PARTAGE-ELEMENT]
            lp = QHBoxLayout()
            for texte, bulle, action in (
                    (_T('PARTAGER UN COMPTEUR'), _T('Envoyer un compteur, avec ou sans ses nombres'),
                     self._menu_partager),
                    (_T('IMPORTER UN PARTAGE'), _T("Ajouter ce qu'une autre personne vous a partagé"), self._importer)):
                b = QPushButton(texte)
                b.setCursor(Qt.CursorShape.PointingHandCursor)
                b.setStyleSheet(self.f.style_bouton)
                b.setToolTip(bulle)
                b.setAutoDefault(False)
                b.clicked.connect(lambda _=False, a=action, w=b: a(w))
                lp.addWidget(b)
            lp.addStretch(1)
            lay.addLayout(lp)
        lay.addLayout(lk)
        self.maj()

    # ── [PARTAGE-ELEMENT] ──
    def _menu_partager(self, bouton):
        menu = QMenu(bouton)
        liste = compteurs_de(self.f.base.donnees)
        for e in liste:
            menu.addAction(e["nom"].replace("&", "&&")).triggered.connect(
                lambda _=False, c=e["col"]: QTimer.singleShot(0, lambda: self.partager_compteur(c)))
        if not liste:
            menu.addAction(_T('Aucun compteur')).setEnabled(False)
        menu.exec(bouton.mapToGlobal(bouton.rect().bottomLeft()))

    def partager_compteur(self, col):
        e = next((x for x in compteurs_de(self.f.base.donnees) if x["col"] == col), None)
        if e is not None:
            dlg = FenetrePartagerCompteur(self, self.f, e)
            dlg.exec()
            dlg.deleteLater()

    def _importer(self, _bouton=None):
        message = importer_dans_l_agenda(self.f, self)
        if message:
            self.f.lbl_bas.setText(message)

    def _menu_supprimer(self, sorte, bouton):
        """[AGENDA-UNITES-PERIODES] - UNITÉ / - PÉRIODE : celles ajoutées, un clic supprime. Un compteur qui s'en
        sert la garde (il la porte lui-même) jusqu'à ce qu'on lui en choisisse une autre."""
        d = self.f.base.donnees
        menu = QMenu(bouton)
        cles = unites_ajoutees(d) if sorte == "unites" else periodes_ajoutees(d)
        for cle in cles:
            nom = cle if sorte == "unites" else nom_periode(cle)
            menu.addAction(_TF('Supprimer « {0} »', (nom))).triggered.connect(
                lambda _=False, c=cle: QTimer.singleShot(0, lambda: self.supprimer_ajout(sorte, c)))
        if not cles:
            menu.addAction(_T('Aucune unité ajoutée') if sorte == "unites" else _T('Aucune période ajoutée')).setEnabled(False)
        menu.exec(bouton.mapToGlobal(bouton.rect().bottomLeft()))

    def supprimer_ajout(self, sorte, cle):
        self.f.base.memoriser(self.f.cur.year, self.f.cur.month)
        d = self.f.base.donnees
        ajoutees = unites_ajoutees(d) if sorte == "unites" else periodes_ajoutees(d)
        d[sorte + "_compteurs"] = [x for x in ajoutees if x != cle]
        self.f._apres_categories()

    def _combo(self, choix, actuel, bulle, rappel):
        cb = QComboBox()
        for cle, nom in choix:
            cb.addItem(nom, cle)
        cb.setCurrentIndex(max(0, cb.findData(actuel)))
        cb.setToolTip(bulle)
        cb.setStyleSheet(STYLE_CHAMP)
        cb.setMinimumHeight(cb.sizeHint().height())
        cb.activated.connect(lambda _i, w=cb: rappel(w.currentData()))
        return cb

    @_maj_d_un_coup("zone")
    def maj(self):
        """17/12 (demandé) : tableau aéré, rubriques alignées en colonnes (grille)."""
        from PySide6.QtWidgets import QGridLayout
        _vider_layout(self.zone)
        style_b = ("QPushButton{background:#A52A2A;color:white;border:none;font-weight:bold;}"
                   f"QPushButton:hover{{background:{OR};color:black;}}"
                   "QPushButton:disabled{background:#4a3030;color:#8a7a7a;}")
        fond = QWidget()
        g = QGridLayout(fond)
        g.setContentsMargins(0, 4, 0, 4)
        g.setHorizontalSpacing(12)
        g.setVerticalSpacing(9)
        for j, t in enumerate((_T('CARTE'), _T('COULEUR'), _T('COMPTEUR'), _T('UNITÉ'), _T('PÉRIODE'), _T('PLAFOND'), _T('ORDRE'))):
            q = QLabel(t)
            q.setStyleSheet("color:#BBBBBB;font-family:Verdana;font-size:10px;font-weight:bold;")
            g.addWidget(q, 0, j if j < 6 else 6, 1, 1 if j < 6 else 4)
        liste = compteurs_de(self.f.base.donnees)
        for i, e in enumerate(liste):
            r = i + 1
            col, nom = e["col"], e["nom"]
            per = e.get("periode") or "an"
            cb = QCheckBox()
            cb.setToolTip(_T("Coché = carte affichée en haut de l'agenda"))
            cb.setChecked(e.get("carte", True))
            cb.toggled.connect(lambda on, c=col: self.f.regler_compteur(c, carte=on))
            g.addWidget(cb, r, 0, Qt.AlignmentFlag.AlignCenter)
            carre = QPushButton()
            carre.setFixedSize(40, 20)
            carre.setCursor(Qt.CursorShape.PointingHandCursor)
            carre.setToolTip(_TF('Couleur de la carte « {0} »', (nom)))
            carre.setStyleSheet(f"QPushButton{{background:{e['bg']};border:1px solid #888;}}"
                                "QPushButton:hover{border:2px solid white;}")
            carre.clicked.connect(lambda _=False, c=col, w=carre: self.f.couleur_compteur(c, w))
            g.addWidget(carre, r, 1)
            lbl = QLabel(nom)
            lbl.setMinimumWidth(110)
            lbl.setStyleSheet("color:white;font-family:Verdana;font-size:11px;font-weight:bold;")
            g.addWidget(lbl, r, 2)
            cu = self._combo(choix_unites(self.f.base.donnees, e.get("unite") or ""), e.get("unite") or "", _T('Unité affichée sur la carte'),
                             lambda u, c=col: self.f.regler_compteur(c, unite=u))
            cu.setFixedWidth(120)
            g.addWidget(cu, r, 3)
            cp = self._combo(choix_periodes(self.f.base.donnees, per), per, _T('Ce que montre la carte : le jour, la semaine, le mois…'),
                             lambda p, c=col: self.f.regler_compteur(c, periode=p))
            cp.setFixedWidth(140)
            g.addWidget(cp, r, 4)
            tot = e.get("total")
            b_tot = QPushButton(f"{fmt_nombre(tot)} / {nom_periode(per)}" if tot is not None else _T('sans plafond'))
            b_tot.setFixedWidth(120)
            b_tot.setCursor(Qt.CursorShape.PointingHandCursor)
            b_tot.setToolTip(_T('Plafond par période : la carte montre ce qui reste (vide = simple compteur)'))
            b_tot.setStyleSheet("QPushButton{background:#444;color:white;border:none;font-family:Verdana;"
                                "font-size:10px;padding:4px 8px;}"
                                f"QPushButton:hover{{background:{OR};color:black;}}")
            b_tot.clicked.connect(lambda _=False, c=col: self.f.total_compteur(c))
            g.addWidget(b_tot, r, 5)
            boutons = [("▲", _T('Monter (carte plus à gauche)'), lambda _=False, c=col: self.f.deplacer_compteur(c, -1), i > 0),
                       ("▼", _T('Descendre (carte plus à droite)'), lambda _=False, c=col: self.f.deplacer_compteur(c, 1),
                        i < len(liste) - 1),
                       ("✎", _T('Renommer'), lambda _=False, c=col: self.f.renommer_compteur(c), True),
                       # [AGENDA-SUPPRIMER-TOUS-COMPTEURS] 19/12/2026 (demandé) : ceux d'origine aussi
                       ("✕", _T('Supprimer ce compteur (sa colonne et ses nombres)'),
                        lambda _=False, c=col: self.f.supprimer_compteur(c), True)]
            for k, (texte, bulle, action, actif) in enumerate(boutons):
                b = QPushButton(texte)
                b.setFixedSize(26, 22)
                b.setToolTip(bulle)
                b.setCursor(Qt.CursorShape.PointingHandCursor)
                b.setStyleSheet(style_b)
                b.setEnabled(actif)
                b.clicked.connect(action)
                g.addWidget(b, r, 6 + k)
        g.setColumnStretch(2, 1)
        self.zone.addWidget(fond)
        # [MAJ-D-UN-COUP] la taille ne change que si le nombre de compteurs a changé (les
        # lignes neuves sont montrées avant, sinon la fenêtre était mesurée sans elles)
        if len(liste) != getattr(self, "_nb_lignes", None) or not self.isVisible():
            self._nb_lignes = len(liste)
            _montrer_layout(self.zone)
            self.adjustSize()


MIME_COMPTEUR = "application/x-agenda-compteur"      # [AGENDA-GLISSER-COMPTEUR]


# aide de la barre du bas
AIDE_BAS_AGENDA = (_T('Double-clic = nouvel évènement ou modifier · clic droit = menu · Suppr = supprimer · Ctrl+Z = annuler · enregistré tout seul'
))


class _Carte(QFrame):
    """Clic = action. Avec col (cartes du haut) : se glisse sur un jour de
    l'agenda, et clic droit « Nouvel évènement … » ([AGENDA-GLISSER-COMPTEUR])."""

    def __init__(self, clic, col=None, nom="", menu=None):
        super().__init__()
        self._clic = clic
        self._col, self._nom, self._menu = col, nom, menu
        self._depart = None
        self.setCursor(Qt.CursorShape.PointingHandCursor)

    def mousePressEvent(self, e):
        if self._col is None:
            self._clic()
            return
        if e.button() == Qt.MouseButton.RightButton:
            m = QMenu(self)
            a = m.addAction(_TF('Nouvel évènement « {0} »…', (self._nom)))
            if m.exec(e.globalPosition().toPoint()) is a and self._menu:
                QTimer.singleShot(0, lambda: self._menu(self._col))
            return
        # carte glissable : le clic se fait au relâcher, s'il n'y a pas eu de glisser
        self._depart = e.position().toPoint()

    def mouseMoveEvent(self, e):
        if self._col is None or self._depart is None:
            return
        if (e.position().toPoint() - self._depart).manhattanLength() < QApplication.startDragDistance():
            return
        self._depart = None
        from PySide6.QtGui import QDrag
        from PySide6.QtCore import QMimeData
        md = QMimeData()
        md.setData(MIME_COMPTEUR, self._col.encode("utf-8"))
        dr = QDrag(self)
        dr.setMimeData(md)
        dr.setPixmap(self.grab())
        dr.setHotSpot(e.position().toPoint())
        dr.exec(Qt.DropAction.CopyAction)

    def mouseReleaseEvent(self, e):
        if self._col is not None and self._depart is not None and e.button() == Qt.MouseButton.LeftButton:
            self._depart = None
            self._clic()

    def mouseDoubleClickEvent(self, _e):
        self._clic(True)


def _compteur_mails(mails):
    """[AGENDA-EMAILS-COMPTEURS] 12/12 (demandé) : lus sans parenthèses, non lus
    entre parenthèses (« 49 (12) ») ; une partie à zéro n'est pas écrite."""
    nl = sum(1 for r in mails if not r.get("lu", True))
    lus = len(mails) - nl
    return " ".join(([str(lus)] if lus else []) + ([f"({nl})"] if nl else [])) or "0"


def _format_totaux(non_lus, lus):
    """[AGENDA-EMAILS-TOTAUX] 12/12 (demandé) : « (2) 123 » = 2 non lus et 123
    lus, comme les compteurs de COURRIER.
    [AGENDA-EMAILS-DOUBLE-COMPTEUR] 12/12 (demandé) : toujours les deux
    nombres, même à zéro (« (0) 0 »)."""
    return f"({non_lus}) {lus}"


_CACHE_TOTAUX = {}     # (adresse, dossier_safe) -> ((mtime dossier, mtime meta), (non lus, lus))


def _totaux_dossier(mod, compte, dossier_safe):
    """[AGENDA-EMAILS-TOTAUX] (non lus, lus) de TOUT un dossier de COURRIER
    (mêmes règles que sa liste : mails visibles, état lu du _meta.json).
    Gardé en mémoire tant que ni le dossier ni son _meta.json n'ont changé."""
    rep = os.path.join(mod.DOSSIER_STORAGE, compte["adresse"].replace("@", "_at_"), dossier_safe)
    try:
        cle_temps = (os.path.getmtime(rep),
                     os.path.getmtime(os.path.join(rep, "_meta.json"))
                     if os.path.exists(os.path.join(rep, "_meta.json")) else 0)
    except OSError:
        return 0, 0
    cle = (compte["adresse"], dossier_safe)
    garde = _CACHE_TOTAUX.get(cle)
    if garde and garde[0] == cle_temps:
        res = garde[1]
    else:
        try:
            meta = mod.charger_cache_meta(compte, dossier_safe) or {}
            uids = mod.uids_visibles_en_cache(compte, dossier_safe, meta)
        except Exception:
            return 0, 0
        nb_lus = sum(1 for u in uids if (meta.get(u) or {}).get("lu"))
        res = (len(uids) - nb_lus, nb_lus)
        _CACHE_TOTAUX[cle] = (cle_temps, res)
    # [NON-LUS-ARCHIVES-GMAIL] 12/12 (demandé) : non lus comptés par COURRIER
    # lui-même, pour que l'agenda et COURRIER donnent toujours le même chiffre
    # (« Tous les messages » de Gmail : seulement les archivés, pas les doubles).
    try:
        if hasattr(mod, "non_lus_dossier_disque"):
            # [NON-LUS-CORBEILLE] 16/12 : corbeille et envoyés n'ont plus de non
            # lus ; leurs mails restent comptés, parmi les lus.
            sans_nl = getattr(mod, "dossier_sans_non_lus", None)
            if sans_nl and sans_nl(compte, dossier_safe):
                res = (0, sum(res))
            else:
                res = (mod.non_lus_dossier_disque(compte, dossier_safe), res[1])
    except Exception:
        pass
    return res


def _dossiers_du_compte(mod, compte):
    """[AGENDA-EMAILS-TOTAUX] dossiers sur le disque d'un compte (hors spam et
    fichiers techniques), comme l'index de la recherche globale."""
    # [NON-LUS-ARCHIVES-GMAIL] même liste de dossiers que COURRIER (spams
    # Outlook rangés sous un numéro compris)
    if hasattr(mod, "dossiers_disque_non_lus"):
        try:
            return mod.dossiers_disque_non_lus(compte)
        except Exception:
            pass
    base = os.path.join(mod.DOSSIER_STORAGE, compte["adresse"].replace("@", "_at_"))
    try:
        noms = os.listdir(base)
    except OSError:
        return []
    res = []
    for n in noms:
        if n.startswith("_") or not os.path.isdir(os.path.join(base, n)):
            continue
        try:
            if mod.dossier_est_spam(n):
                continue
        except Exception:
            pass
        res.append(n)
    return res


class _RelaisMails(QObject):
    """[LENTEUR-AGENDA] rapporte au fil d'affichage les mails du jour."""
    fini = Signal(object)


class PanneauFiche(QScrollArea):
    def __init__(self, fenetre):
        super().__init__()
        self.f = fenetre
        self.setWidgetResizable(True)
        self.setFixedWidth(340)
        self.setStyleSheet("QScrollArea{border:none;border-left:1px solid #3a3a3a;background:#222;}"
                           "QWidget#fond{background:#222;} QLabel{color:white;}")
        fond = QWidget()
        fond.setObjectName("fond")
        self.lay = QVBoxLayout(fond)
        self.lay.setContentsMargins(10, 0, 10, 10)   # [AGENDA-FICHE-DATE-ALIGNEE]
        self.lay.setSpacing(6)
        self.setWidget(fond)

    def _vider(self):
        _vider_layout(self.lay)

    def _bouton(self, texte, slot, jaune=False):
        b = QPushButton(texte)
        b.setStyleSheet(self.f.style_jaune if jaune else self.f.style_bouton)
        b.setCursor(Qt.CursorShape.PointingHandCursor)
        b.clicked.connect(slot)
        return b

    @_maj_d_un_coup("lay")
    def afficher(self, d_iso, lid=None):
        self._fiche_affichee = (d_iso, lid)     # [AGENDA-EMAILS-PAR-COMPTE]
        garder, self._garder_mails = getattr(self, "_garder_mails", False), False
        self._vider()
        if not d_iso:
            return
        d = date.fromisoformat(d_iso)
        t = QLabel(f"{JOURS[d.weekday()]} {d.day} {MOIS[d.month - 1].lower()} {d.year}")
        # [AGENDA-FICHE-DATE-DOREE] 12/12 : le jour affiché est le jour allumé
        # (sélectionné) : titre toujours en or.
        t.setStyleSheet(f"color:{OR};font-size:14px;font-weight:bold;")
        # [AGENDA-FICHE-DATE-ALIGNEE] 12/12 : même hauteur (30 px, centré) que la
        # rangée des noms de jours de la vue semaine (TETE), marge du haut à 0.
        t.setFixedHeight(VueSemaine.TETE)
        t.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        self.lay.addWidget(t)
        lignes = self.f.base.lignes_jour(d_iso)
        if not lignes:
            q = QLabel(_T("Ce jour n'existe pas encore dans l'agenda\n(année pas encore créée)."))
            q.setStyleSheet("color:white;")  # [AGENDA-FICHE-TOUT-BLANC]
            self.lay.addWidget(q)
            self.lay.addStretch(1)
            return
        # [AGENDA-PLANNING-DU-JOUR] 12/12 (demandé) : barres rouges des réglages
        # (_barre_section) pour chaque partie de la fiche, la 1re = PLANNING DU JOUR.
        # [AGENDA-FICHE-TITRES-DATES] 12/12 (demandé) : la date dans chaque barre
        # (PLANNING DU 16 OCTOBRE…) ; le planning ne montre plus les compteurs
        # (barre COMPTEURS plus bas) : une ligne qui n'a que des compteurs est sautée.
        def _jm(j):
            # [AGENDA-NOM-DU-JOUR] 21/12 (demandé) : « LUNDI 21 DÉCEMBRE »
            return f"{JOURS[j.weekday()].upper()} {_T('1ER', '1') if j.day == 1 else j.day} {MOIS[j.month - 1].upper()}"
        self.lay.addWidget(_barre_du_jour(_TF('PLANNING DU {0}', (_jm(d)))))
        sel = self.f.base.ligne(lid) if lid else None
        if sel is None or sel["date"] != d_iso:
            sel = lignes[0]
        nb_cartes = 0
        # [AGENDA-FICHE-REPOS] 12/12 (demandé) : demi-journées de repos hebdomadaire
        # du jour en tête du planning (couleur et libellé des RÉGLAGES) ; une ligne
        # du jour vide n'a alors plus de carte « rien d'écrit ».
        rep_m, rep_a = self.f.base.repos_du_jour(d)
        # [AGENDA-FICHE-ORDRE] 12/12 (demandé) : le matin avant l'après-midi
        # (une carte qui a du matin = 0, après-midi seul = 1 ; tri stable)
        cartes = []
        if rep_m or rep_a:
            cartes.append((0 if rep_m else 1, self._carte_repos(rep_m, rep_a, d_iso)))
        for l in lignes:
            carte = self._carte(l, l is sel, repos=rep_m or rep_a)
            if carte is not None:
                cle = 0 if any(Rangement.textes(l, "M")) else 1
                cartes.append((cle, carte))
        for _cle, carte in sorted(cartes, key=lambda x: x[0]):
            self.lay.addWidget(carte)
            nb_cartes += 1
        if not nb_cartes:
            q = QLabel(_T('Rien de prévu'))
            q.setStyleSheet("color:white;font-family:Verdana;font-weight:bold;font-size:11px;")  # [AGENDA-FICHE-TOUT-BLANC]
            self.lay.addWidget(q)
        # [AGENDA-TACHES-DU-JOUR] 12/12 (demandé) : barre TÂCHES DU JOUR, toujours
        # présente, sous le planning ; toutes les tâches de ce jour, passées
        # comprises (grisées, bord marron, comme la colonne TÂCHES de gauche).
        # [MODE-AGENDA] 17/12 (demandé) : TÂCHES décoché dans MODE → pas de rubrique
        taches_cachees = "taches" in getattr(self.f.gauche, "onglets_caches", set())
        if not taches_cachees:
            self.lay.addSpacing(8)
            self.lay.addWidget(_barre_du_jour(_TF('TÂCHES DU {0}', (_jm(d)))))
        coul = couleurs_des_taches(self.f.dossier_app)   # [AGENDA-TACHES-CATEGORIES]
        rap = [] if taches_cachees else sorted(rappels_du_jour(lire_taches_avec_id(self.f.dossier_app), d),
                                               key=lambda x: x[0].time())
        if not rap and not taches_cachees:
            q = QLabel(_T('Aucune tâche'))
            q.setStyleSheet("color:white;font-family:Verdana;font-weight:bold;font-size:11px;")  # [AGENDA-FICHE-TOUT-BLANC]
            self.lay.addWidget(q)
        maintenant = datetime.now()
        for dt, texte, per, tid, rappel in rap:
            cat = coul.get(tid)      # [AGENDA-TACHES-CATEGORIES] 15/12 (demandé)
            passee = datetime.combine(d, dt.time()) < maintenant
            q = QLabel((rappel if rappel and not passee else "") + f"{dt:%H.%M}  {texte}" + (_T('  (tous les ans)') if per == "an" else ""))
            q.setTextFormat(Qt.TextFormat.PlainText)      # [SECURITE-TEXTE-QT]
            q.setWordWrap(True)
            q.setToolTip(_T('Tâche passée') if passee else _T('Tâche à venir'))
            q.setStyleSheet(f"background:{cat or '#2e2e2e'};padding:4px;font-family:Verdana;font-size:11px;"
                            "font-weight:bold;"  # [AGENDA-TACHES-GRAS] 12/12
                            + (f"color:{couleur_texte_auto(cat) if cat else 'white'};"
                               + "border-left:3px solid transparent;" if passee  # [AGENDA-TACHES-PASSEES-BLANC]
                               else f"color:{couleur_texte_auto(cat) if cat else 'white'};border-left:3px solid {OR};"))
            self.lay.addWidget(q)
        self._rubrique_emails(d, _jm(d), garder)
        # [AGENDA-FICHE-SANS-BOUTONS] 11/12 (demandé) : plus aucun bouton dans la
        # fiche (Nouvel évènement, Ajouter/Copier/Déplacer/Vider, Ouvrir dans le
        # tableur) : bouton NOUVEL ÉVÈNEMENT, clic droit et Répétition les remplacent.
        # [AGENDA-UN-AN-EN-BAS] 12/12 (demandé) : IL Y A UN AN en bas de la fiche,
        # juste au-dessus des compteurs (ressort avant elle, plus après).
        self.lay.addStretch(1)
        # il y a un an
        try:
            avant = d.replace(year=d.year - 1)
        except ValueError:
            avant = None
        if avant and self.f.base.fiche_un_an() and self.f.base.lignes_jour(avant.isoformat()):  # [AGENDA-UN-AN-OPTION]
            evs = evenements_jour(self.f.base, avant.isoformat(), filtrer=False)
            self.lay.addSpacing(8)
            self.lay.addWidget(_barre_du_jour(_TF('IL Y A UN AN : {0} {1}', (_jm(avant)), (avant.year))))
            if evs:
                for e in evs[:8]:
                    q = QLabel(f"<span style='background:{e['bg']};color:{e['fg']}'>&nbsp;"
                               f"{ech_html(e['heure'] + ' ') if e['deb'] is not None else ''}{ech_html(str(e['titre'] or ''))}&nbsp;</span>"
                               + (f" · {ech_html(str(e['lieu']))}" if e["lieu"] else ""))
                    q.setWordWrap(True)
                    self.lay.addWidget(q)
            else:
                q = QLabel(_T('Rien de noté.'))
                q.setStyleSheet("color:white;")  # [AGENDA-FICHE-TOUT-BLANC]
                self.lay.addWidget(q)
        # [AGENDA-COMPTEURS-EN-BAS] 12/12 (demandé) : compteurs toujours là, collés
        # en bas de la fiche (après le ressort), en lettrage gras
        # [AGENDA-COMPTEURS-SANS-TABLEUR] 17/12 (demandé) : une petite carte par
        # compteur (couleur de sa carte du haut), valeur du jour ; clic = la modifier,
        # sans passer par le tableur.
        if COMPTEURS_MASQUES:            # [MODE-AGENDA] case COMPTEURS décochée dans MODE
            return
        s = self.f.base.sommes(d_iso)
        self.lay.addSpacing(8)
        self.lay.addWidget(_barre_du_jour(_TF('COMPTEURS DU {0}', (_jm(d)))))
        cols = list(COLS_COMPTEURS)
        if not cols:
            q = QLabel(_T('Aucun compteur'))
            q.setStyleSheet("color:white;font-family:Verdana;font-weight:bold;font-size:11px;")
            self.lay.addWidget(q)
            return
        grille = QGridLayout()
        grille.setSpacing(4)
        reglages = {e["col"]: e for e in compteurs_de(self.f.base.donnees)}   # [AGENDA-KM-SANS-VIRGULE]
        for i, col in enumerate(cols):
            bg, fg = COULEURS_COMPTEURS.get(col, ("#2e2e2e", "#FFFFFF"))
            nom = titre_compteur(self.f.base.donnees, col)
            c = _Carte(lambda double=False, col=col, dd=d_iso:
                       None if double else self.f.modifier_compteur_du_jour(dd, col))
            c.setObjectName("cpt")
            c.setStyleSheet(f"QFrame#cpt{{background:{bg};border-radius:3px;}}"
                            f"QLabel{{color:{fg};border:none;font-family:Verdana;}}")
            c.setToolTip(_TF('{0} du {1} {2} : clic pour modifier', (nom), (d.day), (MOIS[d.month - 1].lower())))
            v = QVBoxLayout(c)
            v.setContentsMargins(6, 2, 6, 2)
            v.setSpacing(0)
            for t, css in ((nom, "font-size:10px;"),
                           (avec_euro(fmt_compteur(s[col], reglages.get(col, {})), reglages.get(col, {})) if s[col] else "–", "font-size:15px;font-weight:bold;")):
                q = QLabel(t)
                q.setAlignment(Qt.AlignmentFlag.AlignCenter)
                q.setStyleSheet(css)
                v.addWidget(q)
            grille.addWidget(c, i // 3, i % 3)
        self.lay.addLayout(grille)

    def _rubrique_emails(self, d, jour_txt, garder=False):
        """[AGENDA-EMAILS-DU-JOUR] 12/12 (demandé) : barre EMAILS sous les tâches :
        tous les mails de ce jour, tous comptes, tous dossiers, encore présents
        dans COURRIER (recherche par jour dans l'index de la recherche globale,
        mails_du_jour de courrier.py). Un clic ouvre le mail dans COURRIER.
        Rangés par compte puis par dossier [AGENDA-EMAILS-PAR-COMPTE]."""
        courrier = getattr(self.f, "_parent_courrier", None)
        style_vide = "color:white;font-family:Verdana;font-weight:bold;font-size:11px;"
        mails, message = [], None
        if courrier is None:
            message = _T('Mails visibles seulement dans COURRIER')
        elif not hasattr(courrier, "mails_du_jour"):
            # agenda relu à chaque ouverture, mais COURRIER lancé avant l'ajout
            message = _T('Relancez COURRIER pour voir les mails du jour')
        else:
            try:
                # ouvrir/fermer un compte : mêmes mails, pas de nouvelle recherche
                garde = getattr(self, "_mails_gardes", None)
                if garder and garde and garde[0] == d:
                    mails = garde[1]
                else:
                    mails = self._marquer_lus(courrier.mails_du_jour(d), courrier)
                self._mails_gardes = (d, mails)
                self._brancher_index(courrier)
            except Exception as e:
                print(f"[AGENDA-EMAILS-DU-JOUR] {e}")
                message = _T('Index des mails pas encore prêt')
        self.lay.addSpacing(8)
        self.lay.addWidget(_barre_du_jour(_TF('EMAILS DU {0}', (jour_txt))
                                          # [AGENDA-EMAILS-DOUBLE-COMPTEUR] « (non lus) total »,
                                          # comme les comptes, toujours affiché
                                          + "  " + _format_totaux(
                                              sum(1 for r in mails if not r.get("lu", True)),
                                              len(mails))))
        if message or not mails:
            q = QLabel(message or _T('Aucun mail'))
            q.setStyleSheet(style_vide)
            self.lay.addWidget(q)
            return
        import html as _html

        def _nom_compte(adresse):
            try:
                return courrier._nom_compte_recherche(adresse)
            except Exception:
                return adresse

        def _nom_dossier(dossier):
            try:
                return courrier._libelle_dossier_recherche(dossier)
            except Exception:
                return dossier

        # [AGENDA-EMAILS-PAR-COMPTE] 12/12 (demandé) : on choisit d'abord le compte
        # (une rangée par compte, avec son nombre de mails ; clic = ouvrir/fermer),
        # puis ses mails s'affichent rangés par dossier (Boîte de réception
        # d'abord, puis les autres dans l'ordre alphabétique). Le compte ouvert
        # reste ouvert d'un jour à l'autre.
        par_compte = {}
        for r in mails:
            par_compte.setdefault(r["adresse"], []).append(r)
        choisi = getattr(self, "_compte_emails", None)
        # [AGENDA-EMAILS-ORDRE-COMPTES] 12/12 (demandé) : même ordre que la liste
        # COMPTES de COURRIER (Monter/Descendre) ; un compte inconnu va à la fin.
        try:
            import sys
            ordre = [c.get("adresse") for c in sys.modules[type(courrier).__module__].COMPTES]
        except Exception:
            ordre = []
        rang = {a: i for i, a in enumerate(ordre)}
        try:
            import sys
            mod = sys.modules[type(courrier).__module__]
            est_envoyes, est_corbeille = mod.est_dossier_envoyes, mod.nom_est_corbeille
        except Exception:
            mod = None
            est_envoyes = lambda n: "sent" in (n or "").lower() or "envoy" in (n or "").lower()
            est_corbeille = lambda n: "trash" in (n or "").lower() or "corbeille" in (n or "").lower()

        # [AGENDA-EMAILS-OUTLOOK] 13/12 : comptes Outlook (Graph) : dossiers
        # rangés sur le disque sous un numéro ; leur nom vient de l'arborescence,
        # et la boîte de réception s'appelle « Boîte de réception », pas INBOX.
        _NOMS_RECEPTION = ("inbox", "boîte de réception", "boite de reception")
        _noms_disque = {}

        def _nom_disque(adresse, ds):
            if adresse not in _noms_disque:
                paires = []
                try:
                    paires = mod.charger_cache_arbo(comptes_cfg[adresse])[1] or []
                except Exception:
                    pass
                _noms_disque[adresse] = {
                    str(b).replace("/", "_").replace("\\", "_").replace('"', ''): a
                    for a, b in paires}
            return _noms_disque[adresse].get(ds, ds)

        def _famille(r):
            for n in (r["dossier"], r["nom_safe"]):
                if n == "INBOX" or (n or "").strip().lower() in _NOMS_RECEPTION:
                    return "reception"
                try:
                    if est_envoyes(n):
                        return "envoyes"
                    if est_corbeille(n):
                        return "corbeille"
                except Exception:
                    pass
            return "dossiers"

        # [AGENDA-EMAILS-TOTAUX] 12/12 (demandé) : compteurs = TOUT le contenu
        # du compte / groupe / dossier dans COURRIER (pas seulement le jour),
        # au format « (non lus) lus ».
        comptes_cfg = {}
        try:
            comptes_cfg = {c.get("adresse"): c for c in mod.COMPTES}
        except Exception:
            pass

        def _somme(adresse, filtre=None):
            c = comptes_cfg.get(adresse)
            if c is None or mod is None:
                return None
            n_nl = n_lus = 0
            for ds in _dossiers_du_compte(mod, c):
                if filtre is not None and not filtre(ds):
                    continue
                a, b = _totaux_dossier(mod, c, ds)
                n_nl += a
                n_lus += b
            return n_nl, n_lus

        def _fam_disque(ds, adresse=None):
            return _famille({"dossier": _nom_disque(adresse, ds) if adresse else ds, "nom_safe": ds})

        def _txt_jour(t, lot):
            """[AGENDA-EMAILS-DU-JOUR-COMPTE] 12/12 (demandé) : « (non lus du jour)
            mails du jour » : seulement les mails de CE jour encore présents,
            tous dossiers (un mail du jour dans la corbeille compte, un mail
            effacé de la corbeille non) ; plus les totaux de tout le compte
            (un compte sans mail ce jour-là affiche 0). t : ignoré."""
            n_nl = sum(1 for r in lot if not r.get("lu", True))
            return _format_totaux(n_nl, len(lot))

        # [AGENDA-EMAILS-NON-LUS] 12/12 (demandé) : ligne NON LUS en tête des
        # comptes, si la boîte NON LUS est affichée dans COURRIER (case de la
        # fenêtre COMPTES) : non lus du jour des boîtes de réception de tous
        # les comptes, comme la boîte unifiée de COURRIER.
        try:
            avec_non_lus = bool(mod.charger_afficher_boite_non_lus()) if mod else False
        except Exception:
            avec_non_lus = False
        if avec_non_lus:
            non_lus = [r for r in mails if not r.get("lu", True) and _famille(r) == "reception"]
            if non_lus:
                ouvert = choisi == self.CLE_NON_LUS
                # [AGENDA-EMAILS-NON-LUS-DU-JOUR] 13/12 (demandé) : seulement les
                # non lus de CE jour, plus tous ceux des boîtes de réception
                txt_nl = f"({len(non_lus)})"
                self.lay.addWidget(self._rangee_compte(self.CLE_NON_LUS, _T('NON LUS'), txt_nl, ouvert))
                if ouvert:
                    for adresse in sorted({r["adresse"] for r in non_lus},
                                          key=lambda a: (rang.get(a, len(rang)), _nom_compte(a).lower())):
                        lot = [r for r in non_lus if r["adresse"] == adresse]
                        t = QLabel(f"{_html.escape(_nom_compte(adresse))}  ({len(lot)})")
                        t.setStyleSheet(f"color:{OR};font-family:Verdana;font-weight:bold;font-size:11px;"
                                        "border:none;border-bottom:1px solid #555;padding:4px 0 2px 4px;")
                        self.lay.addWidget(t)
                        for r in lot:
                            self.lay.addWidget(self._carte_mail(
                                r, courrier, _TF('{0} · Boîte de réception', (_nom_compte(adresse)))))
        # [AGENDA-EMAILS-DU-JOUR-COMPTE] tous les comptes, même à 0 mail ce jour-là
        for adresse in sorted(set(par_compte) | set(comptes_cfg),
                              key=lambda a: (rang.get(a, len(rang)), _nom_compte(a).lower())):
            ouvert = adresse == choisi
            liste = par_compte.get(adresse, [])
            self.lay.addWidget(self._rangee_compte(adresse, _nom_compte(adresse),
                                                   _txt_jour(None, liste), ouvert))
            if not ouvert or not liste:
                continue
            # [AGENDA-EMAILS-ARBO] 12/12 (demandé) : dans le compte ouvert, dans
            # l'ordre : Boîte de réception et Envoyés visibles directement, puis
            # DOSSIERS (tous les autres) et Corbeille, fermés derrière une flèche.
            familles = {}
            for r in liste:
                familles.setdefault(_famille(r), []).append(r)
            ouverts = getattr(self, "_groupes_emails", set())
            for fam, titre, repliable in (("reception", _T('Boîte de réception'), False),
                                          ("envoyes", _T('Envoyés'), False),
                                          ("dossiers", _T('Dossiers'), True),
                                          ("corbeille", _T('Corbeille'), True)):
                lot = familles.get(fam)
                if not lot:
                    continue
                deplie = not repliable or (adresse, fam) in ouverts
                self.lay.addWidget(self._titre_groupe_mails(
                    titre, _txt_jour(None, lot),
                    (adresse, fam) if repliable else None, deplie))
                if not deplie:
                    continue
                par_dossier = {}
                for r in lot:
                    par_dossier.setdefault(r["dossier"], []).append(r)
                for dossier in sorted(par_dossier, key=lambda x: _nom_dossier(x).lower()):
                    if fam == "dossiers":     # sous-titre par dossier de l'arborescence
                        t = QLabel(f"{_html.escape(_nom_dossier(dossier))}  "
                                   f"{_txt_jour(None, par_dossier[dossier])}")
                        t.setStyleSheet("color:#F5DEB3;font-family:Verdana;font-weight:bold;"
                                        "font-size:11px;padding:3px 0 1px 18px;")
                        self.lay.addWidget(t)
                    for r in par_dossier[dossier]:
                        self.lay.addWidget(self._carte_mail(
                            r, courrier, f"{_nom_compte(adresse)} · {_nom_dossier(dossier)}"))

    CLE_NON_LUS = "__NON_LUS__"     # [AGENDA-EMAILS-NON-LUS] « compte » de la ligne NON LUS

    def _rangee_compte(self, cle, libelle, compteur, ouvert):
        """[AGENDA-EMAILS-PAR-COMPTE] rangée d'un compte (ou de NON LUS) :
        flèche, nom, compteur ; clic = ouvrir/fermer."""
        import html as _html
        rangee = _Carte(lambda double=False, a=cle: None if double else self._choisir_compte_emails(a))
        rangee.setObjectName("carte")
        if ouvert:     # blé = sélectionné (trio de couleurs de COURRIER)
            fond, texte, bord = "#F5DEB3", "black", OR
        else:
            fond, texte, bord = "#2e2e2e", "white", "#CD853F"
        rangee.setStyleSheet(f"QFrame#carte{{background:{fond};border:1px solid #3a3a3a;"
                             f"border-left:6px solid {bord};}}"
                             f"QLabel{{color:{texte};border:none;background:transparent;"
                             "font-family:Verdana;font-weight:bold;font-size:11px;}")
        h = QHBoxLayout(rangee)
        h.setContentsMargins(6, 4, 6, 4)
        h.addWidget(QLabel(("▼ " if ouvert else "▶ ") + _html.escape(libelle)), 1)
        h.addWidget(QLabel(compteur))
        rangee.setToolTip(_T('Clic : fermer') if ouvert else _T('Clic : voir les mails'))
        return rangee

    def _titre_groupe_mails(self, titre, nb, cle, deplie):
        """[AGENDA-EMAILS-ARBO] titre en or d'un groupe de mails ; cle = None :
        toujours ouvert, sinon flèche ▶/▼ et clic = ouvrir/fermer."""
        texte = f"{titre}  {nb}"
        if cle is None:
            t = QLabel(texte)
        else:
            t = _Carte(lambda double=False, c=cle: None if double else self._basculer_groupe_emails(c))
            h = QHBoxLayout(t)
            h.setContentsMargins(0, 0, 0, 0)
            h.addWidget(QLabel(("▼ " if deplie else "▶ ") + texte))
            t.setToolTip(_T('Clic : fermer') if deplie else _T('Clic : ouvrir'))
        if cle is None:
            t.setStyleSheet(f"color:{OR};font-family:Verdana;font-weight:bold;font-size:11px;"
                            "border:none;border-bottom:1px solid #555;padding:4px 0 2px 4px;")
        else:
            t.setStyleSheet("QFrame{border:none;border-bottom:1px solid #555;}"
                            f"QLabel{{color:{OR};border:none;font-family:Verdana;font-weight:bold;"
                            "font-size:11px;padding:4px 0 2px 4px;}")
        return t

    def _basculer_groupe_emails(self, cle):
        """[AGENDA-EMAILS-ARBO] ouvre ou ferme DOSSIERS ou Corbeille d'un compte."""
        ouverts = getattr(self, "_groupes_emails", set())
        ouverts ^= {cle}
        self._groupes_emails = ouverts
        self._reafficher_emails()

    def _choisir_compte_emails(self, adresse):
        """[AGENDA-EMAILS-PAR-COMPTE] ouvre ce compte (ou le ferme s'il l'était)
        et réaffiche la fiche à la même hauteur de défilement."""
        self._compte_emails = None if getattr(self, "_compte_emails", None) == adresse else adresse
        self._reafficher_emails()

    # ── [AGENDA-EMAILS-MAJ-AUTO] 12/12 (demandé) : la rubrique EMAILS suit les
    # nouveaux mails. L'index de la recherche globale (ServiceIndexRecherche de
    # courrier.py) est réveillé dès que des mails arrivent (et passe toutes les
    # 5 min) ; à chaque fin de passe, la recherche du jour affiché est refaite
    # et la fiche réaffichée seulement si la liste des mails a changé.
    def _brancher_index(self, courrier):
        # [AGENDA-EMAILS-LUS] lire un mail ne relance pas l'index : contrôle
        # aussi toutes les 30 s (lu / non lu, mails supprimés ou déplacés)
        if getattr(self, "_minuterie_mails", None) is None:
            self._minuterie_mails = QTimer(self)
            self._minuterie_mails.setInterval(30_000)
            self._minuterie_mails.timeout.connect(self._tic_mails)
            self._minuterie_mails.start()
        idx = getattr(courrier, "_indexeur", None)
        if idx is None or idx is getattr(self, "_index_branche", None):
            return
        try:
            idx.termine.connect(self._index_termine)
            self._index_branche = idx
        except Exception as e:
            print(f"[AGENDA-EMAILS-MAJ-AUTO] {e}")

    @staticmethod
    def _cles_mails(mails):
        return [(r["adresse"], r["nom_safe"], r["uid"], r.get("lu")) for r in mails]

    @staticmethod
    def _marquer_lus(mails, courrier):
        """[AGENDA-EMAILS-LUS] 12/12 (demandé) : lu / non lu de chaque mail, lu
        dans le cache des dossiers de COURRIER (même source que sa liste)."""
        try:
            import sys
            mod = sys.modules[type(courrier).__module__]
            comptes = {c.get("adresse"): c for c in mod.COMPTES}
        except Exception:
            return mails
        metas = {}
        for r in mails:
            # [AGENDA-EMAILS-ENVOYES-LUS] 13/12 (bug signalé) : un mail envoyé
            # ou à la corbeille n'est jamais « non lu » (un compte affichait (3)
            # pour 3 envoyés, un autre (2) pour 2 mails supprimés).
            try:
                if any(mod.est_dossier_envoyes(n) or mod.nom_est_corbeille(n)
                       for n in (r.get("dossier"), r["nom_safe"]) if n):
                    r["lu"] = True
                    continue
            except Exception:
                pass
            cle = (r["adresse"], r["nom_safe"])
            if cle not in metas:
                try:
                    metas[cle] = mod.charger_cache_meta(comptes[r["adresse"]], r["nom_safe"]) or {}
                except Exception:
                    metas[cle] = {}
            uid = r["uid"].decode() if isinstance(r["uid"], bytes) else str(r["uid"])
            # même règle que COURRIER : pas de « lu » dans le cache = non lu
            # (un mail tout juste arrivé n'a pas encore cette clé)
            r["lu"] = bool((metas[cle].get(uid) or {}).get("lu"))
            # [AGENDA-EMAILS-DOUBLES-GMAIL] 16/12 (bug signalé : un compte à (2)) :
            # « Tous les messages » de Gmail, même règle que COURRIER : non lu
            # seulement si le mail n'est dans aucun autre dossier.
            if not r["lu"]:
                try:
                    if mod._est_tous_les_messages_gmail(r["nom_safe"]):
                        archives = mod.uids_non_lus_archives_gmail(comptes[r["adresse"]])
                        r["lu"] = uid not in archives.get(r["nom_safe"], ())
                except Exception as e:
                    print(f"[AGENDA-EMAILS-DOUBLES-GMAIL] {type(e).__name__}: {e}")
        return mails

    def compteurs_changes(self):
        """[AGENDA-EMAILS-TEMPS-REEL] 16/12 (demandé) : appelé par COURRIER dès
        que ses compteurs changent (mail lu, reçu, supprimé, déplacé). Les
        rafales sont regroupées ; le contrôle des 30 s reste en secours."""
        t = getattr(self, "_minuterie_temps_reel", None)
        if t is None:
            t = self._minuterie_temps_reel = QTimer(self)
            t.setSingleShot(True)
            t.setInterval(250)
            t.timeout.connect(self._tic_mails)
        t.start()

    def _tic_mails(self):
        """[AGENDA-EMAILS-REVEIL-INDEX] 13/12 (bug signalé) : toutes les 30 s.
        L'index ne repasse seul que toutes les 5 min pour les mails reçus
        directement (relève, IDLE) : si la fiche montre AUJOURD'HUI, on le
        réveille ; sa fin de passe (termine) relance _index_a_jour. Jamais
        depuis _index_a_jour lui-même (boucle sans fin)."""
        from datetime import date as _date
        garde = getattr(self, "_mails_gardes", None)
        courrier = getattr(self.f, "_parent_courrier", None)
        if garde and garde[0] == _date.today() and self.isVisible():
            idx = getattr(courrier, "_indexeur", None)
            try:
                if idx is not None and idx.isRunning():
                    idx.reveiller()
            except Exception as e:
                print(f"[AGENDA-EMAILS-REVEIL-INDEX] {e}")
        self._index_a_jour()

    def _index_termine(self, *_a):
        """[LENTEUR-AGENDA] 25/12 : fin de passe de l'index. Recherche refaite
        seulement si la passe a changé quelque chose (les autres changements,
        lu / non lu, passent par _tic_mails)."""
        nb = getattr(self._index_branche, "nb_changements", None)
        if nb is not None and nb == getattr(self, "_index_changements_vus", None):
            return
        self._index_changements_vus = nb
        self._index_a_jour()

    def _index_a_jour(self, *_a):
        """[LENTEUR-AGENDA] 25/12/2026 (COURRIER se figeait 2 s, 300 fois par
        heure) : la recherche se fait dans un fil à part, une seule à la fois ;
        une demande arrivée pendant le calcul le fait refaire 2 s après."""
        courrier = getattr(self.f, "_parent_courrier", None)
        garde = getattr(self, "_mails_gardes", None)
        fiche = getattr(self, "_fiche_affichee", None)
        if courrier is None or not garde or not fiche or not self.isVisible():
            return
        if getattr(self, "_mails_en_calcul", False):
            self._mails_a_refaire = True
            return
        self._mails_en_calcul = True
        self._mails_a_refaire = False
        relais = getattr(self, "_relais_mails", None)
        if relais is None:
            relais = self._relais_mails = _RelaisMails(self)
            relais.fini.connect(self._mails_calcules)
        d, marquer = garde[0], self._marquer_lus

        def _travail():
            try:
                nouveaux = marquer(courrier.mails_du_jour(d), courrier)
            except Exception as e:
                print(f"[AGENDA-EMAILS-MAJ-AUTO] {e}")
                nouveaux = None
            try:
                relais.fini.emit((garde, nouveaux))
            except RuntimeError:   # agenda fermé pendant le calcul
                pass
        try:
            threading.Thread(target=_travail, name="AgendaMailsDuJour", daemon=True).start()
        except Exception as e:
            self._mails_en_calcul = False
            print(f"[AGENDA-EMAILS-MAJ-AUTO] {e}")

    def _mails_calcules(self, resultat):
        """Fil d'affichage : résultat du calcul lancé par _index_a_jour."""
        garde, nouveaux = resultat
        self._mails_en_calcul = False
        if self._mails_gardes is not garde:
            # autre jour choisi, ou liste refaite entre-temps : résultat périmé
            self._mails_a_refaire = True
        elif (nouveaux is not None and self.isVisible()   # caché : rien ne change, le
              and self._cles_mails(nouveaux) != self._cles_mails(garde[1])):   # prochain tic refera
            self._mails_gardes = (garde[0], nouveaux)
            self._reafficher_emails()
        if self._mails_a_refaire:
            self._mails_a_refaire = False
            QTimer.singleShot(2000, self._index_a_jour)

    def _reafficher_emails(self):
        """Réaffiche la fiche (mêmes mails, même défilement) après un clic."""
        haut = self.verticalScrollBar().value()
        self._garder_mails = True

        def _reafficher():   # après le clic : la rangée cliquée est détruite
            self.afficher(*self._fiche_affichee)
            QTimer.singleShot(0, lambda: self.verticalScrollBar().setValue(haut))
        QTimer.singleShot(0, _reafficher)

    def _carte_mail(self, r, courrier, bulle):
        """[AGENDA-EMAILS-DU-JOUR] carte d'un mail : heure + expéditeur, sujet
        dessous ; clic = ouvrir le mail dans COURRIER."""
        from email.utils import parsedate_to_datetime, parseaddr
        import html as _html
        try:
            heure = parsedate_to_datetime(r["date"]).astimezone().strftime("%H.%M")
        except Exception:
            heure = ""
        nom, adr = parseaddr(r.get("de") or "")
        de = nom or adr or r.get("de") or "?"
        # un seul clic suffit ; le 2e clic d'un double-clic est ignoré
        carte = _Carte(lambda double=False, r=r: None if double else courrier.ouvrir_mail_du_jour(r))
        carte.setObjectName("carte")
        # [AGENDA-EMAILS-LUS] 12/12 (demandé) : mêmes couleurs que la liste des
        # mails de COURRIER : non lu = or #DAA520 texte noir, lu = #2a2a2a texte
        # blanc, survol = marron #CD853F texte noir
        if r.get("lu", True):
            fond, c_exp, c_sujet = "#2a2a2a", "white", "#cccccc"
        else:
            fond, c_exp, c_sujet = "#DAA520", "black", "#333333"
        carte.setStyleSheet(f"QFrame#carte{{background:{fond};border:none;"
                            "border-bottom:1px solid #3a3a3a;}"
                            "QLabel{border:none;background:transparent;"
                            "font-family:Verdana;font-size:11px;}"
                            f"QLabel#exp{{color:{c_exp};}} QLabel#sujet{{color:{c_sujet};}}")
        # [AGENDA-EMAILS-SANS-SURVOL] 12/12 : plus de marron au survol : après un
        # clic, COURRIER passe devant et l'agenda ne reçoit pas la sortie de la
        # souris → la carte restait marron et passait pour un non lu.
        v = QVBoxLayout(carte)
        v.setContentsMargins(6, 3, 6, 3)
        v.setSpacing(1)
        l1 = QLabel(f"<b>{_html.escape(heure)}&nbsp;&nbsp;{_html.escape(de)}</b>"
                    + ("&nbsp;&nbsp;📎" if r.get("a_pj") else ""))
        l2 = QLabel(_html.escape(r.get("sujet") or _T('(sans sujet)')))
        l1.setObjectName("exp")
        l2.setObjectName("sujet")
        l2.setWordWrap(True)
        v.addWidget(l1)
        v.addWidget(l2)
        carte.setToolTip(_TF('{0}\nClic : ouvrir le mail dans COURRIER', (bulle)))
        return carte

    def _carte_repos(self, matin, apres, d_iso):
        bg = self.f.base.couleur_repos()
        fg = couleur_texte_auto(bg)
        lib = self.f.base.libelle_repos() or _T('REPOS')
        carte = QFrame()
        carte.setObjectName("carte")
        carte.setStyleSheet(f"QFrame#carte{{background:#2e2e2e;border:1px solid #3a3a3a;"
                            f"border-left:8px solid {bg};}}"
                            "QLabel{color:white;border:none;background:transparent;"
                            "font-family:Verdana;font-weight:bold;font-size:11px;}")
        v = QVBoxLayout(carte)
        v.setContentsMargins(8, 5, 8, 5)
        v.setSpacing(2)
        # [AGENDA-FICHE-JOURNEE] 13/12 (demandé) : repos matin et après-midi = « journée »
        demis = ((True, _T('journée'), "J"),) if (matin and apres) else ((matin, _T('matin'), "M"), (apres, _T('après-midi'), "A"))
        for oui, nom, demi in demis:
            if oui:
                # [AGENDA-REPOS-HEURES]
                h = self.f.base.heures_repos(d_iso, demi)
                nom = ech_html(h) if h else nom
                v.addWidget(QLabel(f"<span style='color:white'>{nom}</span> "
                                   f"<span style='background:{bg};color:{fg}'>&nbsp;{ech_html(str(lib))}&nbsp;</span>"))
        return carte

    def _carte(self, l, choisie, repos=False):
        couleur = Rangement.couleur_carte(l) or "#555555"
        carte = _Carte(lambda double=False, l=l: (self.f.aller_au_jour(l["date"], l["id"]) if double
                                                    else self.f.selectionner(l["date"], l["id"])))
        carte.setObjectName("carte")
        bord = f"2px solid {OR}" if choisie else "1px solid #3a3a3a"
        carte.setStyleSheet(f"QFrame#carte{{background:#2e2e2e;border:{bord};border-left:8px solid {couleur};}}"
                            "QLabel{color:white;border:none;background:transparent;"
                            "font-family:Verdana;font-weight:bold;font-size:11px;}")  # [AGENDA-PLANNING-GRAS] 12/12
        v = QVBoxLayout(carte)
        v.setContentsMargins(8, 5, 8, 5)
        v.setSpacing(2)
        rien = True
        # [AGENDA-FICHE-JOURNEE] 13/12 (demandé) : même programme le matin et l'après-midi
        # (heure, texte, lieu, couleurs) → une seule ligne « journée »
        matin, aprem = ((Rangement.textes(l, x), Rangement.couleurs(l, x)) for x in ("M", "A"))
        demis = ((("M", _T('journée')),) if matin == aprem and any(matin[0])
                 else (("M", _T('matin')), ("A", _T('après-midi'))))
        for x, nom in demis:
            h, t, lieu = Rangement.textes(l, x)
            cloche = (cloche_du_son(Rangement.infos(l, x).get("son"))
                      if rappel_a_venir(self.f.base, l, x) else "")   # [AGENDA-CLOCHE]
            if not (h or t or lieu):
                continue
            rien = False
            fond = Rangement.fond(l, x)
            bg = fond or "#555555"
            fg = Rangement.couleur_texte(l, x) or ("#000000" if fond else couleur_texte_auto(bg))   # [AGENDA-COULEUR-TEXTE]
            # [AGENDA-FICHE-SANS-DEMI] 13/12 (demandé) : avec un horaire, les heures
            # suffisent (plus de « matin » / « après-midi » devant) ; sans horaire, inchangé
            q = QLabel(("" if h else f"<span style='color:white'>{nom}</span> ")
                       + f"<span style='background:{bg};color:{fg}'>&nbsp;{cloche}{ech_html(h + ' ') if h else ''}{ech_html(str(t))}&nbsp;</span>"
                       + (f" · {ech_html(str(lieu))}" if lieu else ""))
            q.setWordWrap(True)
            v.addWidget(q)
        # 17/12 (demandé) : rien d'écrit (couleurs ou compteurs seulement) : pas de carte,
        # « Rien de prévu » s'affiche à la place
        if rien:   # [AGENDA-FICHE-REPOS]
            carte.deleteLater()
            return None
        return carte


# ── [AGENDA-NOUVEL-EVENEMENT] fenêtre de saisie (comme les agendas habituels) ──
def _pastille(bg, taille=12):
    pm = QPixmap(taille, taille)
    pm.fill(QColor(0, 0, 0, 0))
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.setPen(QPen(QColor("#555555"), 1))
    p.setBrush(QColor(bg) if bg else QColor(0, 0, 0, 0))
    p.drawRoundedRect(QRectF(0.5, 0.5, taille - 1, taille - 1), 2, 2)
    p.end()
    return QIcon(pm)


class FenetreEvenement(QDialog):
    STYLE = ("QDialog{background:#2a2a2a;} QLabel{color:white;font-family:Verdana;font-size:11px;}"
             " QCheckBox{color:white;font-family:Verdana;font-size:11px;spacing:6px;}"
             " QCheckBox::indicator{width:13px;height:13px;border:1px solid #888;background:white;}"
             " QCheckBox::indicator:checked{background:#DAA520;border:1px solid #DAA520;}"
             " QComboBox, QLineEdit, QDateEdit, QPlainTextEdit{background:white;color:black;"
             " border:1px solid #888;font-family:Verdana;font-size:11px;padding:2px 3px;}"
             " QComboBox QAbstractItemView{background:white;color:black;"
             " selection-background-color:#A52A2A;selection-color:white;}"
             " QLineEdit:disabled, QComboBox:disabled{background:#8a8a8a;color:#444;}")

    def __init__(self, fenetre, d_iso, ancien=None, heure=None, compteur=None):
        super().__init__(fenetre)
        self.f = fenetre
        self.resultat = None
        self.ancien = ancien      # [AGENDA-MODIFIER-EVENEMENT] évènement à modifier (ou None)
        self.setWindowTitle(_T('MODIFIER TOUTE LA SÉRIE') if ancien and ancien.get("serie_entiere")
                            else _T("COPIER VERS D'AUTRES DATES") if ancien and ancien.get("copie")
                            else _T('MODIFIER LE REPOS') if ancien and ancien.get("repos")
                            else _T('CRÉER') if ancien and ancien.get("brouillon")
                            else _T('MODIFIER') if ancien else _T('NOUVEAU'))    # 12/12 (demandé)
        # 09/12 : ne bloque que l'agenda, pas COURRIER (application modale + agenda
        # réduit = fenêtre cachée et tout figé, plus rien ne se réaffichait)
        self.setWindowModality(Qt.WindowModality.WindowModal)
        self.setStyleSheet(self.STYLE + fenetre.style_scrollbar)
        self.setMinimumWidth(620)      # 10/12 : place pour les champs « Calculs »
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 12, 14, 12)
        lay.setSpacing(10)
        if ancien and ancien.get("copie"):        # [AGENDA-COPIER-EVENEMENT]
            aide = QLabel(_T("Choisissez la date de la copie (Du), ou une répétition\n(ex. « Chaque semaine » jusqu'au 31/12). L'évènement d'origine ne change pas."
))
            aide.setStyleSheet(f"color:{OR};font-weight:bold;")
            lay.addWidget(aide)
        if ancien and ancien.get("serie_entiere"):   # [AGENDA-MODIFIER-SERIE]
            nb = len({l["date"] for l, _d in cases_serie(fenetre.base, ancien.get("serie"))})
            aide = QLabel(_TF("Les changements s'appliquent aux {0} dates de la série.\nLes dates et la demi-journée de chaque évènement ne changent pas.", (nb)
))
            aide.setStyleSheet(f"color:{OR};font-weight:bold;")
            lay.addWidget(aide)

        g = QGridLayout()
        g.setHorizontalSpacing(8)
        g.setVerticalSpacing(7)
        lig = 0

        def ligne(texte, w, etendre=True):
            nonlocal lig
            g.addWidget(QLabel(texte), lig, 0)
            if etendre:
                g.addWidget(w, lig, 1, 1, 3)
            else:
                g.addWidget(w, lig, 1)
            lig += 1

        # Agenda : ceux du dossier AGENDAS (+ celui ouvert s'il est ailleurs)
        self.cb_agenda = QComboBox()
        chemins = []
        try:
            d = dossier_agendas(fenetre.dossier_app)
            chemins = [os.path.join(d, n) for n in sorted(os.listdir(d)) if n.lower().endswith(".json")]
        except OSError:
            pass
        courant = os.path.normcase(os.path.abspath(fenetre.base.chemin))
        if courant not in [os.path.normcase(os.path.abspath(c)) for c in chemins]:
            chemins.insert(0, fenetre.base.chemin)
        for c in chemins:
            self.cb_agenda.addItem(os.path.splitext(os.path.basename(c))[0], c)
            if os.path.normcase(os.path.abspath(c)) == courant:
                self.cb_agenda.setCurrentIndex(self.cb_agenda.count() - 1)
        self.cb_agenda.currentIndexChanged.connect(self._remplir_categories)
        # [AGENDA-LIGNE-AGENDA] 20/12 (demandé) : rien à choisir avec un seul agenda, ligne
        # absente ; elle revient seule dès qu'il y en a deux
        if self.cb_agenda.count() > 1:
            ligne(_T('Agenda :'), self.cb_agenda)
        else:
            self.cb_agenda.setParent(self)
            self.cb_agenda.hide()

        self.ed_titre = QLineEdit()
        self.ed_titre.setPlaceholderText(_T('NOUVEAU'))      # 12/12 (demandé)
        ligne(_T('Titre :'), self.ed_titre)
        self.ed_lieu = QLineEdit()
        ligne(_T('Lieu :'), self.ed_lieu)
        self.cb_cat = QComboBox()
        ligne(_T('Catégorie :'), self.cb_cat)
        self._remplir_categories()
        # [AGENDA-COULEUR-TEXTE] 10/12 (demandé) : couleur des caractères au choix
        self.cb_fg = QComboBox()
        self.cb_fg.setToolTip(_T("Couleur des caractères dans l'agenda"))      # 18/12 : sans « tableur »
        for nom, coul in ((_T('Sans couleur (automatique : noir ou blanc selon le fond)'), None),
                          (_T('Noir'), "#000000"), (_T('Blanc'), "#FFFFFF"), (_T('Autre couleur…'), "__autre__")):
            self.cb_fg.addItem(_pastille(coul if coul != "__autre__" else None), nom, coul)
        self._fg_index = 0
        self.cb_fg.activated.connect(self._choix_fg)
        ligne(_T('Couleur du texte :'), self.cb_fg)
        # [AGENDA-GRAS] 10/12 (demandé)
        self.ck_gras = QCheckBox(_T('Gras'))
        self.ck_gras.setChecked(True)
        self.ck_gras.setToolTip(_T("Caractères gras dans l'agenda"))
        g.addWidget(self.ck_gras, lig, 1, 1, 3)
        lig += 1
        # [AGENDA-TAILLE-EVENEMENT] 10/12 (demandé) : taille des caractères de la case ;
        # le dernier choix reste pour les évènements suivants tant qu'on n'en change pas
        self.cb_taille = QComboBox()
        self.cb_taille.setToolTip(_T("Taille des caractères dans la case de l'évènement\n(gardée pour les évènements suivants tant qu'on n'en change pas)"
))
        for t in TAILLES_EVENEMENT:
            self.cb_taille.addItem(str(t), t)
        self._mettre_taille(getattr(fenetre, "taille_evenement", TAILLE_EVENEMENT_DEFAUT))
        self._taille_choisie = False
        self.cb_taille.activated.connect(lambda _i: setattr(self, "_taille_choisie", True))
        ligne(_T('Taille du texte :'), self.cb_taille, etendre=False)

        self.ck_journee = QCheckBox(_T('Toute la journée'))
        self.ck_journee.toggled.connect(self._maj_journee)
        # [AGENDA-EVENEMENT-JOURNEE] 12/12 (demandé) : à côté, la case « Évènement »
        self.ck_evenement = QCheckBox(_T('Évènement'))
        self.ck_evenement.setToolTip(_T("Affiché en haut du jour, dans la bande « journée »\n(anniversaire, salon, course…), avec ou sans heure ;\nécrit sur une ligne ajoutée sous le jour, pas sur l'emploi du temps"

))
        hjo = QHBoxLayout()
        hjo.setSpacing(24)
        hjo.addWidget(self.ck_journee)
        hjo.addWidget(self.ck_evenement)
        hjo.addStretch(1)
        g.addLayout(hjo, lig, 1, 1, 3)
        lig += 1

        # 09/12 (demandé) : heures vides au départ
        d0 = date.fromisoformat(d_iso)
        # [AGENDA-NOUVEAU-CRENEAU] 10/12 (demandé) : tranche horaire double-cliquée
        # = début déjà écrit ; fin laissée vide (10/12, demandé)
        if heure is not None and heure != "J" and not ancien:
            self.de_du, self.cb_h_du = self._date(d0), self._heure(heure)
            self.de_au, self.cb_h_au = self._date(d0), self._heure(None)
        else:
            self.de_du, self.cb_h_du = self._date(d0), self._heure(None)
            self.de_au, self.cb_h_au = self._date(d0), self._heure(None)
        for texte, de, cb in ((_T('Du :'), self.de_du, self.cb_h_du), (_T('Au :'), self.de_au, self.cb_h_au)):
            g.addWidget(QLabel(texte), lig, 0)
            g.addWidget(de, lig, 1)
            g.addWidget(cb, lig, 2)
            lig += 1
        # le début change → la fin suit (même durée), comme la chaîne des agendas habituels
        self._duree, self._jours = None, 0
        self.de_du.dateChanged.connect(self._debut_change)
        self.cb_h_du.textChanged.connect(self._debut_change)
        self.de_au.dateChanged.connect(self._fin_change)
        self.cb_h_au.textChanged.connect(self._fin_change)
        for cb in (self.cb_h_du, self.cb_h_au):
            cb.textChanged.connect(self._heure_tapee)

        self.cb_rep = QComboBox()
        for cle, nom in REPETITIONS:
            self.cb_rep.addItem(nom, cle)
        self.lbl_jusqu = QLabel(_T("jusqu'au :"))
        self.de_jusqu = self._date(date(d0.year, 12, 31))
        g.addWidget(QLabel(_T('Répétition :')), lig, 0)
        g.addWidget(self.cb_rep, lig, 1)
        hj = QHBoxLayout()
        hj.addWidget(self.lbl_jusqu)
        hj.addWidget(self.de_jusqu, 1)
        g.addLayout(hj, lig, 2, 1, 2)
        lig += 1
        self.cb_rep.currentIndexChanged.connect(self._maj_rep)

        # [AGENDA-ALARME] 14/12/2026 (demandé) : pop-up de COURRIER avant le rendez-vous
        # 16/12/2026 (demandé) : « Alarme » retirée, même présentation que TÂCHES et NOTES :
        # [CASE-RAPPEL] 20/12/2026 (demandé) : case « Rappel » au lieu de « Aucun rappel » ;
        # pas cochée = délai et son cachés
        self.ck_rappel = QCheckBox(_T('Rappel'))
        self.ck_rappel.setToolTip(_T("Cocher pour être prévenu avant l'évènement"))
        g.addWidget(self.ck_rappel, lig, 1, 1, 3)
        lig += 1
        self.bloc_son = QWidget()
        self.cb_rappel = QComboBox()
        for m, nom in DELAIS_RAPPEL:
            self.cb_rappel.addItem(nom, m)
        self.cb_rappel.setToolTip(_T("COURRIER affiche une fenêtre avant l'évènement ;\nsans heure de début, le rappel se compte à partir de 9 h ce jour-là"
))
        # [AGENDA-RAPPEL-CHAQUE-JOUR] montrée seulement quand l'évènement couvre plusieurs jours
        self.ck_rappel_jours = QCheckBox(_T('Prévenir chaque jour'))
        self.ck_rappel_jours.setToolTip(_T("Cochée : un rappel chaque jour de l'évènement ;\ndécochée : un seul rappel, le premier jour"
))
        self._rappel_jours_choisi = False
        self.ck_rappel_jours.clicked.connect(lambda _=False: setattr(self, "_rappel_jours_choisi", True))
        g.addWidget(self.ck_rappel_jours, lig, 2, 1, 2)
        self.lbl_rappel = QLabel(_T('Rappel :'))
        g.addWidget(self.lbl_rappel, lig, 0)
        g.addWidget(self.cb_rappel, lig, 1)
        lig += 1
        self.ck_rappel.toggled.connect(self._maj_rappel)
        for sig in (self.cb_rep.currentIndexChanged, self.de_du.dateChanged, self.de_au.dateChanged):
            sig.connect(self._maj_rappel)
        self._maj_rappel()
        # [AGENDA-SON]
        son = lire_son_agenda(fenetre.dossier_app)
        self.ck_son = QCheckBox(_T('Son de rappel :'))
        self.ck_son.setToolTip(_T('Son du rappel de ce rendez-vous'))
        self.ed_son = QLineEdit(son["chemin"])
        self.ed_son.setPlaceholderText(_T('Aucun fichier sélectionné'))
        hs = QHBoxLayout(self.bloc_son)
        hs.setContentsMargins(0, 0, 0, 0)
        hs.setSpacing(8)
        hs.addWidget(self.ck_son)
        hs.addWidget(self.ed_son, 1)
        for texte, bulle, slot in ((_T(' Fichier '), _T('Choisir un fichier son (.wav)'), self._choisir_son),
                                   (" ▶ ", _T('Écouter'), self._ecouter_son)):
            b = QPushButton(texte)
            b.setStyleSheet(fenetre.style_bouton)
            b.setToolTip(bulle)
            b.setAutoDefault(False)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(lambda _=False, s=slot: s())
            hs.addWidget(b)
        g.addWidget(self.bloc_son, lig, 0, 1, 4)
        lig += 1

        # [AGENDA-CALCULS-EVENEMENT] 10/12 (demandé) : l'évènement participe aux
        # calculs : un champ par colonne de calcul (HEURES, C, FRAIS…), vide = rien.
        # Écrit sur la ligne de l'évènement (chaque jour s'il en couvre plusieurs).
        self.ed_calculs = {}
        gc = QGridLayout()
        gc.setHorizontalSpacing(6)
        gc.setVerticalSpacing(5)
        k = 0
        for col, _ in COMPTEURS:
            if COMPTEURS_MASQUES:      # [MODE-AGENDA]
                continue
            ed = QLineEdit()
            ed.setFixedWidth(70)
            ed.setToolTip(_T('Nombre pour ce compteur (ex. 1 = journée, 0,5 = demi-journée) ; vide = rien'))
            self.ed_calculs[col] = ed
            gc.addWidget(QLabel(titre_compteur(fenetre.base.donnees, col) + " :"), k // 3, (k % 3) * 2,
                         Qt.AlignmentFlag.AlignRight)
            gc.addWidget(ed, k // 3, (k % 3) * 2 + 1)
            k += 1
        if self.ed_calculs:
            gc.setColumnStretch(6, 1)
            # [AGENDA-COMPTEURS-SANS-TABLEUR] 17/12 (demandé) : « Compteurs », comme RÉGLAGES
            g.addWidget(QLabel(_T('Compteurs :')), lig, 0, Qt.AlignmentFlag.AlignTop)
            g.addLayout(gc, lig, 1, 1, 3)
            lig += 1
        g.setColumnStretch(3, 1)
        lay.addLayout(g)

        lay.addWidget(QLabel(_T('Description :')))
        self.ed_desc = QPlainTextEdit()
        self.ed_desc.setMinimumHeight(110)
        lay.addWidget(self.ed_desc, 1)
        # [AGENDA-DESC-PLAGE] 10/12 (demandé) : au choix, la description s'affiche
        # dans la case de l'évènement (JOUR, SEMAINE, MOIS…), sous le titre
        self.ck_desc_plage = QCheckBox(_T('Afficher la description dans la plage horaire'))
        self.ck_desc_plage.setToolTip(_T("La description s'écrit dans la case de l'évènement, sous le titre"))
        lay.addWidget(self.ck_desc_plage)

        self.lbl_err = QLabel()
        self.lbl_err.setStyleSheet(f"color:{OR};font-weight:bold;")
        lay.addWidget(self.lbl_err)
        bas = QHBoxLayout()
        if partage_possible(fenetre):             # [PARTAGE-ELEMENT]
            boutons = [(_T('PARTAGER'), _T('Envoyer une copie de cet évènement, par WhatsApp par exemple'), self._partager)]
            if not ancien and heure is None and compteur is None:
                boutons.append((_T('IMPORTER UN PARTAGE'), _T("Ajouter ce qu'une autre personne vous a partagé"), self._importer))
            for texte, bulle, action in boutons:
                b = QPushButton(texte)
                b.setStyleSheet(fenetre.style_bouton)
                b.setToolTip(bulle)
                b.setAutoDefault(False)
                b.setCursor(Qt.CursorShape.PointingHandCursor)
                b.clicked.connect(lambda _=False, a=action: a())
                bas.addWidget(b)
        bas.addStretch(1)
        b_ok = QPushButton(_T('ENREGISTRER ET FERMER'))
        b_ok.setStyleSheet(fenetre.style_jaune)
        b_ok.setDefault(True)
        b_ok.clicked.connect(self._valider)
        b_non = QPushButton(_T('ANNULER', 'CANCEL'))
        b_non.setStyleSheet(fenetre.style_bouton)
        b_non.clicked.connect(self.reject)
        for b in (b_ok, b_non):
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            bas.addWidget(b)
        lay.addLayout(bas)
        # [champs rognés sur petit écran] : la hauteur voulue, padding compris
        for type_w in (QComboBox, QLineEdit, QDateEdit):
            for w in self.findChildren(type_w):
                w.setMinimumHeight(w.sizeHint().height())
        if ancien and ancien.get("serie_entiere"):
            # [AGENDA-MODIFIER-SERIE] chaque date garde sa place : agenda, dates,
            # journée et répétition ne se changent pas ici
            for w in (self.cb_agenda, self.de_du, self.de_au, self.cb_rep, self.de_jusqu,
                      self.ck_journee, self.ck_evenement):
                w.setEnabled(False)
                w.setToolTip(_T('Non modifiable pour toute la série\n(supprimez la série et recréez-la pour changer les dates)'
))
        if ancien:
            self._preremplir(ancien)
        elif heure == "J":                    # [AGENDA-DBLCLIC-JOURNEE]
            self.ck_journee.setChecked(True)
        self._maj_journee()
        self._maj_rep()
        self.ed_titre.setFocus()
        # [AGENDA-GLISSER-COMPTEUR] 17/12 (demandé) : carte glissée sur un jour (ou clic
        # droit) : titre = nom du compteur, curseur dans sa case (la valeur se tape)
        if compteur and not ancien:
            e_n = next((x for x in compteurs_de(fenetre.base.donnees) if x["col"] == compteur), None)
            self.ed_titre.setText(e_n["nom"] if e_n else titre_compteur(fenetre.base.donnees, compteur))
            # 17/12 (demandé, 2e) : catégorie = couleur de la carte, couleur du texte
            # = celle de la carte ; le curseur dans l'heure de début
            e_c = next((x for x in compteurs_de(fenetre.base.donnees) if x["col"] == compteur), None)
            if e_c:
                bg = e_c["bg"]
                i = next((k for k in range(self.cb_cat.count())
                          if str(self.cb_cat.itemData(k) or "").upper() == bg.upper()), -1)
                if i < 0 and bg.upper() not in ("#FFFFFF", VERT_NEUTRE) and not est_sans_couleur(bg):
                    self.cb_cat.addItem(_pastille(bg), bg, bg)
                    i = self.cb_cat.count() - 1
                if i >= 0:
                    self.cb_cat.setCurrentIndex(i)
                    # 18/12 (demandé) : la catégorie donne le lettrage du titre (ex. CONGÉS)
                    nom_cat = self.cb_cat.itemText(i).strip()
                    if nom_cat and nom_cat.upper() != bg.upper():
                        self.ed_titre.setText(nom_cat)
                fg = e_c["fg"].upper()
                if not est_sans_couleur(bg) and fg != ("#FFFFFF" if couleur_texte_auto(bg) == "#FFFFFF" else "#000000"):
                    self._fg_index = self._index_fg(fg)
                    self.cb_fg.setCurrentIndex(self._fg_index)
            self.cb_h_du.setFocus()

    def _preremplir(self, ev):
        """[AGENDA-MODIFIER-EVENEMENT] les champs repris de l'évènement cliqué ;
        changer d'agenda déplace l'évènement dans l'autre (10/12, demandé)."""
        self.ed_titre.setText(ev["titre"])
        self.ed_lieu.setText(ev["lieu"])
        i = self.cb_cat.findData(ev["bg"])
        if i < 0 and ev["bg"] and ev["bg"].upper() not in ("#FFFFFF", VERT_NEUTRE):
            self.cb_cat.addItem(_pastille(ev["bg"]), ev["bg"], ev["bg"])
            i = self.cb_cat.count() - 1
        self.cb_cat.setCurrentIndex(max(i, 0))
        # [AGENDA-COULEUR-TEXTE] la couleur que donnerait « Automatique » reste « Automatique »
        fg = (ev.get("fg_case") or "").upper()
        if fg and fg != ("#FFFFFF" if couleur_texte_auto(ev["bg"]) == "#FFFFFF" else "#000000"):
            self._fg_index = self._index_fg(fg)
            self.cb_fg.setCurrentIndex(self._fg_index)
        self.ck_gras.setChecked(bool(ev.get("gras", True)))      # [AGENDA-GRAS]
        self.ck_evenement.setChecked(bool(ev.get("evenement")))   # [AGENDA-EVENEMENT-JOURNEE]
        for w in (self.cb_h_du, self.cb_h_au, self.de_au):
            w.blockSignals(True)
        if ev["demi"] == "J" and ev["deb"] is None:
            self.ck_journee.setChecked(True)
        else:
            # [AGENDA-HEURE-TAPEE] on remet les heures telles qu'elles sont écrites dans la case
            morceaux = re.split(r"\s*[-–à]\s*", str(ev.get("heure") or "").strip(), maxsplit=1)
            if ev["deb"] is not None:
                t = morceaux[0] if lire_heure_saisie(morceaux[0]) == ev["deb"] else ""
                self.cb_h_du.setText(t or fmt_heure(ev["deb"] % (24 * 60)))
            if ev["fin"] is not None and ev["deb"] is not None and ev["fin"] > ev["deb"]:
                t = morceaux[1] if len(morceaux) > 1 and lire_heure_saisie(morceaux[1]) == ev["fin"] else ""
                self.cb_h_au.setText(t or fmt_heure(ev["fin"] % (24 * 60)))
        for w in (self.cb_h_du, self.cb_h_au, self.de_au):
            w.blockSignals(False)
        self._fin_change()
        self.ed_desc.setPlainText(ev.get("desc") or "")
        self.ck_desc_plage.setChecked(bool(ev.get("desc_plage")))     # [AGENDA-DESC-PLAGE]
        m = ev.get("rappel")                                          # [AGENDA-ALARME]
        sans = m is None or m < 0
        self.ck_rappel.setChecked(not sans)
        if not sans:
            if self.cb_rappel.findData(m) < 0:      # délai venu d'ailleurs : gardé tel quel
                self.cb_rappel.addItem(_TF('{0} minutes avant', (m)), m)
            self.cb_rappel.setCurrentIndex(self.cb_rappel.findData(m))
        if ev.get("son"):                                             # [AGENDA-SON-PAR-RAPPEL]
            self.ck_son.setChecked(True)
            self.ed_son.setText(ev["son"])
        if ev.get("taille"):                                          # [AGENDA-TAILLE-EVENEMENT]
            self._mettre_taille(ev["taille"])
        for col, ed in self.ed_calculs.items():
            v = (ev.get("calculs") or {}).get(col)
            ed.setText(fmt_nombre(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else "")

    def _maj_rappel(self, *_):
        """[AGENDA-RAPPEL-CHAQUE-JOUR] case proposée pour « Chaque jour » (cochée d'office)
        et pour un évènement du … au … (décochée d'office) ; un choix fait à la main reste."""
        avec = self.ck_rappel.isChecked()
        for w in (self.lbl_rappel, self.cb_rappel, self.bloc_son):      # [CASE-RAPPEL]
            w.setVisible(avec)
        quotidien = self.cb_rep.currentData() == "j"
        self.ck_rappel_jours.setVisible(avec and (quotidien or self._qd(self.de_au) > self._qd(self.de_du)))
        if not self._rappel_jours_choisi:
            self.ck_rappel_jours.setChecked(quotidien)

    # ── [AGENDA-SON] ──
    def _choisir_son(self):
        from PySide6.QtWidgets import QFileDialog
        chemin, _ = QFileDialog.getOpenFileName(
            self, _T('Choisir un son'), os.path.dirname(self.ed_son.text()) or self.f.dossier_app,
            _T('Fichiers son (*.wav)'))
        if chemin:
            self.ed_son.setText(chemin)

    def _ecouter_son(self):
        courrier = getattr(self.f, "_parent_courrier", None)
        chemin = self.ed_son.text().strip()
        if os.path.exists(chemin) and hasattr(courrier, "outils_notes"):
            try:
                courrier.outils_notes()["jouer_fichier_son"](chemin)
            except Exception:
                pass

    def _mettre_taille(self, t):
        """[AGENDA-TAILLE-EVENEMENT] sélectionne la taille t (ajoutée si absente de la liste)."""
        try:
            t = int(t)
        except (TypeError, ValueError):
            t = TAILLE_EVENEMENT_DEFAUT
        i = self.cb_taille.findData(t)
        if i < 0:
            self.cb_taille.addItem(str(t), t)
            i = self.cb_taille.count() - 1
        self.cb_taille.setCurrentIndex(i)

    def _index_fg(self, coul):
        """[AGENDA-COULEUR-TEXTE] ligne de la liste pour cette couleur (ajoutée au besoin)."""
        coul = coul.upper()
        for i in range(self.cb_fg.count()):
            d = self.cb_fg.itemData(i)
            if d and d != "__autre__" and d.upper() == coul:
                return i
        self.cb_fg.insertItem(self.cb_fg.count() - 1, _pastille(coul), coul, coul)
        return self.cb_fg.count() - 2

    def _choix_fg(self, i):
        if self.cb_fg.itemData(i) == "__autre__":
            q = QColorDialog.getColor(QColor("#000000"), self, _T('Couleur du texte'))
            if not q.isValid():
                self.cb_fg.setCurrentIndex(self._fg_index)
                return
            i = self._index_fg(q.name())
            self.cb_fg.setCurrentIndex(i)
        self._fg_index = i

    def _date(self, d):
        de = QDateEdit(QDate(d.year, d.month, d.day))
        de.setCalendarPopup(True)
        de.setDisplayFormat("dd/MM/yyyy")
        de.setMinimumWidth(120)
        habiller_calendrier(de)
        return de

    def _heure(self, mn):
        # 09/12 (demandé) : saisie libre, sans liste par demi-heure : 9, 09:00, 9.00, 9.15, 9.50, 9h50…
        ed = QLineEdit("" if mn is None else fmt_heure(mn % (24 * 60)))
        ed.setToolTip(_T('Heure libre : 9, 09:00, 9.00, 9.15, 9h50… Fin à minuit : 0 ou 24'))
        ed.setMaximumWidth(90)
        return ed

    def _remplir_categories(self):
        chemin = self.cb_agenda.currentData()
        if os.path.normcase(os.path.abspath(chemin)) == os.path.normcase(os.path.abspath(self.f.base.chemin)):
            palette = self.f.base.donnees.get("palette", [])
        else:
            try:
                with open(chemin, "r", encoding="utf-8") as fic:
                    palette = json.load(fic).get("palette", [])
            except Exception:
                palette = []
        avant = self.cb_cat.currentData()
        self.cb_cat.clear()
        self.cb_cat.addItem(_pastille(None), _T('Aucune'), None)
        for e in palette:
            if e.get("bg"):
                self.cb_cat.addItem(_pastille(e["bg"]), e.get("nom") or e["bg"], e["bg"])
        i = self.cb_cat.findData(avant)
        self.cb_cat.setCurrentIndex(max(i, 0))

    @staticmethod
    def _qd(de):
        q = de.date()
        return date(q.year(), q.month(), q.day())

    def _dt(self, de, cb, defaut):
        mn = lire_heure_saisie(cb.text())
        if mn is None or self.ck_journee.isChecked():
            mn = defaut
        return datetime.combine(self._qd(de), datetime.min.time()) + timedelta(minutes=mn)

    def _debut_dt(self):
        return self._dt(self.de_du, self.cb_h_du, 0)

    def _fin_dt(self):
        return self._dt(self.de_au, self.cb_h_au, 0)

    def _debut_change(self, *_):
        """Le début change → la fin suit : même nombre de jours, et même durée
        si les deux heures sont écrites."""
        h_du, h_au = lire_heure_saisie(self.cb_h_du.text()), lire_heure_saisie(self.cb_h_au.text())
        for w in (self.de_au, self.cb_h_au):
            w.blockSignals(True)
        if (self._duree is not None and h_du is not None and h_au is not None
                and not self.ck_journee.isChecked()):
            fin = self._debut_dt() + self._duree
            self.de_au.setDate(QDate(fin.year, fin.month, fin.day))
            self.cb_h_au.setText(fmt_heure(fin.hour * 60 + fin.minute))
        else:
            fin = self._qd(self.de_du) + timedelta(days=self._jours)
            self.de_au.setDate(QDate(fin.year, fin.month, fin.day))
        for w in (self.de_au, self.cb_h_au):
            w.blockSignals(False)

    def _fin_change(self, *_):
        self._jours = max(0, (self._qd(self.de_au) - self._qd(self.de_du)).days)
        if (lire_heure_saisie(self.cb_h_du.text()) is not None
                and lire_heure_saisie(self.cb_h_au.text()) is not None):
            d = self._fin_dt() - self._debut_dt()
            if d.total_seconds() >= 0:
                self._duree = d

    def _maj_journee(self, *_):
        # 10/12 (demandé) : heures jamais grisées ; cocher « Toute la journée »
        # les vide, taper une heure la décoche
        if self.ck_journee.isChecked():
            for cb in (self.cb_h_du, self.cb_h_au):
                cb.blockSignals(True)
                cb.clear()
                cb.blockSignals(False)

    def _heure_tapee(self, texte):
        if texte.strip() and self.ck_journee.isChecked():
            self.ck_journee.blockSignals(True)
            self.ck_journee.setChecked(False)
            self.ck_journee.blockSignals(False)

    def _maj_rep(self, *_):
        rep = bool(self.cb_rep.currentData())
        self.lbl_jusqu.setVisible(rep)
        self.de_jusqu.setVisible(rep)

    # ── [PARTAGE-ELEMENT] ──
    def _partager(self):
        """Ce qui est à l'écran, enregistré ou non ; « toute la série » : avec toutes ses dates."""
        ev = self._lire_formulaire()
        if ev is None:
            return
        self.lbl_err.setText("")
        element = {"genre": "evenement", "titre": ev["titre"], "lieu": ev["lieu"], "desc": ev["desc"],
                   "du": ev["du"].isoformat(), "au": ev["au"].isoformat(), "journee": ev["journee"],
                   "deb": _hhmm(ev["deb"]), "fin": _hhmm(ev["fin"]), "rep": ev["rep"] or "",
                   "jusqu": ev["jusqu"].isoformat() if ev["rep"] else "", "exceptions": [], "rappel": ev["rappel"]}
        if self.ancien and self.ancien.get("serie_entiere"):
            dates = dates_de_serie(self.f.base, self.ancien.get("serie"))
            if dates is None:
                self.lbl_err.setText(_T("Les dates de cette série n'ont pas toutes les mêmes heures : partagez-les une par une."))
                return
            element.update(dates)
        self.lbl_err.setText(partager_de_l_agenda(self.f, self, element))

    def _importer(self):
        message = importer_dans_l_agenda(self.f, self)
        if not message:
            return
        self.f.lbl_bas.setText(message)
        if self.ed_titre.text().strip() or self.ed_lieu.text().strip() or self.ed_desc.toPlainText().strip():
            self.lbl_err.setText(message)          # saisie commencée : elle reste ouverte
        else:
            self.reject()

    def _valider(self):
        resultat = self._lire_formulaire()
        if resultat is None:
            return
        self.resultat = resultat
        # [AGENDA-TAILLE-EVENEMENT] taille changée à la main = nouvelle taille par défaut
        if self._taille_choisie:
            self.f.taille_evenement = self.cb_taille.currentData()
        ecrire_son_agenda(self.f.dossier_app, {"actif": False,       # [AGENDA-SON] dernier fichier
                                               "chemin": self.ed_son.text().strip()})
        self.accept()

    def _lire_formulaire(self):
        """L'évènement écrit dans la fenêtre, ou None (la raison est affichée)."""
        titre, lieu = self.ed_titre.text().strip(), self.ed_lieu.text().strip()
        if not (titre or lieu):
            self.lbl_err.setText(_T('Écrivez au moins un titre (ou un lieu).'))
            self.ed_titre.setFocus()
            return
        calculs = {}
        for col, ed in self.ed_calculs.items():
            t = ed.text().strip().replace(" ", "").replace(",", ".")
            if not t:
                calculs[col] = None
                continue
            try:
                n = float(t)
            except ValueError:
                self.lbl_err.setText(_TF("Compteurs : « {0} » n'est pas un nombre.", (ed.text())))
                ed.setFocus()
                return
            calculs[col] = int(n) if n.is_integer() else n
        du, au = self._qd(self.de_du), self._qd(self.de_au)
        journee = self.ck_journee.isChecked()
        deb = fin = None
        if journee:
            if au < du:
                self.lbl_err.setText(_T('La date de fin est avant la date de début.'))
                return
        else:
            # heures facultatives : vides = rendez-vous sans heure (case « heure » vide)
            t_deb, t_fin = self.cb_h_du.text().strip(), self.cb_h_au.text().strip()
            deb, fin = lire_heure_saisie(t_deb), lire_heure_saisie(t_fin)
            # [AGENDA-FIN-MINUIT] 20/12 (demandé) : fin à minuit (0, 00.00, 0h, 24, 24.00…) = fin
            # de la journée, gardée « 23.59 » (un jour n'a pas de 24 h, ici comme sur le téléphone) ;
            # « 0 » avec la date du lendemain : le même minuit
            if deb is not None:
                if re.fullmatch(r"24(?:[:h.,]?(?:00?)?)?", t_fin.lower().replace(" ", "")):
                    fin, t_fin = 23 * 60 + 59, "23.59"
                elif fin == 0 and au >= du:
                    if au > du:
                        au -= timedelta(days=1)
                    fin, t_fin = 23 * 60 + 59, "23.59"
            if (t_deb and deb is None) or (t_fin and fin is None):
                self.lbl_err.setText(_T('Heure illisible : écrivez par exemple 9, 9.50 ou 14h15.'))
                return
            if deb is None and fin is not None:
                self.lbl_err.setText(_T("Indiquez aussi l'heure de début."))
                return
            if au < du or (deb is not None and fin is not None and (au, fin) <= (du, deb)):
                self.lbl_err.setText(_T('La fin doit venir après le début.'))
                return
        rep = self.cb_rep.currentData()
        jusqu = self._qd(self.de_jusqu)
        if rep and jusqu < du:
            self.lbl_err.setText(_T("La date « jusqu'au » est avant le début."))
            return
        return {"chemin": self.cb_agenda.currentData(), "titre": titre, "lieu": lieu,
                         "bg": self.cb_cat.currentData(), "journee": journee, "du": du, "au": au,
                         "fg": self.cb_fg.currentData(),          # [AGENDA-COULEUR-TEXTE] None = auto
                         "gras": self.ck_gras.isChecked(),        # [AGENDA-GRAS]
                         "evenement": self.ck_evenement.isChecked(),   # [AGENDA-EVENEMENT-JOURNEE]
                         "deb": deb, "fin": fin, "rep": rep, "jusqu": jusqu,
                         # [AGENDA-HEURE-TAPEE] le texte tapé, écrit tel quel dans la case
                         "t_deb": "" if journee else self.cb_h_du.text().strip(),
                         "t_fin": "" if journee else t_fin,
                         "desc": self.ed_desc.toPlainText().strip(),
                         "desc_plage": self.ck_desc_plage.isChecked(),     # [AGENDA-DESC-PLAGE]
                         "son": self.ed_son.text().strip() if self.ck_son.isChecked() else "",
                         "rappel_jours": self.ck_rappel_jours.isChecked(),   # [AGENDA-RAPPEL-CHAQUE-JOUR]
                         "rappel": self.cb_rappel.currentData() if self.ck_rappel.isChecked() else -1,
                         "taille": self.cb_taille.currentData(),        # [AGENDA-TAILLE-EVENEMENT]
                         "calculs": calculs,
                         # sans heure : l'après-midi modifié reste l'après-midi
                         "demi": (self.ancien["demi"] if self.ancien and self.ancien["demi"] in "MA"
                                  and deb is None and not journee else None),
                         "serie": datetime.now().strftime("%Y%m%d%H%M%S%f")}


# ── [AGENDA-COMPTEURS-SANS-TABLEUR] 17/12/2026 (demandé) : les compteurs sans la
# vue TABLEUR. Les nombres restent rangés dans les colonnes de compteurs des
# lignes (rien ne change pour le tableur, l'export .xlsx ni le téléphone) :
#  - fiche du jour : clic sur un compteur = sa valeur pour ce jour, écrite sur la
#    ligne du jour (celle qui porte la date) ; les évènements gardent la leur ;
#  - carte du haut : clic = liste des jours comptés dans l'année, par mois.

# ── [MODE-AGENDA] 17/12/2026 (demandé) : le bouton MODE de COURRIER peut cacher
# les compteurs et les onglets TÂCHES / NOTES. Caché = seul l'affichage change.
# [SANS-TABLEUR] 22/12/2026 (demandé) : l'ancienne vue TABLEUR est retirée du code,
# remplacée par PLANNING. Un double-clic sur un jour ouvre la vue JOUR.
COMPTEURS_MASQUES = False     # 17/12 (demandé) : case COMPTEURS du MODE


def _bulle_jour(annee=False):
    return _T('Clic : fiche du jour · double-clic : vue JOUR') + (_T(' de ce jour.') if annee else "")


def _ligne_principale(base, d_iso):
    """La ligne qui porte la date du jour (la première sinon)."""
    lignes = base.lignes_jour(d_iso)
    for l in lignes:
        if Rangement.du_jour(l):
            return l
    return lignes[0] if lignes else None


def _resume_ligne(l, col=None):
    """Ce qui est écrit sur la ligne (titres ou lieux du matin et de l'après-midi).
    [AGENDA-RECAP-DEMI] 20/12 (demandé) : avec col, seulement l'évènement qui porte le
    nombre de ce compteur (avant : celui de l'après-midi affichait aussi celui du
    matin), comme sur le téléphone ; les deux s'ils en ont chacun une part."""
    demis = ("M", "A")
    if col is not None and _partagee(l):
        demis = tuple(x for x in demis if _nombre_demi(l, x, col)) or demis
    morceaux = []
    for x in demis:
        _h, titre, lieu = Rangement.textes(l, x)
        t = titre or lieu
        if t and t not in morceaux:
            morceaux.append(t)
    return " · ".join(morceaux)


class FenetreValeurCompteur(QDialog):
    """Valeur d'un compteur pour un jour (fiche du jour)."""

    def __init__(self, fenetre, d_iso, col):
        super().__init__(fenetre)
        self.f, self.col = fenetre, col
        self.valeur = None
        d = date.fromisoformat(d_iso)
        nom = titre_compteur(fenetre.base.donnees, col)
        self.setWindowTitle(_TF('{0} : {1} {2} {3}', (nom), (d.day), (MOIS[d.month - 1].lower()), (d.year)))
        self.setWindowModality(Qt.WindowModality.WindowModal)
        self.setStyleSheet(FenetreEvenement.STYLE)
        self.setMinimumWidth(380)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 12, 14, 12)
        lay.setSpacing(8)
        princ = _ligne_principale(fenetre.base, d_iso)
        autres = [l for l in fenetre.base.lignes_jour(d_iso)
                  if l is not princ and Rangement.nombre(l, col)]
        lay.addWidget(QLabel(_TF('{0} du {1} {2} {3} {4} :', (nom), (JOURS[d.weekday()].lower()), (d.day), (MOIS[d.month - 1].lower()), (d.year)
)))
        self.ed = QLineEdit(fmt_nombre(Rangement.nombre(princ, col)) if princ else "")
        self.ed.setToolTip(_T('Un nombre (ex. 1, 0,5, 3,25) ; vide = rien'))
        self.ed.setMinimumHeight(self.ed.sizeHint().height())
        self.ed.selectAll()
        lay.addWidget(self.ed)
        if autres:
            det = "\n".join(f"  • {_resume_ligne(l, col) or _T('ligne sans titre')} : {fmt_nombre(Rangement.nombre(l, col))}"
                            for l in autres)
            q = QLabel(_TF("En plus, déjà compté par les évènements du jour\n(à modifier dans l'évènement) :\n{0}", (det)
))
            q.setStyleSheet("color:#CCCCCC;")
            lay.addWidget(q)
        self.lbl_err = QLabel()
        self.lbl_err.setStyleSheet(f"color:{OR};font-weight:bold;")
        lay.addWidget(self.lbl_err)
        bas = QHBoxLayout()
        bas.addStretch(1)
        b_ok = QPushButton(_T('ENREGISTRER'))
        b_ok.setStyleSheet(fenetre.style_jaune)
        b_ok.setDefault(True)
        b_ok.clicked.connect(self._valider)
        b_non = QPushButton(_T('ANNULER', 'CANCEL'))
        b_non.setStyleSheet(fenetre.style_bouton)
        b_non.clicked.connect(self.reject)
        for b in (b_ok, b_non):
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            bas.addWidget(b)
        lay.addLayout(bas)
        self.ed.setFocus()

    def _valider(self):
        v = lire_nombre(self.ed.text())
        if isinstance(v, str):
            self.lbl_err.setText(_TF("« {0} » n'est pas un nombre.", (self.ed.text().strip())))
            self.ed.setFocus()
            return
        self.valeur = v
        self.accept()


class FenetreListeCompteur(QDialog):
    """Jours comptés dans un compteur, pour une année, rangés par mois.
    [AGENDA-LISTE-COMPTEUR-LIBRE] 22/12/2026 (demandé) : ne bloque plus l'agenda, pour
    vérifier dans les deux à la fois ; une seule fenêtre, qui suit les modifications."""

    def __init__(self, fenetre, col, an):
        super().__init__(fenetre)
        self.f, self.col, self.an = fenetre, col, an
        self.setModal(False)
        self.setStyleSheet(FenetreEvenement.STYLE + fenetre.style_scrollbar)
        self.resize(560, 620)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 12, 14, 12)
        lay.setSpacing(8)
        haut = QHBoxLayout()
        self.b_prec = QPushButton("◀")
        self.b_suiv = QPushButton("▶")
        self.lbl_titre = QLabel()
        self.lbl_titre.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_titre.setStyleSheet(f"color:{OR};font-size:15px;font-weight:bold;")
        for b, sens, bulle in ((self.b_prec, -1, _T('Année précédente')), (self.b_suiv, 1, _T('Année suivante'))):
            b.setStyleSheet(fenetre.style_bouton)
            b.setToolTip(bulle)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(lambda _=False, s=sens: self._annee(s))
        haut.addWidget(self.b_prec)
        haut.addWidget(self.lbl_titre, 1)
        haut.addWidget(self.b_suiv)
        lay.addLayout(haut)
        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(["Date", _T('Valeur'), _T('Ce jour-là')])
        # 17/12 (demandé) : titre « Date » à gauche, comme les dates
        self.table.horizontalHeaderItem(0).setTextAlignment(
            Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        self.table.verticalHeader().hide()
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.table.setStyleSheet("QTableWidget{background:#1e1e1e;color:white;gridline-color:#3a3a3a;"
                                 "font-family:Verdana;font-size:11px;border:1px solid #3a3a3a;}"
                                 "QTableWidget::item:selected{background:#F5DEB3;color:black;}"
                                 "QHeaderView::section{background:#A52A2A;color:white;font-family:Verdana;"
                                 "font-size:11px;font-weight:bold;border:none;padding:3px;}")
        h = self.table.horizontalHeader()
        h.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        h.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        h.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        self.table.cellDoubleClicked.connect(self._aller)
        lay.addWidget(self.table, 1)
        self.lbl_total = QLabel()
        self.lbl_total.setStyleSheet("font-weight:bold;font-size:12px;")
        lay.addWidget(self.lbl_total)
        bas = QHBoxLayout()
        aide = QLabel(_T('Double-clic sur un jour : y aller'))
        aide.setStyleSheet("color:#999;")
        bas.addWidget(aide)
        bas.addStretch(1)
        b_aller = QPushButton(_T('ALLER AU JOUR'))
        b_aller.setStyleSheet(fenetre.style_jaune)
        b_aller.clicked.connect(lambda: self._aller(self.table.currentRow()))
        b_fermer = QPushButton(_T('FERMER'))
        b_fermer.setStyleSheet(fenetre.style_bouton)
        b_fermer.clicked.connect(self.reject)
        for b in (b_aller, b_fermer):
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setAutoDefault(False)
            bas.addWidget(b)
        lay.addLayout(bas)
        self._remplir()

    def _annee(self, sens):
        self.an += sens
        self._remplir()
        self.table.scrollToTop()

    def montrer(self, col, an):
        """Autre compteur (clic sur une autre carte) : même fenêtre, à la même place."""
        if (col, an) != (self.col, self.an) or not self.isVisible():
            self.col, self.an = col, an
            self._remplir()
            self.table.scrollToTop()
        self.show()
        self.raise_()
        self.activateWindow()

    def maj(self):
        """L'agenda a changé : liste relue, sans perdre la ligne ni le défilement."""
        if not self.isVisible():
            return
        if not any(e["col"] == self.col for e in compteurs_de(self.f.base.donnees)):
            self.close()                    # compteur supprimé
            return
        it = self.table.item(self.table.currentRow(), 0)
        choisi = it.data(Qt.ItemDataRole.UserRole) if it else None
        pos = self.table.verticalScrollBar().value()
        self._remplir()
        self.table.setCurrentItem(None)
        if choisi:
            for r in range(self.table.rowCount()):
                it = self.table.item(r, 0)
                if it and it.data(Qt.ItemDataRole.UserRole) == choisi:
                    self.table.setCurrentCell(r, 0)
                    break
        self.table.verticalScrollBar().setValue(pos)

    def _remplir(self):
        base, col, an = self.f.base, self.col, self.an
        nom = titre_compteur(base.donnees, col)
        self.setWindowTitle(_TF('{0} : jours comptés en {1}', (nom), (an)))
        self.lbl_titre.setText(f"{nom.upper()}  {an}")
        bg, fg = COULEURS_COMPTEURS.get(col, ("#2e2e2e", "#FFFFFF"))
        # [AGENDA-REGLAGES-COMPTEURS] 17/12 : rangé par semaine si le compteur est par semaine
        e_cpt = next((e for e in compteurs_de(base.donnees) if e["col"] == col), {})
        per, plaf = e_cpt.get("periode") or "an", e_cpt.get("total")
        u = ""          # 18/12 (demandé) : plus d'unité dans la liste non plus (comme les cartes)
        par_mois = {}
        for l in base.lignes:
            if not l["date"].startswith(f"{an}-"):
                continue
            v = Rangement.nombre(l, col)
            if v:
                dd = date.fromisoformat(l["date"])
                cle = ((dd - timedelta(days=dd.weekday())).isoformat() if per == "semaine"
                       else bornes_periode(per, dd)[0].isoformat() if lire_periode(per) else int(l["date"][5:7]))
                par_mois.setdefault(cle, []).append((l["date"], l["id"], v, _resume_ligne(l, col)))
        t = self.table
        t.setRowCount(0)
        police_g = QFont("Verdana", 9)
        police_g.setBold(True)
        total = 0
        for m in sorted(par_mois):
            jours = sorted(par_mois[m])
            sous = sum(v for _d, _i, v, _r in jours)
            total += sous
            r = t.rowCount()
            t.insertRow(r)
            # 17/12 (demandé) : « 8 jour(s) » (nombre de dates) se lisait comme un
            # second total : colonne « Ce jour-là » vide sur la ligne du mois ;
            # total centré comme les valeurs des jours
            if per == "semaine":
                lu = date.fromisoformat(m)
                di = lu + timedelta(days=6)
                lib = _TF('SEM. {0}  {1}/{2}–{3}/{4}', (lu.isocalendar()[1]), f"""{lu.day:02d}""", f"""{lu.month:02d}""", f"""{di.day:02d}""", f"""{di.month:02d}""")
            elif lire_periode(per):                   # [AGENDA-UNITES-PERIODES]
                d0, d1 = bornes_periode(per, date.fromisoformat(m))
                lib = f"{nom_periode(per).upper()}  {d0.strftime('%d/%m/%y')}–{d1.strftime('%d/%m/%y')}"
                # à cheval sur deux années : la somme est celle de la période entière
                sous = sommes_entre(base, d0.isoformat(), d1.isoformat())[col]
            else:
                lib = MOIS[m - 1].upper()
            reste = (_TF('plafond {0} : restants {1}', (fmt_nombre(plaf)), (fmt_compteur(plaf - sous, e_cpt) or '0'))
                     if plaf is not None and per not in ("an", "jour") else "")
            for j, txt in enumerate((lib, avec_unite(fmt_compteur(sous, e_cpt), u), reste)):
                it = QTableWidgetItem(txt)
                if j == 1:
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                it.setFont(police_g)
                it.setBackground(QColor(bg))
                # 17/12 (demandé) : texte noir sur l'orange (et toute couleur pas
                # trop foncée) ; blanc seulement sur un fond foncé
                it.setForeground(QColor("#000000" if QColor(bg).lightness() >= 90 else "#FFFFFF"))
                it.setData(Qt.ItemDataRole.UserRole, None)
                t.setItem(r, j, it)
            for d_iso, lid, v, resume in jours:
                d = date.fromisoformat(d_iso)
                r = t.rowCount()
                t.insertRow(r)
                for j, txt in enumerate((f"{JOURS[d.weekday()][:3].lower()} {d.day:02d}/{d.month:02d}",
                                         avec_unite(fmt_compteur(v, e_cpt), u), resume)):
                    it = QTableWidgetItem(txt)
                    it.setData(Qt.ItemDataRole.UserRole, (d_iso, lid))
                    if j == 1:
                        it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                    t.setItem(r, j, it)
        if not par_mois:
            t.insertRow(0)
            t.setItem(0, 2, QTableWidgetItem(_T('Aucun jour compté cette année.')))
        tot = plaf if per == "an" else None
        txt = _TF('Total {0} : {1}', (an), (avec_unite(fmt_compteur(total, e_cpt) or '0', u)))
        if tot is not None:
            txt += _TF('   ·   sur {0} : restants {1}', (fmt_nombre(tot) or '0'), (fmt_compteur(tot - total, e_cpt) or '0'))
        self.lbl_total.setText(txt)

    def _aller(self, row, _col=None):
        it = self.table.item(row, 0) if row >= 0 else None
        cible = it.data(Qt.ItemDataRole.UserRole) if it else None
        if cible:       # la liste reste ouverte ; après le clic, car l'agenda la relit
            QTimer.singleShot(0, lambda: self.f.selectionner(cible[0], cible[1], naviguer=True))


# ───────────────────────────── fenêtre ─────────────────────────────

def annoncer_sur(self, texte):
    """Grand message centré sur voile sombre, repris de TABLEUR, TEXTE et du
    carnet d'adresses (« ✓ … sauvegardé ») ; la fenêtre ne reçoit plus rien."""
    voile = QWidget(self)
    voile.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
    voile.setStyleSheet("background-color: rgba(0, 0, 0, 120);")
    voile.setGeometry(self.rect())
    lv = QVBoxLayout(voile)
    message = QLabel(texte)
    message.setAlignment(Qt.AlignmentFlag.AlignCenter)
    message.setStyleSheet("background-color: #2a2a2a; color: white; border: 3px solid #A52A2A; "
                          "padding: 40px 70px; font-family: Verdana; font-size: 24px; font-weight: bold;")
    if message.sizeHint().width() > self.width() - 30:      # fenêtre étroite (réglages)
        message.setStyleSheet("background-color: #2a2a2a; color: white; border: 3px solid #A52A2A; "
                              "padding: 26px 18px; font-family: Verdana; font-size: 16px; font-weight: bold;")
    lv.addWidget(message, 0, Qt.AlignmentFlag.AlignCenter)
    voile.show()
    voile.raise_()
    voile.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
    voile.setFocus()
    return voile


class FenetreAgenda(QDialog):
    def __init__(self, dossier_app, styles=None, parent_courrier=None):
        super().__init__(None)
        self._parent_courrier = parent_courrier
        self.dossier_app = dossier_app
        styles = styles or {}
        self.style_bouton = styles.get("bouton", "")
        self.style_jaune = styles.get("bouton_jaune", self.style_bouton)
        self.style_or = self.style_bouton.replace("background-color: #A52A2A; color: white;",
                                                  "background-color: #DAA520; color: black;")
        self.style_scrollbar = styles.get("scrollbar", "")
        self.fen_categories = None
        self.setWindowTitle(_T('AGENDA'))
        # [ICONES-FENETRES] 17/12/2026 (demandé) : icône du raccourci Android
        _ico = os.path.join(dossier_app, "ICONES", "agenda.ico")
        if os.path.exists(_ico):
            self.setWindowIcon(QIcon(_ico))
        self.setWindowFlags(Qt.WindowType.Window | Qt.WindowType.WindowTitleHint
                            | Qt.WindowType.WindowCloseButtonHint
                            | Qt.WindowType.WindowMinimizeButtonHint
                            | Qt.WindowType.WindowMaximizeButtonHint)
        self.setMinimumSize(1300, 640)
        self.setStyleSheet("QDialog{background:#2a2a2a;} QLabel{color:white;font-family:Verdana;font-size:11px;}"
                           + styles.get("scrollbar", ""))
        # [AGENDA-DOSSIER] dossier AGENDAS ; un seul agenda, AGENDA.json
        preparer_dossier_agendas(dossier_app)
        self.taille_evenement = TAILLE_EVENEMENT_DEFAUT     # [AGENDA-TAILLE-EVENEMENT]
        try:
            with open(os.path.join(dossier_app, FICHIER_FENETRE), "r", encoding="utf-8") as f:
                reglages = json.load(f)
            t = reglages.get("taille_evenement")
            if isinstance(t, int) and 6 <= t <= 40:
                self.taille_evenement = t
        except Exception:
            pass
        self.base = BaseAgenda(dossier_app)
        appliquer_compteurs(self.base.donnees)       # [AGENDA-COMPTEURS-REGLABLES]
        self._maj_titre()
        self.vue = "mois"
        self.cur = date.today()

        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)

        haut = QFrame()
        haut.setStyleSheet("QFrame{background:#1a1a1a;border-bottom:1px solid #3a3a3a;}")
        lh = QHBoxLayout(haut)
        lh.setContentsMargins(10, 6, 10, 6)
        lh.setSpacing(6)
        # 08/12 : titre « AGENDA », ◀ ▶, période et AUJOURD'HUI retirés de cette barre ;
        # ils sont dans la barre du mois, plus bas
        # [AGENDA-BOUTONS-GAUCHE] 09/12 : COMPTEURS (bandeau) ; bouton AGENDA retiré le 22/12 (demandé)
        self.compteurs_visibles = True
        self.nb_semaines = 4          # [AGENDA-SEMAINES]
        self.btns_vue = {}
        for cle, nom in (("jour", _T('JOUR')), ("semaine", _T('SEMAINE')), ("semaines", _T('SEMAINES')),
                         ("mois", _T('MOIS')), ("annee", _T('ANNÉE')), ("planning", "PLANNING")):
            b = self._bouton(nom, self.style_bouton, lambda _=False, c=cle: self._changer_vue(c))
            self.btns_vue[cle] = b
        # [AGENDA-SEMAINES] clic = la vue ; clic quand elle est déjà affichée
        # (ou clic droit) = choisir le nombre de semaines
        b = self.btns_vue["semaines"]
        b.clicked.disconnect()
        b.clicked.connect(self._clic_semaines)
        b.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        b.customContextMenuRequested.connect(lambda _p: self._menu_semaines())
        b.setToolTip(_T('Plusieurs semaines à la suite (roulette : une semaine plus tôt / plus tard)\nClic quand la vue est affichée, ou clic droit : nombre de semaines'
))
        self.btns_vue["planning"].setToolTip(_T('Une ligne par jour, tous les mois à la suite, avec les compteurs'))
        self.btn_compteurs = self._bouton(_T('COMPTEURS'), self.style_bouton, self._basculer_compteurs)
        self.btn_compteurs.setToolTip(_T('Afficher ou cacher la ligne des compteurs'))
        lh.addWidget(self.btn_compteurs)
        # [AGENDA-NOUVEL-EVENEMENT] le jour choisi (ou affiché) par défaut
        # 17/12 (demandé) : « Nouvel évènement », comme sur le téléphone (avant : NOUVEAU)
        b = self._bouton(_T('Nouvel évènement'), self.style_jaune, lambda: self.nouvel_evenement())    # 12/12 (demandé)
        b.setToolTip(_T('Rendez-vous, évènement, vacances… visible dans toutes les vues'))
        lh.addWidget(b)
        lh.addStretch(1)
        for cle in ("jour", "semaine", "semaines", "mois", "annee", "planning"):
            lh.addWidget(self.btns_vue[cle])
        lh.addStretch(1)
        self.btn_categories = self._bouton(_T('RÉGLAGES AGENDA'), self.style_bouton, self._ouvrir_categories)
        self.btn_categories.setToolTip(_T('Jours de repos et catégories'))
        lh.addWidget(self.btn_categories)
        # [AGENDA-BOUTON-SYNCHRO] 19/12/2026 (demandé)
        self.btn_synchro_tel = self._bouton(_T('SYNCHRO TÉL.'), self.style_bouton, lambda: self.synchro_tel())
        self.btn_synchro_tel.setToolTip(BULLE_SYNCHRO_AGENDA)
        lh.addWidget(self.btn_synchro_tel)
        # [AGENDA-EXPORTER-XLSX] 14/12 (demandé) : remplace RÉIMPORTER LE .XLSX
        btn_export = self.btn_export = self._bouton(_T('EXPORTER EN .XLSX'), self.style_bouton, self._exporter_xlsx)
        btn_export.setToolTip(_T("Enregistrer une copie de l'agenda en .xlsx (modèle d'AGENDA.xlsx),\nà ouvrir dans Excel ou LibreOffice ; l'agenda ouvert ne change pas"
))
        lh.addWidget(btn_export)
        # [AGENDA-PLEIN-ECRAN] masque les colonnes de gauche et de droite
        self.plein = False
        lay.addWidget(haut)

        self.bande = QFrame()
        self.bande.setStyleSheet("QFrame{background:#222;border-bottom:1px solid #3a3a3a;}")
        externe = QHBoxLayout(self.bande)
        externe.setContentsMargins(10, 6, 10, 6)
        externe.setSpacing(8)
        # [AGENDA-REGLAGES-COMPTEURS] 17/12 (demandé) : RÉGLAGES COMPTEURS au début des cartes
        self.fen_compteurs = None
        self.fen_liste_compteur = None      # [AGENDA-LISTE-COMPTEUR-LIBRE]
        self.btn_reglages_cpt = self._bouton(_T('RÉGLAGES\nCOMPTEURS'), self.style_bouton, self._ouvrir_compteurs)
        self.btn_reglages_cpt.setToolTip(_T('Programmer ses compteurs : nom, couleur, unité,\npériode (semaine, mois, année), plafond, ordre'
))
        # 17/12 (demandé) : même hauteur que les cartes
        self.btn_reglages_cpt.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Expanding)
        externe.addWidget(self.btn_reglages_cpt)
        self.lay_bande = QHBoxLayout()
        self.lay_bande.setSpacing(8)
        externe.addLayout(self.lay_bande, 1)
        lay.addWidget(self.bande)

        # [AGENDA-BARRE-MOIS] barre du mois affiché, en gros, sous les compteurs
        barre_mois = self.barre_mois = QFrame()
        barre_mois.setStyleSheet("QFrame{background:#1a1a1a;border-bottom:1px solid #3a3a3a;}")
        lm = QHBoxLayout(barre_mois)
        lm.setContentsMargins(0, 4, 0, 4)
        lm.setSpacing(0)
        # AUJOURD'HUI au-dessus du mini-calendrier (même largeur que la colonne de gauche) :
        # rouge, allumé en or quand l'agenda montre aujourd'hui
        cote_g = QWidget()
        cote_g.setFixedWidth(290)
        lg = QHBoxLayout(cote_g)
        lg.setContentsMargins(8, 0, 8, 0)
        # [AGENDA-AUJOURDHUI-GROS] 12/12 (demandé) : « AUJOURD'HUI : 12 DÉCEMBRE »,
        # Verdana gras 14 px : le plus long (30 SEPTEMBRE) fait 246 px pour ~260
        # de place (22 px comme le titre : 423 px, ne tenait pas).
        # Texte mis à jour par _maj_bouton_aujourdhui.
        self.style_auj_gros = ("QPushButton{font-size:14px;"
                               "padding:1px 2px;}"
                               "QPushButton:pressed{padding-top:3px;padding-left:4px;}")
        self.btn_aujourdhui = self._bouton(_T("AUJOURD'HUI"), self.style_bouton + self.style_auj_gros,
                                           self._aujourdhui)
        lg.addWidget(self.btn_aujourdhui, 1)
        lm.addWidget(cote_g)
        # [AGENDA-PLEIN-ECRAN] 12/12 (demandé) : bouton « Plein écran » comme celui
        # de COURRIER (STYLE_BOUTON, 22 px), à droite depuis le 29/12 (demandé). Celui de
        # gauche reste caché : il garde sa place, pour que le titre reste centré.
        self.btn_plein_g = self._bouton_plein()
        self.btn_plein_d = self._bouton_plein()
        lm.addWidget(self.btn_plein_g)
        self.lbl_periode = QLabel()
        self.lbl_periode.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # [AGENDA-TITRE-OR] 11/12 (demandé) : titre de la période en or, plus en rouge
        self.lbl_periode.setStyleSheet("color:#DAA520;font-family:Verdana;font-weight:bold;"
                                       "font-size:22px;letter-spacing:2px;border:none;")
        # [AGENDA-FLECHES-TITRE] 09/12 (demandé) : ◀ ▶ de part et d'autre du titre,
        # dans SEMAINE, SEMAINES, MOIS et ANNÉE : période d'avant / d'après
        self.btn_per_prec = self._bouton("◀", self.style_bouton, lambda: self._decaler(-1))
        self.btn_per_suiv = self._bouton("▶", self.style_bouton, lambda: self._decaler(1))
        for b in (self.btn_per_prec, self.btn_per_suiv):
            sp = b.sizePolicy()
            sp.setRetainSizeWhenHidden(True)      # le titre ne bouge pas quand elles se cachent
            b.setSizePolicy(sp)
            b.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        # [AGENDA-FLECHES-FIXES] 18/12 (demandé) : même écart entre ◀ et ▶ pour tous
        # les mois (cliquer vite sans viser) : titre aussi large que le mois le plus long
        police_t = QFont("Verdana")
        police_t.setBold(True)
        police_t.setPixelSize(22)
        fm_t = QFontMetrics(police_t)
        self._fm_titre = fm_t
        self.lbl_periode.setMinimumWidth(self._largeur_titre("mois"))
        lm.addStretch(1)
        lm.addWidget(self.btn_per_prec)
        lm.addSpacing(14)
        lm.addWidget(self.lbl_periode)
        lm.addSpacing(14)
        lm.addWidget(self.btn_per_suiv)
        lm.addStretch(1)
        lm.addWidget(self.btn_plein_d)
        # la fiche de droite fait 340 px (la colonne de gauche 290) : le bouton de
        # droite tombe au bord de la vue ; 6 px d'air, compensés à gauche.
        # [AGENDA-AUJOURDHUI-DROITE] 12/12 (demandé) : un second AUJOURD'HUI dans
        # ces 346 px, au-dessus de la fiche (même marge de 8 px que celui de gauche)
        cote_d = QWidget()
        cote_d.setFixedWidth(346)
        ld = QHBoxLayout(cote_d)
        ld.setContentsMargins(6 + 8, 0, 8, 0)
        self.btn_aujourdhui_d = self._bouton(_T("AUJOURD'HUI"), self.style_bouton + self.style_auj_gros,
                                             self._aujourdhui)
        ld.addWidget(self.btn_aujourdhui_d, 1)
        lm.addWidget(cote_d)
        # [AGENDA-AUJOURDHUI-GROS] même hauteur que « Plein écran »
        self.btn_plein_g.ensurePolished()
        h = self.btn_plein_g.sizeHint().height()
        for b in (self.btn_aujourdhui, self.btn_aujourdhui_d):
            b.setFixedHeight(h)
        lm.insertSpacing(lm.indexOf(self.btn_plein_g) + 1, 56)   # garde le titre centré
        lay.addWidget(barre_mois)

        self.sel_date, self.sel_id = self.cur.isoformat(), None
        self.pile = QStackedWidget()
        self.v_semaine = VueSemaine(self.base)
        self.scroll_semaine = _ZoneHeures(self.v_semaine)
        # [AGENDA-JOUR] vue d'un jour sur 24 h
        self.v_jour = VueJour(self.base)
        self.scroll_jour = _ZoneHeures(self.v_jour)
        self.v_mois = VueMois(self.base)
        # [AGENDA-PLANNING] 22/12 (demandé) : le mois en lignes
        self.v_planning = VuePlanning(self.base)
        self.scroll_planning = _ZonePlanning()
        self.scroll_planning.setWidgetResizable(True)
        self.scroll_planning.setWidget(self.v_planning)
        self.scroll_planning.setStyleSheet("QScrollArea{border:none;background:#1e1e1e;}")
        self.v_planning.barre = self.scroll_planning.verticalScrollBar()
        self.v_planning.barre.valueChanged.connect(self.v_planning.defile)
        self.v_planning.barre.setSingleStep(26)
        # flèche de repli des compteurs : même flèche que celle de la colonne des comptes
        self.v_planning.fleche = b = QPushButton("▶", self.scroll_planning.viewport())
        # (22/12, demandé : en bouton rouge comme les autres, flèche de la même taille)
        b.setStyleSheet(self.style_bouton + "QPushButton{font-size:26px;padding:0px;}")
        b.setCursor(Qt.CursorShape.PointingHandCursor)
        b.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        b.clicked.connect(self._basculer_compteurs_planning)
        self.v_planning.barre_h = self.scroll_planning.horizontalScrollBar()
        self.v_planning.barre_h.setSingleStep(40)
        self.v_planning.barre_h.valueChanged.connect(self.v_planning.defile_cote)
        self.v_planning.mois_visible.connect(self._mois_defile)
        self.v_planning.compteur.connect(self.modifier_compteur_du_jour)
        self.v_annee = VueAnnee(self.base)
        self.v_semaines = VueSemaines(self.base)
        for v in (self.v_jour, self.v_semaine, self.v_semaines, self.v_mois, self.v_planning, self.v_annee):
            v.decaler.connect(self._decaler)          # [AGENDA-ROULETTE-VUES]
            v.aller.connect(self.aller_au_jour)
            v.choisi.connect(lambda d, lid: self.selectionner(d, lid))
            v.supprimer.connect(self.supprimer_evenement)   # [AGENDA-SUPPR-EVENEMENT]
            v.supprimer_serie.connect(self.supprimer_serie)  # [AGENDA-SUPPR-SERIE]
            v.modifier.connect(self.modifier_evenement)     # [AGENDA-MODIFIER-EVENEMENT]
            v.nouveau.connect(lambda d, mn: self.nouvel_evenement(d, heure=mn))   # [AGENDA-NOUVEAU-CRENEAU]
            v.nouveau_compteur.connect(lambda d, mn, c: self.nouvel_evenement(d, heure=mn, compteur=c))
        for w in (self.scroll_jour, self.scroll_semaine, self.v_semaines, self.v_mois,
                  self.scroll_planning, self.v_annee):
            self.pile.addWidget(w)
        corps = QHBoxLayout()
        corps.setContentsMargins(0, 0, 0, 0)
        corps.setSpacing(0)
        self.gauche = PanneauGauche(self)
        self.fiche = PanneauFiche(self)
        corps.addWidget(self.gauche)
        corps.addWidget(self.pile, 1)
        corps.addWidget(self.fiche)
        lay.addLayout(corps, 1)

        bas = QFrame()
        self.barre_rouge = bas
        bas.setStyleSheet("QFrame{background:#A52A2A;}")
        lb = QHBoxLayout(bas)
        lb.setContentsMargins(10, 4, 10, 4)
        self.lbl_bas = QLabel()
        self.lbl_bas.setTextFormat(Qt.TextFormat.PlainText)       # [SECURITE-TEXTE-QT]
        self.lbl_bas.setStyleSheet("color:white;font-weight:bold;")
        lb.addWidget(self.lbl_bas)
        lb.addStretch(1)
        aide = QLabel(AIDE_BAS_AGENDA)
        aide.setStyleSheet("color:#F3D6D6;")
        lb.addWidget(aide)
        # FERMER tout à droite de la barre du bas, comme dans la fenêtre principale
        # de COURRIER (STYLE_BTN_BAS : texte blanc, or au survol, précédé d'un tiret)
        tiret = QLabel(" - ")
        tiret.setStyleSheet("color:white;font-family:Verdana;font-size:11px;font-weight:bold;")
        lb.addWidget(tiret)
        btn_fermer = QPushButton(_T('FERMER'))
        btn_fermer.setStyleSheet("QPushButton{background-color:#A52A2A;color:white;border:none;"
                                 "font-family:Verdana;font-size:11px;font-weight:bold;padding:1px 6px;}"
                                 "QPushButton:hover{background-color:#DAA520;color:black;}")
        btn_fermer.setFixedHeight(16)
        btn_fermer.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        btn_fermer.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_fermer.setToolTip(_T("Fermer l'agenda (tout est déjà enregistré)"))
        btn_fermer.clicked.connect(self.close)
        lb.addWidget(btn_fermer)
        lay.addWidget(bas)

        QShortcut(QKeySequence("Ctrl+Z"), self, self.annuler)
        QShortcut(QKeySequence("Ctrl+Y"), self, self.retablir)
        # [AGENDA-FLECHES-CLAVIER] 10/12 (demandé) : ← → = jour, semaine, mois ou
        # année d'avant / d'après, comme ◀ ▶ ; un raccourci de fenêtre, pour marcher
        # même quand un bouton a le clavier. Les zones de saisie gardent leurs flèches
        # (elles prennent la touche avant le raccourci).
        for touche, sens in ((Qt.Key.Key_Left, -1), (Qt.Key.Key_Right, 1)):
            QShortcut(QKeySequence(touche), self, lambda s=sens: self._decaler(s))
        self._minuterie = QTimer(self)
        self._minuterie.timeout.connect(self._tic)
        self._minuterie.start(60 * 1000)
        self._restaurer_geometrie()
        self.appliquer_mode(rafraichir=False)        # [MODE-AGENDA]
        self.rafraichir(d_iso=self.cur.isoformat())
        if not self.base.lignes:
            # agenda vierge : l'année en cours, sans question
            self.base.creer_annee(date.today().year)
            self.base.enregistrer()
            self.rafraichir(d_iso=self.cur.isoformat())

    # ── outils ──
    def _bouton(self, texte, style, slot):
        b = QPushButton(texte)
        b.setStyleSheet(style)
        b.setCursor(Qt.CursorShape.PointingHandCursor)
        b.clicked.connect(slot)
        return b

    def _bouton_plein(self):
        """[AGENDA-PLEIN-ECRAN] 12/12 : même bouton que « Plein écran » de COURRIER."""
        b = self._bouton(_T('  Plein écran  '), self.style_bouton, self._basculer_plein)
        # 12/12 : pas de hauteur fixe (22 px rognait le bas du texte chez lui) :
        # même hauteur que les autres boutons de la barre
        b.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        # gauche et droite ont toujours le même texte, donc la même largeur :
        # gardée quand l'un est caché, le titre reste centré
        sp = b.sizePolicy()
        sp.setRetainSizeWhenHidden(True)
        sp.setHorizontalPolicy(QSizePolicy.Policy.Fixed)
        b.setSizePolicy(sp)
        return b

    def keyPressEvent(self, e):
        if e.key() == Qt.Key.Key_Escape:
            return   # Échap ne ferme pas l'agenda (il annule seulement une saisie en cours)
        super().keyPressEvent(e)

    def _maj_titre(self):
        """Nom de l'agenda ouvert dans la barre de titre ; « externe » s'il est hors d'AGENDAS."""
        b = self.base
        ou = "" if b.interne() else _TF('  (externe : {0})', (os.path.dirname(os.path.abspath(b.chemin))))
        self.setWindowTitle(_TF('AGENDA — {0}{1}', (b.nom), (ou)))

    # ── [AGENDA-SYNCHRO-OUVERT] 17/12/2026 (demandé) : synchro avec le téléphone fenêtre ouverte,
    # comme MACROS (18/11). Avant, elle était refusée : la fenêtre garde l'agenda en mémoire et sa
    # sauvegarde suivante aurait écrasé ce qui venait du téléphone. Maintenant COURRIER appelle
    # enregistrer_pour_synchro avant la fusion, relire_apres_synchro après.
    def _est_agenda_synchro(self):
        """La synchro ne touche que AGENDA.json : un autre agenda ouvert ici n'est pas concerné."""
        return (os.path.normcase(os.path.abspath(self.base.chemin))
                == os.path.normcase(os.path.abspath(os.path.join(dossier_agendas(self.dossier_app), NOM_DEFAUT))))

    def synchro_tel(self, fenetre=None):
        """[AGENDA-BOUTON-SYNCHRO] synchro de l'AGENDA, d'ici ou de RÉGLAGES COMPTEURS. L'agenda est relu
        tout seul quand le téléphone a changé quelque chose (relire_apres_synchro)."""
        fenetre = fenetre or self
        if not hasattr(self._parent_courrier, "_synchro_android"):
            QMessageBox.information(fenetre, _T('SYNCHRO TÉL.'), _T("Ouvrez l'AGENDA depuis COURRIER pour synchroniser."))
            return
        if not self._est_agenda_synchro():
            QMessageBox.information(fenetre, _T('SYNCHRO TÉL.'),
                                    _T("Cet agenda n'est pas celui du téléphone. Ouvrez l'agenda principal (AGENDA) pour synchroniser."))
            return
        self._parent_courrier._synchro_android(fenetre, ["agenda"])

    def enregistrer_pour_synchro(self):
        self._mtime_avant_synchro = None
        if not self._est_agenda_synchro():
            return
        try:
            self._mtime_avant_synchro = os.path.getmtime(self.base.chemin)
        except OSError:
            self._mtime_avant_synchro = None

    def relire_apres_synchro(self):
        if not self._est_agenda_synchro():
            return
        # [AGENDA-SYNCHRO-REGLAGES] « Ouvrir l'agenda sur » est gardé avec la fenêtre, pas dans l'agenda
        vue = _lire_fenetre_agenda(self.dossier_app).get("ouverture") or ""
        if vue != self.ouverture and (vue == "" or vue in self.VUES_OUVERTURE):
            self.ouverture = vue
            if self.fen_categories is not None and self.fen_categories.isVisible():
                QTimer.singleShot(0, self.fen_categories.maj)
        try:
            mtime = os.path.getmtime(self.base.chemin)
        except OSError:
            return
        if getattr(self, "_mtime_avant_synchro", None) == mtime:
            return                            # rien n'est venu du téléphone : on ne touche à rien
        try:
            self.base.charger()
        except Exception as e:
            print(f"[AGENDA-SYNCHRO-OUVERT] relecture impossible : {e}")
            return
        # Ctrl+Z ne doit pas défaire ce qui est venu du téléphone (les copies datent d'avant)
        self.base.pile, self.base.pile_retablir = [], []
        appliquer_compteurs(self.base.donnees)
        if self.fen_categories is not None and self.fen_categories.isVisible():
            QTimer.singleShot(0, self.fen_categories.maj)
        if getattr(self, "fen_compteurs", None) is not None:   # [AGENDA-REGLAGES-COMPTEURS-TEL]
            QTimer.singleShot(0, self.fen_compteurs.maj)
        self._maj_bouton_categories()
        self.rafraichir()
        self.lbl_bas.setText(_T('Synchro avec le téléphone : agenda mis à jour'))

    def _fichier_fenetre(self):
        return os.path.join(self.dossier_app, FICHIER_FENETRE)

    def _restaurer_geometrie(self):
        self.ouverture = ""              # [AGENDA-OUVERTURE] "" = dernière vue utilisée
        self.vues_cachees = set()        # [AGENDA-VUES-AFFICHEES]
        try:
            with open(self._fichier_fenetre(), "r", encoding="utf-8") as f:
                g = json.load(f)
            if g.get("ouverture") in self.VUES_OUVERTURE:
                self.ouverture = g["ouverture"]
            cachees = g.get("vues_cachees")
            self.vues_cachees = {c for c in cachees if c in self.btns_vue} if isinstance(cachees, list) else set()
            self.resize(int(g["l"]), int(g["h"]))
            self.move(int(g["x"]), int(g["y"]))
            if g.get("max"):
                QTimer.singleShot(0, self.showMaximized)
            self.vue = g.get("vue") if g.get("vue") in self.btns_vue else "mois"
            self.compteurs_visibles = g.get("compteurs", True)
            self.v_planning.compteurs_montres = bool(g.get("planning_compteurs", True))
            self.nb_semaines = max(2, min(8, int(g.get("nb_semaines", 4))))
        except Exception:
            self.resize(1500, 900)
        # [AGENDA-VUES-AFFICHEES] vue masquée (ou PLANNING absent) : la dernière utilisée, sinon MOIS, sinon la première
        visibles = self.vues_visibles()
        if self.ouverture in visibles:
            self.vue = self.ouverture
        repli = "mois" if "mois" in visibles else visibles[0]
        self.vue = self.vue if self.vue in visibles else repli
        self._maj_boutons_vues()

    # [AGENDA-VUES-AFFICHEES] 22/12/2026 (demandé) : chacun choisit les boutons de vues affichés (RÉGLAGES
    # AGENDA). Gardé avec la fenêtre, comme l'ouverture.
    def vues_visibles(self):
        """Clés des vues affichées, dans l'ordre des boutons ; jamais vide."""
        toutes = [c for c in self.btns_vue if c != "planning" or planning_disponible()]
        return [c for c in toutes if c not in self.vues_cachees] or toutes

    def _maj_boutons_vues(self):
        visibles = self.vues_visibles()
        for cle, b in self.btns_vue.items():
            b.setVisible(cle in visibles)

    def regler_vue_affichee(self, cle, oui):
        if oui:
            self.vues_cachees.discard(cle)
        elif self.vues_visibles() != [cle]:
            self.vues_cachees.add(cle)
        self._maj_boutons_vues()
        visibles = self.vues_visibles()
        if self.vue not in visibles:             # la vue à l'écran vient d'être masquée
            self._changer_vue("mois" if "mois" in visibles else visibles[0])
        self._enregistrer_fenetre()
        if self.fen_categories is not None:
            QTimer.singleShot(0, self.fen_categories.maj)

    # [AGENDA-OUVERTURE] 19/12/2026 (demandé) : vue affichée à l'ouverture, choisie dans
    # RÉGLAGES. Gardée avec la taille de la fenêtre (pas dans l'agenda : pas de Ctrl+Z ; synchro : reglages_pour_tel)
    VUES_OUVERTURE = ("jour", "semaine", "semaines", "mois", "planning")

    def regler_ouverture(self, cle):
        self.ouverture = cle or ""
        self._enregistrer_fenetre()

    def annoncer(self, texte):
        return annoncer_sur(self, texte)

    def done(self, r):
        # [AGENDA-SAUVEGARDES] fermeture après des modifications : copie datée de
        # l'état final, puis « ✓ Agenda sauvegardé » 2,5 s, puis fermeture
        if not getattr(self, "_fermeture_prete", False) and getattr(self.base, "ecrit", False):
            self._fermeture_prete = True
            self.base.copier_sauvegarde()
            self.annoncer(_T('✓   Agenda sauvegardé'))   # 13/12 (demandé) : sans le nom
            QTimer.singleShot(DUREE_MESSAGE_SAUVEGARDE_MS, lambda: self.done(r))
            return
        self._enregistrer_fenetre()
        self._fermeture_prete = False
        if self.fen_liste_compteur is not None:
            self.fen_liste_compteur.close()
        super().done(r)

    def _enregistrer_fenetre(self):
        try:
            g = self.normalGeometry() if self.isMaximized() else self.geometry()
            with open(self._fichier_fenetre(), "w", encoding="utf-8") as f:
                json.dump({"x": g.x(), "y": g.y(), "l": g.width(), "h": g.height(),
                           "max": self.isMaximized(), "vue": self.vue,
                           "compteurs": self.compteurs_visibles,
                           "planning_compteurs": self.v_planning.compteurs_montres,
                           "nb_semaines": self.nb_semaines,
                           "ouverture": self.ouverture,          # [AGENDA-OUVERTURE]
                           "vues_cachees": sorted(self.vues_cachees),
                           "taille_evenement": self.taille_evenement}, f)
        except Exception:
            pass

    # ── navigation ──
    # [AGENDA-FLECHES-FIXES] 22/12/2026 (demandé) : dans TOUTES les vues, la place du titre est
    # celle du plus long titre possible de la vue (jour, semaine, semaines… sur trois ans) : ◀ et ▶
    # ne bougent plus quand on fait défiler.
    def _largeur_titre(self, vue):
        n = self.nb_semaines if vue == "semaines" else 0
        memo = self.__dict__.setdefault("_largeurs_titre", {})
        if (vue, n) not in memo:
            if vue == "jour":
                textes = {self._titre_jour(date(2028, 1, 1) + timedelta(i)) for i in range(3 * 365)}
            elif vue in ("semaine", "semaines"):
                lundi = date(2028, 1, 3)
                textes = {self._titre_semaines(lundi + timedelta(7 * i), n or 1) for i in range(160)}
            else:                      # MOIS, PLANNING ; ANNÉE garde la même place
                textes = {f"{m} 2088" for m in MOIS}
            # 8 = le chiffre le plus large ; 2 px = letter-spacing du titre
            textes = {re.sub(r"\d", "8", t) for t in textes}
            memo[(vue, n)] = max(self._fm_titre.horizontalAdvance(t) + 2 * len(t) for t in textes) \
                + (40 if vue not in ("jour", "semaine", "semaines") else 12)
        return memo[(vue, n)]

    def _regler_titre(self):
        """Fenêtre étroite : le titre s'écrit plus petit (même taille pour toute la vue),
        sinon il déborderait sur les flèches."""
        larg, px = self._largeur_titre(self.vue), 22
        fixes = 290 + 56 + 346 + 28 + sum(b.sizeHint().width() for b in (
            self.btn_plein_g, self.btn_plein_g, self.btn_per_prec, self.btn_per_suiv))
        place = self.width() - fixes - 4
        if self.width() >= self.minimumWidth() and larg > place > 0:
            px = max(10, int(22 * place / larg))
            larg = place
        self.lbl_periode.setMinimumWidth(larg)
        if px != getattr(self, "_px_titre", 22):
            self._px_titre = px
            self.lbl_periode.setStyleSheet(re.sub(r"font-size:\d+px", f"font-size:{px}px",
                                                  self.lbl_periode.styleSheet()).replace(
                "letter-spacing:2px" if px < 22 else "letter-spacing:1px",
                "letter-spacing:1px" if px < 22 else "letter-spacing:2px"))

    def resizeEvent(self, e):
        super().resizeEvent(e)
        if hasattr(self, "btn_per_suiv") and hasattr(self, "btn_plein_d"):
            self._regler_titre()

    @staticmethod
    def _titre_jour(d):
        return f"{JOURS[d.weekday()].upper()} {d.day} {MOIS[d.month - 1]} {d.year}"

    @staticmethod
    def _titre_semaines(lundi, n):
        fin = lundi + timedelta(7 * n - 1)
        if n == 1:
            return f"{lundi.day} – {fin.day} {MOIS[fin.month - 1]} {fin.year}"
        an_deb = f" {lundi.year}" if lundi.year != fin.year else ""
        return f"{lundi.day} {MOIS[lundi.month - 1]}{an_deb} – {fin.day} {MOIS[fin.month - 1]} {fin.year}"

    def _changer_vue(self, cle):
        """Même jour et même ligne choisis d'une vue à l'autre."""
        self.vue = cle
        if self.sel_date:
            self.cur = date.fromisoformat(self.sel_date)
        self.rafraichir(ligne_id=self.sel_id, d_iso=self.sel_date or self.cur.isoformat())

    def _aujourdhui(self):
        self.cur = date.today()
        self.rafraichir(d_iso=self.cur.isoformat())

    def _decaler(self, sens):
        c = self.cur
        if self.vue == "jour":
            self.cur = c + timedelta(days=sens)
        elif self.vue == "semaine":
            self.cur = c + timedelta(days=7 * sens)
        elif self.vue == "semaines":
            self._decaler_semaines(sens)
            return
        elif self.vue == "annee":
            self.cur = date(c.year + sens, 1, 1)
        else:
            m = c.month - 1 + sens
            self.cur = date(c.year + m // 12, m % 12 + 1, 1)
        self.rafraichir()

    # ── [AGENDA-SEMAINES] vue de plusieurs semaines ──
    def _clic_semaines(self):
        if self.vue == "semaines":
            self._menu_semaines()
        else:
            self._changer_vue("semaines")

    def _menu_semaines(self):
        b = self.btns_vue["semaines"]
        menu = QMenu(b)
        menu.setStyleSheet("QMenu{background:#2a2a2a;color:white;font-family:Verdana;font-size:12px;"
                           "border:1px solid #555;} QMenu::item{padding:4px 24px;}"
                           f"QMenu::item:selected{{background:{OR};color:black;}}")
        for n in range(2, 9):
            act = menu.addAction(_TF('{0} SEMAINES', (n)))
            act.setCheckable(True)
            act.setChecked(n == self.nb_semaines)
            act.triggered.connect(lambda _=False, k=n: self._choisir_nb_semaines(k))
        menu.exec(b.mapToGlobal(QPoint(0, b.height())))

    def _choisir_nb_semaines(self, n):
        self.nb_semaines = n
        self.btns_vue["semaines"].setText(_TF('{0} SEMAINES', (n)))
        self.vue = "semaines"
        self.rafraichir()

    def _decaler_semaines(self, sens):
        """Roulette : tout le bloc avance ou recule d'une semaine."""
        deb = getattr(self.v_semaines, "debut", None) or (self.cur - timedelta(days=self.cur.weekday()))
        self.v_semaines.debut = deb + timedelta(7 * sens)
        self.cur = self.cur + timedelta(7 * sens)
        self.rafraichir()

    def _basculer_compteurs(self):
        self.compteurs_visibles = not self.compteurs_visibles
        self._maj_boutons_gauche()

    def _maj_boutons_gauche(self):
        """COMPTEURS allumé quand le bandeau est visible."""
        self.bande.setVisible(self.compteurs_visibles and not COMPTEURS_MASQUES)   # [MODE-AGENDA]
        self.btn_compteurs.setStyleSheet(self.style_or if self.compteurs_visibles else self.style_bouton)

    def _basculer_compteurs_planning(self):
        """[AGENDA-PLANNING] colonnes des compteurs montrées ou cachées (choix gardé)."""
        self.v_planning.compteurs_montres = not self.v_planning.compteurs_montres
        self.rafraichir(ligne_id=self.sel_id)
        self._enregistrer_fenetre()
        # dépliés : on va les voir à droite ; repliés : retour au matin
        h = self.v_planning.barre_h
        QTimer.singleShot(0, lambda: h.setValue(h.maximum() if self.v_planning.compteurs_montres else 0))

    def _basculer_plein(self):
        self.plein = not self.plein
        self._appliquer_plein()

    def _appliquer_plein(self):
        """Plein écran : colonnes de gauche et de droite cachées, dans toutes les vues."""
        self.gauche.setVisible(not self.plein)
        self.fiche.setVisible(not self.plein)
        # [AGENDA-PLEIN-ECRAN] 12/12 (demandé) : toujours rouge, même actif
        for b in (self.btn_plein_g, self.btn_plein_d):
            b.setText(_T('  Quitter plein écran  ') if self.plein else _T('  Plein écran  '))
            b.setStyleSheet(self.style_bouton)
            b.setToolTip(_T('Quitter le plein écran (les colonnes de gauche et de droite reviennent)')
                         if self.plein else
                         _T('Plein écran : cache le calendrier de gauche et la fiche de droite'))
        # [PLEIN-ECRAN-DROITE] 29/12 (demandé) : au bord droit dans toutes les vues.
        # Celui de gauche reste toujours caché : il ne sert qu'à garder le titre centré.
        self.btn_plein_g.setVisible(False)
        self.btn_plein_d.setVisible(True)

    def _maj_bouton_aujourdhui(self):
        """Or tant que le jour choisi est aujourd'hui, rouge sinon (12/12 : remis, demandé)."""
        auj = date.today()
        allume = self.cur == auj and (self.sel_date in (None, auj.isoformat()))
        # [AGENDA-NOM-DU-JOUR] 21/12 (demandé) : nom du jour ; même taille pour les deux
        # boutons, celle qui tient dans celui de gauche (274 px), le plus étroit
        texte = _TF("AUJOURD'HUI : {0} {1} {2}", (JOURS[auj.weekday()].upper()), (auj.day), (MOIS[auj.month - 1]))
        gros = self.style_auj_gros.replace("font-size:14px;", f"font-size:{_px_qui_tient(texte, 264, 14, 10)}px;")
        for b in (self.btn_aujourdhui, self.btn_aujourdhui_d):     # [AGENDA-AUJOURDHUI-DROITE]
            b.setText(texte)
            b.setStyleSheet((self.style_or if allume else self.style_bouton) + gros)   # [AGENDA-AUJOURDHUI-GROS]

    def _mois_defile(self, an, mois):
        """Roulette dans PLANNING : titre, compteurs et mini-calendrier suivent
        le mois affiché, sans recharger la vue."""
        if self.vue != "planning" or (an, mois) == (self.cur.year, self.cur.month):
            return
        self.gauche.cal.periode = (date(an, mois, 1), calendar.monthrange(an, mois)[1])
        self.cur = date(an, mois, min(self.cur.day, calendar.monthrange(an, mois)[1]))
        self.lbl_periode.setText(f"{MOIS[mois - 1]} {an}")
        self._compteurs()
        sel = date.fromisoformat(self.sel_date) if self.sel_date else None
        self.gauche.cal.afficher(self.cur, sel)
        self._maj_bouton_aujourdhui()

    def aller_au_mois(self, an, mois):
        """Flèches (ou menu des mois) du mini-calendrier : l'agenda suit,
        en gardant le même numéro de jour quand il existe dans ce mois."""
        if (an, mois) == (self.cur.year, self.cur.month):
            return
        jour = min(self.cur.day, calendar.monthrange(an, mois)[1])
        self.cur = date(an, mois, jour)
        self.rafraichir()

    def aller_au_jour(self, d_iso, ligne_id=None):
        self.cur = date.fromisoformat(d_iso)
        if "jour" in self.vues_visibles():       # [AGENDA-VUES-AFFICHEES] masquée : on reste dans la vue
            self.vue = "jour"
        self.rafraichir(ligne_id=ligne_id, d_iso=d_iso)

    def appliquer_mode(self, rafraichir=True):
        """[MODE-AGENDA] 17/12/2026 (demandé) : COMPTEURS, TÂCHES et NOTES cachés
        ou affichés selon le bouton MODE de COURRIER."""
        global COMPTEURS_MASQUES
        courrier = getattr(self, "_parent_courrier", None)
        try:
            caches = set(courrier.elements_caches_mode()) if hasattr(courrier, "elements_caches_mode") else set()
        except Exception:
            caches = set()
        # compteurs cachés : bouton COMPTEURS, cartes du haut, rubrique de la fiche
        # du jour et champs de la fenêtre Évènement (les nombres restent enregistrés)
        COMPTEURS_MASQUES = "compteurs" in caches
        self.btn_compteurs.setVisible(not COMPTEURS_MASQUES)
        self._maj_boutons_gauche()
        self.gauche.onglets_caches = caches & {"taches", "notes"}
        if rafraichir:
            self.rafraichir(ligne_id=self.sel_id, d_iso=self.sel_date)

    @_maj_d_un_coup()
    def rafraichir(self, ligne_id=None, d_iso=None):
        if d_iso:
            self.sel_date, self.sel_id = d_iso, ligne_id
        for v in (self.v_jour, self.v_semaine, self.v_semaines, self.v_mois, self.v_planning, self.v_annee):
            v.sel_date, v.sel_id = self.sel_date, self.sel_id
        for cle, b in self.btns_vue.items():
            b.setStyleSheet(self.style_or if cle == self.vue else self.style_bouton)
        c = self.cur
        self._regler_titre()               # [AGENDA-FLECHES-FIXES]
        if self.vue == "jour":                    # [AGENDA-JOUR]
            self.lbl_periode.setText(self._titre_jour(c))
            self.v_jour.afficher(c)
            self.pile.setCurrentWidget(self.scroll_jour)
        elif self.vue == "semaine":
            lundi = c - timedelta(days=c.weekday())
            self.lbl_periode.setText(self._titre_semaines(lundi, 1))
            self.v_semaine.afficher(lundi)
            self.pile.setCurrentWidget(self.scroll_semaine)
        elif self.vue == "semaines":
            # [AGENDA-SEMAINES] on garde le même début tant que le jour choisi
            # reste dans les semaines affichées (pas de saut à chaque clic)
            n = self.nb_semaines
            lundi = c - timedelta(days=c.weekday())
            deb = getattr(self.v_semaines, "debut", None)
            if deb and getattr(self.v_semaines, "nb", 0) == n and deb <= c < deb + timedelta(7 * n):
                lundi = deb
            self.lbl_periode.setText(self._titre_semaines(lundi, n))
            self.btns_vue["semaines"].setText(_TF('{0} SEMAINES', (n)))
            self.v_semaines.afficher(lundi, n)
            self.pile.setCurrentWidget(self.v_semaines)
        elif self.vue == "mois":
            self.lbl_periode.setText(f"{MOIS[c.month - 1]} {c.year}")
            self.v_mois.afficher(c.year, c.month)
            self.pile.setCurrentWidget(self.v_mois)
        elif self.vue == "planning":              # [AGENDA-PLANNING]
            self.lbl_periode.setText(f"{MOIS[c.month - 1]} {c.year}")
            v = self.v_planning
            # déjà à l'écran (jour modifié, choisi…) : rien ne bouge. Autre mois : son titre
            # en haut. Dans tous les cas, le jour choisi (ou affiché) reste visible
            jour = self.sel_date if d_iso else c.isoformat()
            saut = ((getattr(v, "an", None), getattr(v, "mois", None)) != (c.year, c.month)
                    and not (d_iso and v.jour_visible(jour)))
            v._chargement = True
            v.afficher(c.year, c.month)
            self.pile.setCurrentWidget(self.scroll_planning)

            def placer():
                if saut:
                    v.montrer_mois(c.year, c.month)
                if d_iso:
                    v.montrer_jour(jour)
                v._chargement = False
                v.update()
            QTimer.singleShot(0, placer)
        else:
            self.lbl_periode.setText(str(c.year))
            self.v_annee.afficher(c.year)
            self.pile.setCurrentWidget(self.v_annee)
        # [AGENDA-FLECHES-TITRE]
        nom = {"jour": _T('Jour'), "semaine": _T('Semaine'), "semaines": _T('Semaine'), "mois": _T('Mois'),
               "planning": _T('Mois'), "annee": _T('Année')}.get(self.vue)
        masc = nom in (_TE('Jour'), _TE('Mois'))
        for b, txt in ((self.btn_per_prec, _T('précédent') if masc else _T('précédente')),
                       (self.btn_per_suiv, "suivant" if masc else "suivante")):
            b.setVisible(nom is not None)
            if nom:
                b.setToolTip(_TF("{0} {1} (ou roulette sur l'agenda)", (nom), (txt)))
        self._compteurs()
        self._tic()
        self._maj_bouton_aujourdhui()
        self._appliquer_plein()
        self._maj_boutons_gauche()
        # [AGENDA-MINICAL-SEMAINE] semaine(s) affichée(s) en blé dans le mini-calendrier
        if self.vue == "jour":
            self.gauche.cal.periode = (c, 1)
        elif self.vue == "semaine":
            self.gauche.cal.periode = (c - timedelta(days=c.weekday()), 7)
        elif self.vue == "semaines":
            self.gauche.cal.periode = (self.v_semaines.debut, 7 * self.v_semaines.nb)
        elif self.vue in ("mois", "planning"):          # 09/12 (demandé) : le mois aussi
            self.gauche.cal.periode = (date(c.year, c.month, 1), calendar.monthrange(c.year, c.month)[1])
        else:
            self.gauche.cal.periode = None
        self.gauche.maj()
        self.fiche.afficher(self.sel_date, self.sel_id)
        self._maj_bouton_categories()

    # ── sélection (clic dans une vue, une carte, le mini-calendrier) ──
    def selectionner(self, d_iso, lid=None, naviguer=False):
        self.sel_date, self.sel_id = d_iso, lid
        self.cur = date.fromisoformat(d_iso)
        if naviguer:
            self.rafraichir(ligne_id=lid, d_iso=d_iso)
            return
        for v in (self.v_jour, self.v_semaine, self.v_semaines, self.v_mois, self.v_planning, self.v_annee):
            v.sel_date, v.sel_id = d_iso, lid
            v.update()
        self.gauche.cal.afficher(self.cur)
        self.fiche.afficher(d_iso, lid)
        self._maj_bouton_aujourdhui()

    # ── [AGENDA-REPOS] jours de repos (fenêtre RÉGLAGES) ──
    def basculer_repos(self, code):
        self.base.memoriser(self.cur.year, self.cur.month)
        self.base.basculer_repos(code)
        self._apres_categories()

    def basculer_jour_repos(self, j):
        """Clic sur le nom du jour : les deux demi-journées ensemble
        (toutes deux cochées si l'une ne l'est pas, sinon toutes deux décochées)."""
        demis = self.base.repos_demis()
        cocher = not ({f"{j}M", f"{j}A"} <= demis)
        self.base.memoriser(self.cur.year, self.cur.month)
        for code in (f"{j}M", f"{j}A"):
            if (code in demis) != cocher:
                self.base.basculer_repos(code)
        self._apres_categories()

    def couleur_repos(self, widget):
        def appliquer(bg):
            self.base.memoriser(self.cur.year, self.cur.month)
            self.base.changer_couleur_repos(bg or SANS_COULEUR_REPOS)
            self._apres_categories()
        self._choisir_couleur(widget, appliquer)

    # ── [AGENDA-MINICAL-REPOS] ──
    def regler_minical(self, **k):
        self.base.memoriser(self.cur.year, self.cur.month)
        self.base.regler_minical(**k)
        self._apres_categories()

    def regler_jour_actuel(self, **k):                # [AGENDA-JOUR-ACTUEL]
        self.base.memoriser(self.cur.year, self.cur.month)
        self.base.regler_jour_actuel(**k)
        self._apres_categories()

    def regler_jours_passes(self, **k):               # [AGENDA-JOURS-PASSES]
        self.base.memoriser(self.cur.year, self.cur.month)
        self.base.regler_jours_passes(**k)
        self._apres_categories()

    def regler_couleurs_vues(self, **k):              # [AGENDA-COULEURS-VUES]
        self.base.memoriser(self.cur.year, self.cur.month)
        self.base.regler_couleurs_vues(**k)
        self._apres_categories()

    def regler_planning(self, **k):                   # [AGENDA-REGLAGES-PLANNING]
        self.base.memoriser(self.cur.year, self.cur.month)
        self.base.regler_planning(**k)
        self._apres_categories()

    def regler_ligne_journee(self, **k):              # [AGENDA-LIGNE-JOURNEE]
        self.base.memoriser(self.cur.year, self.cur.month)
        self.base.regler_ligne_journee(**k)
        self._apres_categories()

    def regler_affichage_journee(self, **k):          # [AGENDA-AFFICHAGE-JOURNEE]
        self.base.memoriser(self.cur.year, self.cur.month)
        self.base.regler_affichage_journee(**k)
        self._apres_categories()

    def regler_fiche(self, **k):                      # [AGENDA-UN-AN-OPTION]
        self.base.memoriser(self.cur.year, self.cur.month)
        self.base.regler_fiche(**k)
        self._apres_categories()

    # ── [AGENDA-COMPTEURS-REGLABLES] 15/12 ──
    def _enregistrer_compteurs(self, liste):
        d = self.base.donnees
        d["compteurs"] = liste
        appliquer_compteurs(d)
        self._apres_categories()

    def regler_compteur(self, col, **k):
        """k : nom, bg, fg, total (None = simple compteur), carte (affichée ou non)."""
        self.base.memoriser(self.cur.year, self.cur.month)
        liste = compteurs_de(self.base.donnees)
        for e in liste:
            if e["col"] == col:
                e.update(k)
                if "total" in k and k["total"] is None:
                    e.pop("total", None)
        self._enregistrer_compteurs(liste)

    def couleur_compteur(self, col, widget):
        self._choisir_couleur(widget, lambda c: self.regler_compteur(
            col, bg=c or SANS_COULEUR_LIGNE, fg=texte_sur(c or SANS_COULEUR_LIGNE)))

    def renommer_compteur(self, col):
        from PySide6.QtWidgets import QInputDialog
        e = next((x for x in compteurs_de(self.base.donnees) if x["col"] == col), None)
        if e is None:
            return
        nom, ok = QInputDialog.getText(self._fen_cpt(), _T('COMPTEURS'),
                                       _T('Nom du compteur (carte et titre de sa colonne) :'), text=e["nom"])
        nom = nom.strip()
        if not ok or not nom or nom == e["nom"]:
            return
        self.base.memoriser(self.cur.year, self.cur.month)
        liste = compteurs_de(self.base.donnees)
        for x in liste:
            if x["col"] == col:
                x["nom"] = nom
                x.pop("titre", None)
        self._enregistrer_compteurs(liste)

    def total_compteur(self, col):
        from PySide6.QtWidgets import QInputDialog
        e = next((x for x in compteurs_de(self.base.donnees) if x["col"] == col), None)
        if e is None:
            return
        per = nom_periode(e.get("periode"))     # [AGENDA-REGLAGES-COMPTEURS]
        texte, ok = QInputDialog.getText(
            self._fen_cpt(), _T('COMPTEURS'),
            _TF('Plafond par {0} pour « {1} » (ex. 25 jours de congés par an,\n6 jours = 12 demi-journées par mois) : la carte montre ce qui reste,\net repart de zéro à chaque {2}. Vide = simple compteur, sans décompte.', (per), (e['nom']), (per)

),
            text=fmt_nombre(e["total"]) if e.get("total") is not None else "")
        if not ok:
            return
        t = lire_total(texte)
        if texte.strip() and t is None:
            QMessageBox.warning(self._fen_cpt(), _T('COMPTEURS'),
                                _TF("« {0} » n'est pas un nombre (ex. 25 ou 2,5).", (texte.strip())))
            return
        if t != e.get("total"):
            self.regler_compteur(col, total=t)

    def ajouter_compteur(self):
        from PySide6.QtWidgets import QInputDialog
        nom, ok = QInputDialog.getText(self._fen_cpt(), _T('COMPTEURS'),
                                       _T("Nom du nouveau compteur (ex. KM, HEURES SUP) :\nil a sa carte en haut de l'agenda et sa case dans chaque évènement."
))
        nom = nom.strip()
        if not ok or not nom:
            return
        self.base.memoriser(self.cur.year, self.cur.month)
        liste = compteurs_de(self.base.donnees)
        cid = etiquette_neuve(liste)
        pris = {e["bg"].upper() for e in liste}
        bg = next((c for c in COULEURS_NOUVEAUX if c not in pris), COULEURS_NOUVEAUX[0])
        liste.append({"col": cid, "nom": nom, "bg": bg, "fg": texte_sur(bg)})
        self._enregistrer_compteurs(liste)

    def supprimer_compteur(self, col):
        e = next((x for x in compteurs_de(self.base.donnees) if x["col"] == col), None)
        if e is None:
            return
        # [COMPTEUR-RECU-EVENEMENTS] 26/12/2026 : compteur partagé reçu, ses évènements partent avec lui si on veut
        nb, avec = len(evenements_recus(self.base, col)), False
        b = QMessageBox.StandardButton
        if nb:
            rep = QMessageBox.question(self._fen_cpt(), _T('COMPTEURS'),
                                       _TF("Supprimer le compteur « {0} » et tous ses nombres ?\n\nÉvènements reçus avec lui dans l'agenda : {1}.\nOui : les supprimer aussi.\nNon : supprimer le compteur, garder ces évènements.\n\nVos propres évènements ne sont pas touchés. Ctrl+Z dans l'agenda pour tout retrouver.", (e['nom']), (nb)


),
                                       b.Yes | b.No | b.Cancel, b.Cancel)
            if rep not in (b.Yes, b.No):
                return
            avec = rep == b.Yes
        elif QMessageBox.question(self._fen_cpt(), _T('COMPTEURS'),
                                  _TF("Supprimer le compteur « {0} » ?\n\nSa colonne et tous ses nombres, sur toutes les années, sont effacés (Ctrl+Z dans l'agenda pour les retrouver).", (e['nom'])
)) \
                != b.Yes:
            return
        self.base.memoriser(self.cur.year, self.cur.month, tout=True)
        liste = compteurs_de(self.base.donnees)
        if avec:
            supprimer_evenements_recus(self.base, col)
        retirer_nombres_compteur(self.base.lignes, col)
        self._enregistrer_compteurs([x for x in liste if x["col"] != col])

    def basculer_categorie(self, bg):
        self.base.basculer_cache(bg)
        self.base.enregistrer()
        QTimer.singleShot(0, lambda: self.rafraichir(ligne_id=self.sel_id, d_iso=self.sel_date))

    def renommer_categorie(self, bg, nom):
        from PySide6.QtWidgets import QInputDialog
        nouveau, ok = QInputDialog.getText(self.fen_categories or self, _T('CATÉGORIES'),
                                           _T('Nom de cette catégorie :'), text=nom)
        if ok and nouveau.strip():
            self.base.memoriser(self.cur.year, self.cur.month)
            self.base.renommer_couleur(bg, nouveau.strip().upper())
            self._apres_categories()

    def _apres_categories(self):
        self.base.enregistrer()
        if self.fen_categories is not None:
            QTimer.singleShot(0, self.fen_categories.maj)
        if getattr(self, "fen_compteurs", None) is not None:       # [AGENDA-REGLAGES-COMPTEURS]
            QTimer.singleShot(0, self.fen_compteurs.maj)
        self._maj_bouton_categories()
        QTimer.singleShot(0, lambda: self.rafraichir(ligne_id=self.sel_id, d_iso=self.sel_date))

    def _choisir_couleur(self, widget, rappel):
        """Nuancier d'Excel 2003 sous le widget, + AUTRE COULEUR… (toutes les couleurs)."""
        from PySide6.QtWidgets import QWidgetAction
        menu = QMenu(widget)
        pal = PanneauPalette([(SANS_COULEUR, None), (_T('AUTRE COULEUR…'), "__autre__")], self.style_bouton)
        act = QWidgetAction(menu)
        act.setDefaultWidget(pal)
        menu.addAction(act)

        def choix(c):
            menu.close()
            if c == "__autre__":
                q = QColorDialog.getColor(QColor("#FFFFFF"), self.fen_categories or self, _T('Couleur de la catégorie'))
                if not q.isValid():
                    return
                c = q.name()
            rappel(c.upper() if c else None)          # [SANS-COULEUR] None
        pal.choisi.connect(choix)
        menu.exec(widget.mapToGlobal(QPoint(0, widget.height())))

    def _code_sans_couleur(self):
        """[SANS-COULEUR] premier code libre : ni dans la liste, ni resté dans des cases."""
        return next((c for c in SANS_COULEUR_AGENDA if self.base.categorie(c) is None
                     and not self.base.compter_cases(c)), SANS_COULEUR_AGENDA[-1])

    def couleur_categorie(self, ancien, widget):
        def appliquer(nouveau):
            if nouveau is None:                       # [SANS-COULEUR]
                nouveau = ancien.upper() if est_sans_couleur(ancien) else self._code_sans_couleur()
            if nouveau == ancien.upper():
                return
            if self.base.categorie(nouveau) is not None:
                QMessageBox.warning(self.fen_categories or self, _T('CATÉGORIES'),
                                    _TF('La couleur {0} est déjà celle de la catégorie « {1} ».', (nouveau), (self.base.categorie(nouveau).get('nom', ''))
))
                return
            n = self.base.compter_cases(ancien)
            recolorer = False
            if n:
                r = QMessageBox.question(
                    self.fen_categories or self, _T('CATÉGORIES'),
                    _TF("{0} demi-journée{1} de l'agenda {2} la couleur de cette catégorie.\n\nLes recolorer aussi avec la nouvelle couleur ?\n(Non : seule la catégorie change de couleur)", (n), ('s' if n > 1 else ''), (_T('ont') if n > 1 else 'a')

),
                    QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
                    | QMessageBox.StandardButton.Cancel, QMessageBox.StandardButton.Yes)
                if r == QMessageBox.StandardButton.Cancel:
                    return
                recolorer = r == QMessageBox.StandardButton.Yes
            self.base.memoriser(self.cur.year, self.cur.month, tout=recolorer)
            self.base.changer_couleur_categorie(ancien, nouveau, recolorer)
            self._apres_categories()
            self.lbl_bas.setText(_T('Couleur de la catégorie changée (Ctrl+Z pour revenir)'))
        self._choisir_couleur(widget, appliquer)

    def nouvelle_categorie(self, widget):
        from PySide6.QtWidgets import QInputDialog
        nom, ok = QInputDialog.getText(self.fen_categories or self, _T('NOUVELLE CATÉGORIE'), _T('Nom de la catégorie :'))
        if not ok or not nom.strip():
            return

        def appliquer(bg):
            bg = bg or self._code_sans_couleur()      # [SANS-COULEUR]
            if self.base.categorie(bg) is not None:
                QMessageBox.warning(self.fen_categories or self, _T('CATÉGORIES'),
                                    _TF('La couleur {0} est déjà celle de la catégorie « {1} ».', (bg), (self.base.categorie(bg).get('nom', ''))
))
                return
            self.base.memoriser(self.cur.year, self.cur.month)
            self.base.ajouter_categorie(bg, nom.strip().upper())
            self._apres_categories()
        self._choisir_couleur(widget, appliquer)

    def deplacer_categorie(self, origine, cible):
        """[AGENDA-TRI-CATEGORIES] flèches ▲ ▼ ou glisser-déposer."""
        self.base.memoriser(self.cur.year, self.cur.month)
        if self.base.deplacer_categorie(origine, cible):
            self._apres_categories()

    def supprimer_categorie(self, bg, nom):
        if QMessageBox.question(self.fen_categories or self, _T('CATÉGORIES'),
                                _TF('Retirer la catégorie « {0} » de la liste ?\n\nLes cases gardent leur couleur (Ctrl+Z pour revenir).', (nom)
)) \
                != QMessageBox.StandardButton.Yes:
            return
        self.base.memoriser(self.cur.year, self.cur.month)
        self.base.supprimer_categorie(bg)
        self._apres_categories()

    # [AGENDA-CATEGORIES] fenêtre à part, ouverte par le bouton du haut
    def _ouvrir_compteurs(self):
        """[AGENDA-REGLAGES-COMPTEURS] fenêtre RÉGLAGES COMPTEURS (2e clic : la ferme)."""
        if self.fen_compteurs is None:
            self.fen_compteurs = FenetreReglagesCompteurs(self)
            b = self.btn_reglages_cpt
            p = b.mapToGlobal(b.rect().bottomLeft())
            self.fen_compteurs.move(p.x(), p.y() + 6)
        if self.fen_compteurs.isVisible():
            self.fen_compteurs.close()
            return
        self.fen_compteurs.maj()
        self.fen_compteurs.show()
        self.fen_compteurs.raise_()
        self.fen_compteurs.activateWindow()

    def _fen_cpt(self):
        """Fenêtre au-dessus de laquelle s'ouvrent les questions sur les compteurs."""
        f = getattr(self, "fen_compteurs", None)
        return f if f is not None and f.isVisible() else self

    def deplacer_compteur(self, col, sens):
        """[AGENDA-REGLAGES-COMPTEURS] ▲ ▼ : ordre des cartes (pas celui des colonnes du .xlsx)."""
        liste = compteurs_de(self.base.donnees)
        i = next((k for k, e in enumerate(liste) if e["col"] == col), None)
        if i is None or not 0 <= i + sens < len(liste):
            return
        self.base.memoriser(self.cur.year, self.cur.month)
        liste[i], liste[i + sens] = liste[i + sens], liste[i]
        self._enregistrer_compteurs(liste)

    def _ouvrir_categories(self):
        if self.fen_categories is None:
            self.fen_categories = FenetreCategories(self)
            b = self.btn_categories
            p = b.mapToGlobal(b.rect().bottomLeft())
            self.fen_categories.move(p.x() - 140, p.y() + 6)
        if self.fen_categories.isVisible():
            self.fen_categories.close()
            return
        self.fen_categories.maj()
        self.fen_categories.show()
        self.fen_categories.raise_()
        self.fen_categories.activateWindow()
        QTimer.singleShot(0, lambda: _hauteur_ecran(self.fen_categories))   # [REGLAGES-HAUTEUR-ECRAN]
        self._maj_bouton_categories()

    def _maj_bouton_categories(self):
        """Or = fenêtre ouverte ; le nombre de couleurs cachées reste visible même fermée."""
        n = len(self.base.caches())
        self.btn_categories.setText(_TF('RÉGLAGES AGENDA ({0} catégorie{1} cachée{2})', (n), ('s' if n > 1 else ''), ('s' if n > 1 else ''))
                                    if n else _T('RÉGLAGES AGENDA'))
        ouverte = self.fen_categories is not None and self.fen_categories.isVisible()
        self.btn_categories.setStyleSheet(self.style_or if ouverte else self.style_bouton)

    def tout_categories(self, afficher):
        caches = self.base.caches()
        for e in self.base.donnees.get("palette", []):
            bg = e.get("bg")
            if bg and ((bg in caches) == afficher):
                self.base.basculer_cache(bg)
        self.base.enregistrer()
        if self.fen_categories is not None:
            self.fen_categories.maj()
        QTimer.singleShot(0, lambda: self.rafraichir(ligne_id=self.sel_id, d_iso=self.sel_date))

    def ajouter_partage(self, element):
        """[PARTAGE-ELEMENT] évènement ou compteur reçu, accepté par l'utilisateur. Lève OSError."""
        places = ajouter_partage_agenda(self.base, element)
        if places:
            d0, lid = places[0]
            self.cur = date.fromisoformat(d0)
            self.rafraichir(ligne_id=lid, d_iso=d0)
        else:
            self._apres_categories()

    # ── [AGENDA-NOUVEL-EVENEMENT] ──
    def nouvel_evenement(self, d_iso=None, ancien=None, heure=None, compteur=None):
        d_iso = d_iso or getattr(self, "sel_date", None) or self.cur.isoformat()
        dlg = FenetreEvenement(self, d_iso, ancien, heure=heure, compteur=compteur)
        if dlg.exec() != QDialog.DialogCode.Accepted or not dlg.resultat:
            return
        ev = dlg.resultat
        if ancien and ancien.get("serie_entiere"):     # [AGENDA-MODIFIER-SERIE]
            self.base.memoriser(0, 1, tout=True)       # un seul Ctrl+Z
            nb = modifier_serie(self.base, ancien, ev)
            self.base.enregistrer()
            self.rafraichir(ligne_id=ancien.get("ligne"), d_iso=ancien["date"])
            self.lbl_bas.setText(_TF('Série « {0} » modifiée : {1} date(s) (Ctrl+Z pour annuler)', (ev['titre'] or ev['lieu']), (nb)
))
            return
        chemin = ev["chemin"]
        meme = os.path.normcase(os.path.abspath(chemin)) == os.path.normcase(os.path.abspath(self.base.chemin))
        base = self.base if meme else BaseAgenda(self.dossier_app, chemin)
        jours = jours_evenement(ev)
        copie = bool(ancien and ancien.get("copie"))     # [AGENDA-COPIER-EVENEMENT]
        if copie:
            # l'original reste où il est : jamais effacé, et pas recopié sur sa
            # propre date (même agenda) quand la répétition part de ce jour-là
            if meme:
                jours = [j for j in jours if j[0].isoformat() != ancien["date"]]
            ancien = None
        annees = {l["date"][:4] for l in base.lignes}
        manquantes = sorted({d.year for d, _, _ in jours if str(d.year) not in annees})
        if meme:
            base.memoriser(0, 1, tout=True)       # Ctrl+Z retire tout l'évènement (ou la modification)
        ligne_ancienne = None
        if ancien and ancien.get("repos"):
            # [AGENDA-REPOS-COMME-EVENEMENT] le repos modifié n'est plus un repos ce jour-là :
            # il est remplacé par l'évènement écrit (un seul Ctrl+Z remet tout)
            if not meme:
                self.base.memoriser(0, 1, tout=True)
            self.base.retirer_repos(ancien["date"], ancien["demi"])
            if not meme:
                self.base.enregistrer()
        elif ancien and not meme:
            # déplacé vers un autre agenda : effacé de celui-ci (Ctrl+Z le remet ici)
            self.base.memoriser(0, 1, tout=True)
            l_anc = _retirer_evenement(self.base, ancien)
            if l_anc is not None and Rangement.vide(l_anc):
                Rangement.effacer_nombres(l_anc, ev["calculs"])
            self.base.enregistrer()
        if ancien and meme and not ancien.get("repos"):
            # [AGENDA-MODIFIER-EVENEMENT] l'ancien est effacé, le nouveau écrit
            # à sa place (même ligne si la demi-journée est libre) : un seul Ctrl+Z
            ligne_ancienne = _retirer_evenement(base, ancien)
        if manquantes and VERSION_UTILISATEURS:
            # [VERSION-SANS-TABLEUR] pas de question technique : l'année est créée
            for an in manquantes:
                base.creer_annee(an)
            manquantes = []
        if manquantes:
            liste = ", ".join(map(str, manquantes))
            mb = QMessageBox(QMessageBox.Icon.Question, _T('Nouvel évènement'),
                             _TF("L'année {0} n'existe pas encore dans l'agenda « {1} ».\n\nLa créer ? (sinon, ces dates sont laissées de côté)", (liste), (base.nom)
),
                             QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, self)
            mb.setWindowModality(Qt.WindowModality.WindowModal)     # ne bloque que l'agenda
            if mb.exec() == QMessageBox.StandardButton.Yes:
                for an in manquantes:
                    base.creer_annee(an)
            else:
                jours = [j for j in jours if j[0].year not in manquantes]
        if not jours:
            if meme and base.pile:
                base.annuler() if ancien else base.pile.pop()
            elif ancien:
                self.base.annuler()            # rien écrit ailleurs : l'évènement revient ici
                self.rafraichir(d_iso=ancien["date"])
            return
        if ancien and meme and ancien.get("recu"):     # [COMPTEUR-RECU-EVENEMENTS] modifié : toujours lié
            ev["recu"] = ancien["recu"]
        places = placer_evenement(base, ev, jours)
        # [AGENDA-CALCULS-EVENEMENT] les calculs suivent l'évènement
        if (ligne_ancienne is not None and ligne_ancienne["id"] not in {lid for _, lid in places}
                and Rangement.vide(ligne_ancienne)):
            Rangement.effacer_nombres(ligne_ancienne, ev["calculs"])
        # [AGENDA-NOMBRES-PAR-EVENEMENT] à sa place, il reprend ses nombres ; ailleurs, ils s'ajoutent à ce qui
        # est déjà compté ce jour-là (avant : un nouvel évènement effaçait le nombre du jour)
        for (_d, demi, _h), (_j, lid) in zip(jours, places):
            l = base.ligne(lid)
            en_place = ligne_ancienne is not None and ligne_ancienne["id"] == lid
            for col, v in ev["calculs"].items():
                if en_place:
                    _poser_nombre_demi(l, demi, col, v)
                elif v:
                    _poser_nombre_demi(l, demi, col, _nombre_demi(l, demi, col) + v)
        if (ligne_ancienne is not None and not Rangement.du_jour(ligne_ancienne)
                and ligne_ancienne["id"] not in {lid for _, lid in places}
                and Rangement.vide(ligne_ancienne)):
            base.supprimer(ligne_ancienne)       # ligne ajoutée restée vide
        base.enregistrer()
        nb = len({d for d, _ in places})
        nom = ev["titre"] or ev["lieu"]
        texte = (_TF('Évènement « {0} » ', (nom)) + (_T('modifié') if ancien and not ancien.get("brouillon")
                                             else _T('copié') if copie else _T('écrit'))
                 + (_TF(' sur {0} jours', (nb)) if nb > 1 else ""))
        if meme:
            d0, lid = places[0]
            self.cur = date.fromisoformat(d0)
            self.rafraichir(ligne_id=lid, d_iso=d0)
        else:
            texte += _TF(" dans l'agenda « {0} »", (base.nom))
            if ancien:
                self.rafraichir(d_iso=ancien["date"])
        if ancien or (copie and meme):
            texte += _T(' (Ctrl+Z pour annuler)')
        self.lbl_bas.setText(texte)

    def modifier_evenement(self, ev):
        """[AGENDA-MODIFIER-EVENEMENT] 10/12 (demandé) : la fenêtre « Nouvel
        évènement » pré-remplie. Seule la case cliquée change (un jour d'un
        évènement sur plusieurs jours, une date d'une série)."""
        if ev.get("repos"):
            # [AGENDA-REPOS-COMME-EVENEMENT] 17/12 (demandé) : la fenêtre pré-remplie
            # (REPOS, couleur du repos, journée ou demi-journée) ; à l'enregistrement,
            # le repos de ce jour devient un évènement ordinaire, modifiable comme les autres
            self.nouvel_evenement(ev["date"], ancien=dict(
                ev, brouillon=True, fg_case=None, calculs={}))
            return
        l = self.base.ligne(ev["ligne"])
        if l is None:
            return
        demi = "M" if ev["demi"] == "J" else ev["demi"]
        _h, titre, lieu = Rangement.textes(l, demi)
        infos = Rangement.infos(l, demi)
        ev = dict(ev, titre=titre, lieu=lieu, fg_case=Rangement.couleur_texte(l, demi),
                  desc=infos.get("desc", ""), desc_plage=bool(infos.get("desc_plage")),
                  taille=infos.get("taille"), recu=infos.get("recu"),
                  calculs={col: _nombre_demi(l, demi, col) or None for col, _ in COMPTEURS})
        self.nouvel_evenement(ev["date"], ancien=ev)

    def supprimer_evenement(self, ev):
        """[AGENDA-SUPPR-EVENEMENT] 10/12 : croix ou clic droit dans SEMAINE,
        JOUR, SEMAINES, MOIS. La moitié
        (ou la journée) de l'évènement est vidée et repasse en vert neutre ;
        s'il ne reste rien sur la ligne, ses calculs (HEURES, C, FRAIS…) sont
        effacés et une ligne ajoutée sous le jour est supprimée (la ligne du
        jour reste, avec sa date). Ctrl+Z annule."""
        if ev.get("repos"):
            # [AGENDA-REPOS-EXCEPTIONS] 17/12 (demandé) : seulement ce jour-là
            d = date.fromisoformat(ev["date"])
            self.base.memoriser(d.year, d.month)
            self.base.retirer_repos(ev["date"], ev["demi"])
            self.base.enregistrer()
            self.rafraichir(ligne_id=None, d_iso=ev["date"])
            self.lbl_bas.setText(_TF('Repos du {0} {1} retiré (Ctrl+Z pour annuler)', (d.day), (MOIS[d.month - 1].lower())))
            return
        l = self.base.ligne(ev["ligne"])
        if l is None:
            return
        self.base.memoriser(0, 1, tout=True)      # un seul Ctrl+Z
        _retirer_evenement(self.base, ev)
        ligne_vide = Rangement.vide(l)     # une heure seule ne compte pas
        if ligne_vide:
            Rangement.effacer_nombres(l, [col for col, _ in COMPTEURS])
            if not Rangement.du_jour(l):
                self.base.supprimer(l)
        self.base.enregistrer()
        self.rafraichir(ligne_id=l["id"] if Rangement.du_jour(l) or not ligne_vide else None, d_iso=l["date"])
        nom = ev["titre"] or ev["lieu"]
        self.lbl_bas.setText(_TF('Évènement « {0} » supprimé (Ctrl+Z pour annuler)', (nom)))

    def supprimer_serie(self, ev):
        """[AGENDA-SUPPR-SERIE] 10/12 (demandé) : clic droit « Supprimer toute la
        série » ; toutes les dates de l'évènement répété (même numéro de série)
        sont vidées comme par la croix, après confirmation. Un seul Ctrl+Z."""
        serie = ev.get("serie")
        if not serie:
            return
        cases = cases_serie(self.base, serie)
        if not cases:
            return
        dates = sorted({l["date"] for l, _ in cases})
        f = lambda iso: date.fromisoformat(iso).strftime("%d/%m/%Y")
        nom = ev.get("titre") or ev.get("lieu") or _T('sans titre')
        etendue = _TF('le {0}', (f(dates[0]))) if len(dates) == 1 else _TF('du {0} au {1}', (f(dates[0])), (f(dates[-1])))
        rep = QMessageBox.question(
            self, _T('SUPPRIMER LA SÉRIE'),
            _TF("Supprimer l'évènement « {0} » sur {1} date(s), {2} ?\n\nCtrl+Z permet d'annuler.", (nom.replace('<', '‹')), (len(dates)), (etendue)
),
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No)
        if rep != QMessageBox.StandardButton.Yes:
            return
        self.base.memoriser(0, 1, tout=True)      # un seul Ctrl+Z
        for l, demi in cases:
            _retirer_evenement(self.base, {"ligne": l["id"], "demi": demi})
        for l in {id(l): l for l, _ in cases}.values():
            if Rangement.vide(l):
                Rangement.effacer_nombres(l, [col for col, _ in COMPTEURS])
                if not Rangement.du_jour(l):
                    self.base.supprimer(l)
        self.base.enregistrer()
        self.rafraichir(ligne_id=None, d_iso=ev.get("date"))
        self.lbl_bas.setText(_TF('Série « {0} » supprimée : {1} date(s) (Ctrl+Z pour annuler)', (nom), (len(dates))))

    def annuler(self):
        prefixe = self.base.annuler()
        if prefixe is None:
            self.lbl_bas.setText(_T('Rien à annuler'))
            return
        self._apres_annulation(prefixe)
        self.lbl_bas.setText(_T('Dernière modification annulée'))

    def retablir(self):
        """RÉTABLIR (Ctrl+Y) : refait ce que Ctrl+Z a défait."""
        prefixe = self.base.retablir()
        if prefixe is None:
            self.lbl_bas.setText(_T('Rien à rétablir'))
            return
        self._apres_annulation(prefixe)
        self.lbl_bas.setText(_T('Modification rétablie'))

    def revenir_a_sauvegarde(self, copie):
        """[AGENDA-REVENIR-SAUVEGARDE] remet l'agenda dans l'état d'une copie datée ; l'état
        actuel est copié avant : on peut revenir en arrière de ce retour en arrière."""
        b, fen = self.base, self.fen_categories or self
        if QMessageBox.question(fen, _T('SAUVEGARDES'),
                                _TF("Remettre l'agenda « {0} » tel qu'il était le {1} ?\n\nL'état actuel est gardé lui aussi dans les sauvegardes.\nÀ la prochaine synchro, le téléphone suivra ce retour en arrière.", (b.nom), (libelle_sauvegarde(copie))

)) \
                != QMessageBox.StandardButton.Yes:
            return
        try:
            with open(copie, "r", encoding="utf-8") as fh:
                donnees = json.load(fh)
            if not isinstance(donnees.get("lignes", donnees.get(Rangement.CLE)), list):
                raise ValueError(_T("ce n'est pas un agenda"))
        except Exception as e:
            QMessageBox.warning(fen, _T('SAUVEGARDES'), _TF('Sauvegarde illisible : {0}', (e)))
            return
        b.copier_sauvegarde()                    # l'état actuel, avant de le remplacer
        b.donnees = donnees
        b._mettre_au_format()
        b.pile, b.pile_retablir = [], []
        b._reindexer()
        b.enregistrer()
        appliquer_compteurs(b.donnees)
        self._maj_bouton_categories()
        self.rafraichir(d_iso=self.cur.isoformat())
        for f in (self.fen_categories, self.fen_compteurs):
            if f is not None and f.isVisible():
                QTimer.singleShot(0, f.maj)
        self.lbl_bas.setText(_TF('Agenda remis à la sauvegarde du {0}', (libelle_sauvegarde(copie))))

    def _apres_annulation(self, prefixe):
        appliquer_compteurs(self.base.donnees)       # [AGENDA-COMPTEURS-REGLABLES]
        if self.fen_categories is not None and self.fen_categories.isVisible():
            QTimer.singleShot(0, self.fen_categories.maj)      # [AGENDA-REPOS] cases à jour
        if prefixe.startswith("__"):          # annulation de toutes les lignes (colonne)
            an, mois = self.cur.year, self.cur.month
        else:
            an, mois = int(prefixe[:4]), int(prefixe[5:7])
        if (self.cur.year, self.cur.month) != (an, mois):
            self.cur = date(an, mois, 1)
        self.rafraichir(ligne_id=None, d_iso=None)

    # ── compteurs et barre du bas ──
    @_maj_d_un_coup("lay_bande")
    def _compteurs(self):
        if self.fen_liste_compteur is not None:      # [AGENDA-LISTE-COMPTEUR-LIBRE]
            QTimer.singleShot(0, self.fen_liste_compteur.maj)
        _vider_layout(self.lay_bande)
        an, mois = self.cur.year, self.cur.month
        s_an = self.base.sommes(f"{an}-")
        s_mo = self.base.sommes(f"{an}-{mois:02d}-")
        # [AGENDA-COMPTEURS-REGLABLES] 15/12 : une carte par compteur (RÉGLAGES → COMPTEURS) ;
        # avec un total par an, c'est un décompteur : « Congés restants 8 / 56 »
        # [AGENDA-REGLAGES-COMPTEURS] 17/12 (demandé) : la carte suit la période du
        # compteur (semaine, mois, année) ; le plafond décompte sur cette période
        nm = MOIS[mois - 1].lower()
        j_ref = date.fromisoformat(self.sel_date) if self.sel_date else date.today()
        if (j_ref.year, j_ref.month) != (an, mois):
            j_ref = date.today() if (date.today().year, date.today().month) == (an, mois) else date(an, mois, 1)
        lundi = j_ref - timedelta(days=j_ref.weekday())
        s_se = sommes_entre(self.base, lundi.isoformat(), (lundi + timedelta(days=6)).isoformat())
        sem = _TF('sem. {0}', (j_ref.isocalendar()[1]))
        cartes = []
        for e in compteurs_de(self.base.donnees):
            if not e.get("carte", True):
                continue
            col, tot, u = e["col"], e.get("total"), e.get("unite") or ""
            per = e.get("periode") or "an"
            n = lambda x: fmt_compteur(x, e) or "0"     # [AGENDA-KM-SANS-VIRGULE]
            if per == "semaine":
                lib, somme, sous = sem, s_se[col], _TF('{0} : {1}', (nm), (n(s_mo[col])))
            elif per == "mois":
                lib, somme, sous = nm, s_mo[col], _TF('{0} : {1}', (an), (n(s_an[col])))
            elif per == "jour":                       # [AGENDA-UNITES-PERIODES]
                lib = f"{j_ref.day} {nm}"
                somme, sous = self.base.sommes(j_ref.isoformat())[col], _TF('{0} : {1}', (nm), (n(s_mo[col])))
            elif lire_periode(per):
                d0, d1 = bornes_periode(per, j_ref)
                lib = nom_periode(per)
                somme, sous = sommes_entre(self.base, d0.isoformat(), d1.isoformat())[col], _TF('{0} : {1}', (nm), (n(s_mo[col])))
            else:
                lib, somme, sous = str(an), s_an[col], _TF('{0} : {1}', (nm), (n(s_mo[col])))
            if tot is not None:
                # 15/12 (demandé) : « KM / restants », plafond puis reste
                # 17/12 (demandé) : plus de « / restants » ni de 3e ligne (« janvier : 0 ») :
                # la liste au clic les donne ; la bande est moins haute
                cartes.append((f"{e['nom']} {lib}", avec_euro(f"{n(tot)} / {n(tot - somme)}", e),   # 17/12 (demandé) : sans unité sur la carte
                               _T('pris ') + sous if per == "an" else sous, e["bg"], e["fg"], col))
            else:
                cartes.append((f"{e['nom']} ({lib})", avec_euro(n(somme), e), sous, e["bg"], e["fg"], col))
        for titre, val, sous, bg, fg, col in cartes:
            # [AGENDA-COMPTEURS-SANS-TABLEUR] 17/12 (demandé) : clic = jours comptés
            f = _Carte(lambda double=False, c=col: None if double else self.liste_compteur(c),
                       col=col, nom=next((x["nom"] for x in compteurs_de(self.base.donnees) if x["col"] == col), col),
                       menu=lambda c: self.nouvel_evenement(compteur=c))
            f.setToolTip(_T("Clic : les jours comptés dans l'année\nGlisser sur un jour : nouvel évènement avec ce compteur\nClic droit : nouvel évènement avec ce compteur"

))
            f.setStyleSheet(f"QFrame{{background:{bg};border-radius:3px;}} QLabel{{color:{fg};border:none;}}")
            l = QVBoxLayout(f)
            l.setContentsMargins(10, 3, 10, 3)
            l.setSpacing(0)
            for t, css in ((titre, "font-size:11px;"), (val, "font-size:17px;font-weight:bold;")):
                q = QLabel(t)
                q.setStyleSheet(css)
                l.addWidget(q)
            f.setMinimumWidth(120)
            self.lay_bande.addWidget(f)
        self.lay_bande.addStretch(1)
        info = QLabel(_T("Clic sur une carte : les jours comptés.\nValeur d'un jour : fiche du jour ou évènement."
))
        info.setStyleSheet("color:#999;")
        self.lay_bande.addWidget(info)

    # ── [AGENDA-COMPTEURS-SANS-TABLEUR] 17/12 (demandé) ──
    # Appelés depuis un clic sur une carte qui sera reconstruite : on attend la
    # fin du clic (sinon la carte est détruite pendant son propre clic).
    def modifier_compteur_du_jour(self, d_iso, col):
        QTimer.singleShot(0, lambda: self._modifier_compteur_du_jour(d_iso, col))

    def _modifier_compteur_du_jour(self, d_iso, col):
        l = _ligne_principale(self.base, d_iso)
        if l is None:
            return
        dlg = FenetreValeurCompteur(self, d_iso, col)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        if Rangement.nombre(l, col) == dlg.valeur:
            return
        d = date.fromisoformat(d_iso)
        self.base.memoriser(d.year, d.month)
        Rangement.poser_nombre(l, col, dlg.valeur)
        self.base.enregistrer()
        self.rafraichir(ligne_id=self.sel_id, d_iso=d_iso)
        nom = titre_compteur(self.base.donnees, col)
        self.lbl_bas.setText(_TF('{0} du {1} {2} : {3} (Ctrl+Z pour annuler)', (nom), (d.day), (MOIS[d.month - 1].lower()), (fmt_nombre(dlg.valeur) or _T('effacé'))
))

    def liste_compteur(self, col):
        QTimer.singleShot(0, lambda: self._liste_compteur(col))

    def _liste_compteur(self, col):
        if self.fen_liste_compteur is None:
            self.fen_liste_compteur = FenetreListeCompteur(self, col, self.cur.year)
        self.fen_liste_compteur.montrer(col, self.cur.year)

    def _tic(self):
        """Barre du bas : prochain rendez-vous d'aujourd'hui avec une heure."""
        auj = date.today().isoformat()
        # passage à minuit, agenda ouvert : on redessine pour que l'or passe au nouveau jour
        if getattr(self, "_jour_dessine", auj) != auj:
            self._jour_dessine = auj
            QTimer.singleShot(0, lambda: self.rafraichir(ligne_id=self.sel_id, d_iso=self.sel_date))
        else:
            self._jour_dessine = auj
        # [AGENDA-HEURE-PASTILLE] le trait et la pastille de l'heure suivent la minute
        for v in (self.v_jour, self.v_semaine):
            if v.isVisible():
                v.update()
        maintenant = datetime.now().hour * 60 + datetime.now().minute
        proch = sorted((e for e in evenements_jour(self.base, auj) if e["deb"] is not None and e["deb"] > maintenant),
                       key=lambda e: e["deb"])
        if proch:
            e = proch[0]
            reste = e["deb"] - maintenant
            dans = (f"{reste // 60} h {reste % 60:02d}" if reste >= 60 else f"{reste} min")
            self.lbl_bas.setText(_TF('{0} dans {1}', (e['titre']), (dans)) + (f" · {e['lieu']}" if e["lieu"] else ""))
        else:
            self.lbl_bas.setText(_T("Plus de rendez-vous à heure fixe aujourd'hui"))

    def _exporter_xlsx(self):
        """[AGENDA-EXPORTER-XLSX] 14/12 : copie de l'agenda en .xlsx ; l'agenda ouvert reste le .json."""
        from PySide6.QtWidgets import QFileDialog
        chemin, _ = QFileDialog.getSaveFileName(
            self, _T('EXPORTER EN .XLSX'),
            os.path.join(dossier_agendas(self.dossier_app), self.base.nom + ".xlsx"),
            _T('Classeur Excel (*.xlsx)'))
        if not chemin:
            return
        if not chemin.lower().endswith(".xlsx"):
            chemin += ".xlsx"
        try:
            exporter_xlsx(self.base, chemin)
        except Exception as e:
            QMessageBox.warning(self, _T('EXPORTER EN .XLSX'), _TF('Export impossible : {0}\n\n(Le fichier est peut-être ouvert ?)', (e)
))
            return
        self.lbl_bas.setText(_TF('Exporté en .xlsx : {0}', (os.path.basename(chemin))))


# ═════════════════════════ [AGENDA-SYNCHRO] 15/12/2026 (demandé) ═════════════════════════
# Synchro avec l'AGENDA du téléphone (COURRIER ADRIEN ANDROID). Le téléphone a une liste
# d'évènements (règle de répétition comprise) ; ici, les évènements sont écrits dans les lignes
# de l'agenda. On traduit les deux sens :
#  - agenda → évènements : chaque demi-journée écrite est un évènement ; celles d'une même
#    « serie » sur des jours qui se suivent n'en font qu'un (du … au) ; celles posées par la synchro
#    portent « tid » (l'id du téléphone) et refont l'évènement d'origine, répétition comprise ;
#  - évènements → agenda : placer_evenement, comme la fenêtre « Nouvel évènement » ; un évènement
#    qui garde les mêmes jours est réécrit à sa place (les colonnes de calcul de la ligne restent).
# Fusion à trois : le téléphone, l'agenda et la « base » (agenda_synchro.json : l'état commun
# à la fin de la dernière synchro) disent qui a changé quoi. Changé des deux côtés : le plus
# récent l'emporte (côté PC, la date est celle du fichier de l'agenda). Seul l'agenda principal
# (AGENDA.json) est synchronisé.

FICHIER_AGENDA_SYNCHRO = "agenda_synchro.json"
_CHAMPS_SYNCHRO = ("titre", "lieu", "desc", "du", "au", "journee", "deb", "fin", "bg", "rep", "jusqu",
                   "exceptions", "rappel")


def _hhmm(mn):
    return "" if mn is None else f"{(mn // 60) % 24:02d}:{mn % 60:02d}"


def _lire_hhmm(t):
    m = re.match(r"^(\d{1,2}):(\d{2})$", str(t or "").strip())
    return int(m.group(1)) * 60 + int(m.group(2)) if m else None


def _norm(ev):
    """Ce qui compte pour comparer deux évènements (format du téléphone)."""
    rep = ev.get("rep") or ""
    return (str(ev.get("titre") or "").strip(), str(ev.get("lieu") or "").strip(),
            str(ev.get("desc") or "").strip(), str(ev.get("du") or "")[:10],
            str(ev.get("au") or ev.get("du") or "")[:10], bool(ev.get("journee")),
            "" if ev.get("journee") else str(ev.get("deb") or ""),
            "" if ev.get("journee") else str(ev.get("fin") or ""),
            str(ev.get("bg") or "").upper(), rep, str(ev.get("jusqu") or "")[:10] if rep else "",
            tuple(sorted(ev.get("exceptions") or [])) if rep else (),
            int(ev.get("rappel") if ev.get("rappel") is not None else -1))


def _meme(a, b):
    return a is not None and b is not None and _norm(a) == _norm(b)


# [AGENDA-SYNCHRO-JOURS-COULEUR] 19/12/2026 (demandé) : une journée comptée sans texte (en orange, DÉLÉGATION 1) est
# un évènement pour l'utilisateur, mais la synchro ne lisait que les cases écrites : le téléphone ne la recevait pas.
# Le temps de la synchro, elle porte le nom de sa couleur (catégorie, sinon compteur) ; l'agenda enregistré n'est pas
# changé, sauf si le téléphone modifie ce jour-là : le nom y est alors écrit pour de bon.
def _nommer_jours_comptes(base):
    """Nomme en mémoire les demi-journées sans texte d'une ligne comptée. Rend [(ligne, sa copie d'avant)]."""
    compteurs = compteurs_de(base.donnees)
    noms = {e["bg"].upper(): e["nom"] for e in compteurs}
    noms.update({e["bg"].upper(): e["nom"] for e in base.donnees.get("palette", []) if e.get("bg") and e.get("nom")})
    repos, res = base.couleur_repos().upper(), []
    for l in base.lignes:
        comptees = {e["bg"].upper() for e in compteurs if _nombre(l, e["col"])}
        texte = {x: Rangement.ecrite(l, x) for x in "MA"}
        if not comptees or all(texte.values()):
            continue
        fond = {x: _fond_demi(l, x) for x in "MA"}
        heure = {x: lire_heures(Rangement.heure(l, x))[0] is not None for x in "MA"}
        if any(texte.values()):              # à côté d'un évènement écrit : seulement la couleur d'un compteur du jour
            a_nommer = [x for x in "MA" if not texte[x] and fond[x] in comptees and fond["M"] != fond["A"]]
        else:
            a_nommer = [x for x in "MA" if fond[x] in noms and fond[x] != repos]
            if len(a_nommer) == 2 and fond["M"] == fond["A"] and heure["M"] != heure["A"]:
                a_nommer = ["M" if heure["M"] else "A"]       # une seule heure pour la journée : un seul évènement
        if a_nommer:
            res.append((l, copy.deepcopy(l)))
            for x in a_nommer:
                Rangement.nommer(l, x, noms[fond[x]])
    return res


def _retirer_noms(nommees):
    """Avant d'enregistrer : les jours nommés que la synchro n'a pas touchés redeviennent comme avant (nombres à part)."""
    for l, avant in nommees:
        Rangement.denommer(l, avant)


def _unites(base):
    """Toutes les demi-journées écrites de l'agenda (évènements des vues), dans l'ordre des dates."""
    res = []
    for d_iso in sorted(base.par_date):
        res += evenements_jour(base, d_iso, filtrer=False)
    return res


def _cle_unite(u):
    """Ce qui se compare entre l'agenda et le rendu d'un évènement."""
    r = u.get("rappel")
    return (u["date"], u["titre"], u["lieu"], u["deb"], u["fin"], (u["bg"] or "").upper(),
            (u.get("desc") or "").strip(), -1 if r is None else int(r))


def _ev_w(ev):
    """Évènement du téléphone → dictionnaire attendu par jours_evenement / placer_evenement."""
    du = date.fromisoformat(str(ev["du"])[:10])
    try:
        au = max(du, date.fromisoformat(str(ev.get("au") or ev["du"])[:10]))
    except ValueError:
        au = du
    rep = ev.get("rep") or ""
    try:
        jusqu = date.fromisoformat(str(ev.get("jusqu"))[:10]) if rep and ev.get("jusqu") else du
    except ValueError:
        jusqu = du
    journee = bool(ev.get("journee"))
    deb = None if journee else _lire_hhmm(ev.get("deb"))
    fin = None if journee or deb is None else _lire_hhmm(ev.get("fin"))
    return {"du": du, "au": au, "journee": journee, "deb": deb, "fin": fin, "rep": rep, "jusqu": jusqu,
            "titre": str(ev.get("titre") or "").strip(), "lieu": str(ev.get("lieu") or "").strip(),
            "bg": ev.get("bg") or None, "desc": str(ev.get("desc") or "").strip(),
            "rappel": ev.get("rappel") if isinstance(ev.get("rappel"), int) and ev["rappel"] >= 0 else None,
            # [AGENDA-RAPPEL-CHAQUE-JOUR] répété « chaque jour » sur le téléphone : rappel chaque jour ici aussi
            "rappel_jours": rep == "j",
            "tid": ev.get("id"), "serie": ev.get("id")}


def jours_telephone(ev):
    """Cases d'un évènement du téléphone : [(date, demi, heure)], sans les « cette fois seulement »."""
    w = _ev_w(ev)
    exceptions = set(ev.get("exceptions") or [])
    debuts = [w["du"]]
    if w["rep"]:
        n = 1
        while len(debuts) < MAX_OCCURRENCES:
            d = _decaler_date(w["du"], w["rep"], n)
            if d > w["jusqu"]:
                break
            debuts.append(d)
            n += 1
    duree = w["au"] - w["du"]
    res = []
    for d0 in debuts:
        if d0.isoformat() in exceptions:
            continue
        res += jours_evenement(dict(w, du=d0, au=d0 + duree, rep=""))
    return res


def _rendu(ev):
    """Les demi-journées (clés de _cle_unite) que l'évènement donne une fois écrit."""
    w = _ev_w(ev)
    titre, lieu = w["titre"], w["lieu"]
    res = []
    for d, _demi, heure in jours_telephone(ev):
        deb, fin = lire_heures(heure)
        res.append((d.isoformat(), titre or lieu, lieu if titre else "", deb, fin, (w["bg"] or "").upper(),
                    w["desc"], -1 if w["rappel"] is None else w["rappel"]))
    return sorted(res, key=repr)


def _depuis_unites(bloc):
    """Évènement (format du téléphone) d'un bloc de demi-journées qui se suivent."""
    u0, un = bloc[0], bloc[-1]
    journee = all(u["demi"] == "J" and u["deb"] is None for u in bloc)
    deb = None if journee else u0["deb"]
    fin = None if journee or deb is None else (un["fin"] if len(bloc) > 1 else u0["fin"])
    r = u0.get("rappel")
    return {"titre": u0["titre"], "lieu": u0["lieu"], "desc": u0.get("desc") or "",
            "du": u0["date"], "au": un["date"], "journee": journee,
            "deb": _hhmm(deb), "fin": _hhmm(fin) if fin is not None and fin != deb else "",
            "bg": u0["bg"] or "", "rep": "", "jusqu": "", "exceptions": [],
            "rappel": -1 if r is None else int(r)}


def evenements_de_l_agenda(base, base_synchro, quand):
    """Évènements (format du téléphone) lus dans l'agenda : {id: évènement}, et {id: demi-journées}.
    quand : date de modification à donner à ce qui a changé depuis la dernière synchro."""
    groupes, natifs = {}, {}
    for u in _unites(base):
        if u.get("tid"):
            groupes.setdefault(u["tid"], []).append(u)
        elif u.get("serie"):
            natifs.setdefault("s" + str(u["serie"]), []).append(u)
        else:
            groupes["w%s-%s" % (u["ligne"], u["demi"])] = [u]
    # une même série de l'agenda : un évènement par suite de jours qui se suivent
    for cle, us in natifs.items():
        us.sort(key=lambda u: u["date"])
        bloc = [us[0]]
        for u in us[1:] + [None]:
            if u is not None and (date.fromisoformat(u["date"]) - date.fromisoformat(bloc[-1]["date"])).days <= 1:
                bloc.append(u)
                continue
            groupes["w%s-%s" % (cle, bloc[0]["date"])] = bloc
            if u is not None:
                bloc = [u]
    evs = {}
    for i, us in groupes.items():
        b = base_synchro.get(i)
        if us[0].get("tid") and b is not None:
            if sorted((_cle_unite(u) for u in us), key=repr) == _rendu(b):
                evs[i] = b                     # tel que la synchro l'a écrit
                continue
            # modifié dans l'agenda : les champs de sa première case ; répété : les cases
            # effacées deviennent des « cette fois seulement »
            ev = dict(b)
            n = _depuis_unites(us[:1])
            for k in ("titre", "lieu", "desc", "bg", "rappel"):
                ev[k] = n[k]
            if not ev.get("journee"):
                ev["deb"], ev["fin"] = n["deb"], n["fin"] if n["fin"] or len(us) == 1 else ev.get("fin", "")
            if ev.get("rep"):
                presents = {u["date"] for u in us}
                w = _ev_w(b)
                duree = w["au"] - w["du"]
                ex = set(ev.get("exceptions") or [])
                d0, n_ = w["du"], 0
                while n_ < MAX_OCCURRENCES and d0 <= w["jusqu"]:
                    if d0.isoformat() not in ex and not any(
                            (d0 + timedelta(days=k)).isoformat() in presents for k in range(duree.days + 1)):
                        ex.add(d0.isoformat())
                    n_ += 1
                    d0 = _decaler_date(w["du"], w["rep"], n_)
                ev["exceptions"] = sorted(ex)
            else:
                ev["du"], ev["au"] = min(u["date"] for u in us), max(u["date"] for u in us)
        else:
            us.sort(key=lambda u: u["date"])
            ev = _depuis_unites(us)
            if b is not None and _meme(ev, b):
                evs[i] = b
                continue
        ev["id"] = i
        ev["cree"] = (b or {}).get("cree") or quand
        ev["modifie"] = quand
        evs[i] = ev
    return evs, groupes


def fusionner_agenda(pc, tel, base_synchro):
    """Fusion à trois {id: évènement}. Rend (résultat, à écrire dans l'agenda {id: évènement ou
    None = à effacer}, venus = changements du téléphone, partis = changements vers le téléphone)."""
    res, ecrire, venus, partis = {}, {}, 0, 0
    for i in list(pc) + [i for i in tel if i not in pc]:
        p, t, b = pc.get(i), tel.get(i), base_synchro.get(i)
        if p is not None and t is not None:
            if _meme(p, t):
                res[i] = t
                continue
            p_change, t_change = b is None or not _meme(p, b), b is None or not _meme(t, b)
            if t_change and (not p_change or str(t.get("modifie") or "") > str(p.get("modifie") or "")):
                res[i], ecrire[i] = t, t
                venus += 1
            else:
                res[i] = p
                partis += 1
        elif p is not None:
            if b is not None and _meme(p, b):
                ecrire[i] = None               # supprimé sur le téléphone
                venus += 1
            else:
                res[i] = p                     # nouveau ici (ou modifié ici depuis)
                partis += 1
        else:
            if b is not None and _meme(t, b):
                partis += 1                    # effacé dans l'agenda
            else:
                res[i], ecrire[i] = t, t       # nouveau sur le téléphone (ou modifié là depuis)
                venus += 1
    return res, ecrire, venus, partis


def fusionner_categories(palette, tel, base_cats, servent=frozenset()):
    """Catégories {bg: nom} à trois ; rend (résultat [(bg, nom)] dans l'ordre de l'agenda, changé ici ?).
    Sans base (1re synchro) : celles du téléphone qui ne servent à aucun de ses évènements (les
    catégories de départ) ne viennent pas."""
    pc = {e["bg"].upper(): e.get("nom", "") for e in palette if e.get("bg")}
    res, change = {}, False
    for bg in list(pc) + [b for b in tel if b not in pc]:
        p, t = pc.get(bg), tel.get(bg)
        b = None if base_cats is None else base_cats.get(bg)
        if p is not None and t is not None:
            if p != t and base_cats is not None and p == b:
                res[bg], change = t, True
            else:
                res[bg] = p
        elif p is not None:
            if base_cats is not None and b is not None and b == p:
                change = True                  # supprimée sur le téléphone
            else:
                res[bg] = p
        elif (base_cats is not None and b is None) or (base_cats is None and bg in servent):
            res[bg], change = t, True          # nouvelle sur le téléphone
    return list(res.items()), change


def _vider_unites(base, unites):
    """Efface ces demi-journées ; une ligne ajoutée restée sans rien (ni texte, ni calcul) est retirée."""
    for u in unites:
        ligne = _vider_evenement(base, u)
        if ligne is not None and not Rangement.du_jour(ligne) and Rangement.sans_rien(ligne):
            base.supprimer(ligne)


# [AGENDA-FICHE-TEL] 19/12/2026 (demandé) : la fiche du téléphone a les mêmes champs que la fenêtre
# « NOUVEAU ». Pour chaque évènement, la réponse porte « aspect » {fg ("" = automatique), gras, taille,
# evenement, desc_plage} et « calculs » {colonne: nombre} ; le téléphone renvoie « aspect_tel »
# (seulement ce qu'il a choisi) et « calculs_tel » (seulement s'il a changé ces nombres).
def _aspect_unite(base, u):
    """Présentation d'une demi-journée, comme la fenêtre la montre."""
    ligne = base.ligne(u["ligne"]) or {}
    fg = (Rangement.couleur_texte(ligne, Rangement.demis(u["demi"])[0]) or "").upper()
    if fg == couleur_texte_auto(u["bg"]).upper():
        fg = ""
    r = {"fg": fg, "gras": bool(u.get("gras")), "evenement": bool(u.get("evenement")),
         "desc_plage": bool(u.get("desc_plage"))}
    t = u.get("taille")
    if isinstance(t, (int, float)) and not isinstance(t, bool):
        r["taille"] = int(t)
    return r


def _lire_aspect_tel(a):
    """« aspect_tel » reçu, sans ce qui n'est pas valable."""
    r = {}
    if not isinstance(a, dict):
        return r
    fg = a.get("fg")
    if isinstance(fg, str) and (fg == "" or re.fullmatch(r"#[0-9A-Fa-f]{6}", fg)):
        r["fg"] = fg.upper()
    for k in ("gras", "evenement", "desc_plage"):
        if isinstance(a.get(k), bool):
            r[k] = a[k]
    t = a.get("taille")
    if isinstance(t, int) and not isinstance(t, bool) and 6 <= t <= 40:
        r["taille"] = t
    return r


def _ecrire_aspect(base, unites, a):
    """Change la présentation de ces demi-journées, à leur place ; le reste ne bouge pas."""
    for u in unites:
        ligne = base.ligne(u["ligne"])
        if ligne is None:
            continue
        fg = a.get("fg")
        if fg == "" and couleur_texte_auto(u["bg"]) == "#FFFFFF":
            fg = "#FFFFFF"
        for x in Rangement.demis(u["demi"]):
            Rangement.habiller(ligne, x, fg=fg, gras=a.get("gras"))
            infos = dict(Rangement.infos(ligne, x))
            if "taille" in a:
                infos["taille"] = a["taille"]
            for k in ("evenement", "desc_plage"):
                if a.get(k) and (k != "desc_plage" or infos.get("desc")):
                    infos[k] = True
                elif k in a:
                    infos.pop(k, None)
            Rangement.poser_infos(ligne, x, infos)


def _calculs_evenement(base, cols, unites):
    """Nombres de l'évènement {colonne: nombre}, les mêmes chaque jour ; {} s'ils diffèrent d'un jour à l'autre."""
    vus = []
    for u in unites:
        ligne = base.ligne(u["ligne"])
        n = {c: _nombre_demi(ligne, u["demi"], c) for c in cols} if ligne else {}
        vus.append({c: v for c, v in n.items() if v})
    return vus[0] if vus and all(v == vus[0] for v in vus) else {}


def _placer_calculs(base, cols, unites, voulus):
    """Donne à l'évènement les nombres voulus. Le total de chaque jour ne change pas (il est déjà juste, voir
    compteurs_a_ecrire) : ce qui est pris ou rendu l'est ailleurs dans le même jour."""
    for u in unites:
        ligne, demi = base.ligne(u["ligne"]), u["demi"]
        if ligne is None:
            continue
        # les autres places du jour : celle du jour d'abord
        autres = [(l, x) for l in sorted(base.lignes_jour(u["date"]), key=lambda l: not Rangement.du_jour(l))
                  for x in (("M", "A") if _partagee(l) else ("M",))
                  if l is not ligne or (_partagee(l) and x != demi)]
        if not autres:
            continue
        for col in cols:
            v, ici = voulus.get(col, 0), _nombre_demi(ligne, demi, col)
            total = ici + sum(_nombre_demi(l, x, col) for l, x in autres)
            if v > 0 and total >= 0:
                v = min(v, total)
            ecart = round(v - ici, 4)
            if abs(ecart) < 0.005:
                continue
            if abs(total - v) < 0.005:
                for l, x in autres:
                    _poser_nombre_demi(l, x, col, 0)
            else:
                l, x = next(((l, x) for l, x in autres if ecart > 0 and _nombre_demi(l, x, col) >= ecart), autres[0])
                _poser_nombre_demi(l, x, col, _nombre_demi(l, x, col) - ecart)
            _poser_nombre_demi(ligne, demi, col, v)


def _recu_unites(base, unites):
    """[COMPTEUR-RECU-EVENEMENTS] étiquette du compteur partagé avec lequel l'évènement est arrivé, ou ""."""
    return next((r for u in unites for x in Rangement.demis(u["demi"])
                 if (r := Rangement.infos(base.ligne(u["ligne"]) or {}, x).get("recu"))), "")


def _ecrire_dans_l_agenda(base, i, ev, unites, aspect=None):
    """Écrit (ou efface, ev None) l'évènement i dans l'agenda. unites : ses demi-journées actuelles.
    aspect : présentation choisie sur le téléphone ; le reste garde celle d'ici."""
    if ev is None:
        _vider_unites(base, unites)
        return
    for u in unites:                           # [AGENDA-NOMBRES-PAR-EVENEMENT]
        if base.ligne(u["ligne"]) is not None:
            _fixer_parts(base.ligne(u["ligne"]))
    w = _ev_w(ev)
    w["tid"] = w["serie"] = i
    w.update(_aspect_unite(base, unites[0]) if unites else {"gras": True}, **(aspect or {}))     # [AGENDA-FICHE-TEL]
    # [AGENDA-RAPPEL-CHAQUE-JOUR] le téléphone ne connaît pas ce choix : celui de l'agenda est gardé
    if any(u.get("rappel_jours") is not None for u in unites):
        w["rappel_jours"] = True
    w["son"] = next((u["son"] for u in unites if u.get("son")), "")     # [AGENDA-SON-PAR-RAPPEL] idem
    # [COMPTEUR-RECU-EVENEMENTS] idem
    w["recu"] = _recu_unites(base, unites)
    jours = jours_telephone(ev)
    anciennes = sorted((u["date"], u["demi"]) for u in unites)
    if unites and anciennes == sorted((d.isoformat(), demi) for d, demi, _h in jours):
        # mêmes jours : réécrit à sa place (calculs de la ligne gardés ; heure tapée gardée si même valeur)
        par_case = {(u["date"], u["demi"]): u for u in unites}
        infos = {"serie": i} if len(jours) > 1 else {}
        for k in ("desc", "rappel", "tid", "son", "recu"):
            if w.get(k) is not None and w.get(k) != "":
                infos[k] = w[k]
        for k in ("taille", "evenement", "desc_plage"):        # [AGENDA-FICHE-TEL]
            if w.get(k) and (k != "desc_plage" or w.get("desc")):
                infos[k] = w[k]
        if w["rappel_jours"] and w["rappel"] is not None and len(jours) > 1:
            infos["rappel_jours"] = w["deb"] if w["deb"] is not None else 9 * 60
        for d, demi, heure in jours:
            u = par_case[(d.isoformat(), demi)]
            ligne = base.ligne(u["ligne"])
            if ligne is None:
                continue
            if lire_heures(u["heure"]) == lire_heures(heure):
                heure = u["heure"]
            for x in Rangement.demis(demi):
                Rangement.ecrire(ligne, x, heure, w, infos)
        return
    _vider_unites(base, unites)
    if jours:
        placer_evenement(base, w, jours)


# [AGENDA-COMPTEURS-SYNCHRO] 16/12/2026 (demandé) : les compteurs sur le téléphone. Il reçoit leur liste et leurs
# valeurs jour par jour, et renvoie les nombres changés là-bas : {date: {col: {"v", "avant", "modifie"}}}
# (« avant » = la valeur d'ici qu'il connaissait). « empreinte » : dit s'il a déjà les compteurs actuels.
def compteurs_pour_tel(agenda):
    """{"liste", "jours": {date: {col: somme}}, "empreinte"} de cet agenda."""
    liste = [dict(col=e["col"], nom=e["nom"], titre=titre_compteur(agenda.donnees, e["col"]) or e["nom"], bg=e["bg"],
                  fg=e["fg"], carte=e.get("carte", True),
                  # [AGENDA-REGLAGES-COMPTEURS] 17/12 : le téléphone ne connaît que le plafond par an ;
                  # un plafond par mois ou par semaine ne lui est pas envoyé (il le prendrait pour un an)
                  total=e.get("total") if (e.get("periode") or "an") == "an" else None,
                  periode=e.get("periode") or "an", unite=e.get("unite") or "",
                  # [AGENDA-REGLAGES-COMPTEURS-TEL] 19/12/2026 : plafond de la période, et compteur ajouté
                  # (supprimable, tous le sont) ; « total » reste pour un téléphone plus ancien
                  plafond=e.get("total"), sup=True)
             for e in compteurs_de(agenda.donnees)]
    jours = {}
    for l in agenda.lignes:
        for e in liste:
            v = Rangement.nombre(l, e["col"])
            if v:
                j = jours.setdefault(l["date"], {})
                j[e["col"]] = round(j.get(e["col"], 0) + v, 4)
    # [AGENDA-UNITES-PERIODES] celles ajoutées ici ou sur le téléphone
    r = {"liste": liste, "jours": jours, "unites": unites_ajoutees(agenda.donnees), "periodes": periodes_ajoutees(agenda.donnees)}
    import hashlib
    r["empreinte"] = hashlib.sha1(json.dumps(r, sort_keys=True).encode("utf-8")).hexdigest()
    return r


# [AGENDA-REGLAGES-COMPTEURS-TEL] 19/12/2026 (demandé) : les compteurs se règlent aussi sur le téléphone. Il envoie
# {"base": la liste reçue à sa dernière synchro, "liste": la sienne, "ordre_modifie"} : ce qui diffère est ce qu'il a
# changé. Réglage changé aussi ici depuis : le plus récent l'emporte (ici = la date du fichier de l'agenda).
def _reglage_tel(champ, v):
    """Valeur d'un réglage venue du téléphone, ou ValueError."""
    if champ == "nom":
        v = " ".join(str(v or "").split())[:60]
        if v:
            return v
    elif champ == "bg":
        if re.fullmatch(r"#[0-9A-Fa-f]{6}", str(v or "")):
            return v.upper()
    elif champ == "periode":
        if v in NOMS_PERIODE or lire_periode(v):
            return v
    elif champ == "unite":
        if v in dict(UNITES_COMPTEUR) or unite_valide(v):
            return v
    elif champ == "carte":
        return bool(v)
    elif champ == "plafond":
        if v is None:
            return None
        if isinstance(v, (int, float)) and not isinstance(v, bool) and 0 <= v <= 1e9:
            return lire_total(v)
    raise ValueError(champ)


def _reglage_de(e, champ):
    """Le même réglage dans un compteur d'ici ou du téléphone, sous une forme comparable."""
    if champ == "plafond":
        v = e["plafond"] if "plafond" in e else e.get("total")
        t = lire_total(v)
        return v if t is None else t          # valeur fausse gardée telle quelle : _reglage_tel la refuse
    if champ == "bg":
        return str(e.get("bg") or "").upper()
    return {"nom": e.get("nom"), "periode": e.get("periode") or "an", "unite": e.get("unite") or "",
            "carte": e.get("carte", True)}[champ]


def regler_compteurs_du_tel(agenda, reglages, quand):
    """Applique à agenda.donnees (en mémoire) les réglages changés sur le téléphone.
    Rend (nombre de changements, {id du téléphone: colonne} des compteurs ajoutés là-bas)."""
    if not isinstance(reglages, dict):
        return 0, {}
    def lire(cle):
        return [e for e in (reglages.get(cle) or []) if isinstance(e, dict) and isinstance(e.get("col"), str)]
    base, tel = {e["col"]: e for e in lire("base")}, lire("liste")
    d = agenda.donnees
    liste = compteurs_de(d)
    ici = {e["col"]: e for e in liste}
    n, nouveaux = 0, {}
    for t in tel:
        col, avant = t["col"], base.get(t["col"])
        if avant is None:
            # ajouté sur le téléphone ; « tel » : déjà créé si la réponse précédente s'est perdue
            deja = next((e["col"] for e in liste if e.get("tel") == col), None)
            if deja:
                nouveaux[col] = deja
                continue
            try:
                r = {k: _reglage_tel(k, _reglage_de(t, k)) for k in ("nom", "bg", "periode", "unite", "carte", "plafond")}
            except ValueError:
                continue
            cid = etiquette_neuve(liste)
            e = {"col": cid, "nom": r["nom"], "bg": r["bg"], "fg": texte_sur(r["bg"]), "periode": r["periode"],
                 "unite": r["unite"], "carte": r["carte"], "tel": col}
            if r["plafond"] is not None:
                e["total"] = r["plafond"]
            liste.append(e)
            ici[cid] = e
            nouveaux[col] = cid
            n += 1
            continue
        e = ici.get(col)
        if e is None:
            continue                          # supprimé ici
        for k in ("nom", "bg", "periode", "unite", "carte", "plafond"):
            v, va, vi = _reglage_de(t, k), _reglage_de(avant, k), _reglage_de(e, k)
            if v == va or v == vi or (vi != va and str(t.get("modifie") or "") <= quand):
                continue
            try:
                v = _reglage_tel(k, v)
            except ValueError:
                continue
            if k == "plafond":
                e.pop("total", None)
                if v is not None:
                    e["total"] = v
            else:
                e[k] = v
            if k == "nom":
                e.pop("titre", None)
            n += 1
    cols_tel = [t["col"] for t in tel]
    for col, avant in base.items():
        # supprimé sur le téléphone : toujours le même (pas un autre qui a repris sa place) ; une demande sans
        # « liste » ne supprime rien ([AGENDA-SUPPRIMER-TOUS-COMPTEURS] ceux d'origine aussi)
        if not isinstance(reglages.get("liste"), list) or col in cols_tel or col not in ici \
                or ici[col]["nom"] != avant.get("nom"):
            continue
        retirer_nombres_compteur(agenda.lignes, col)
        liste = [e for e in liste if e["col"] != col]
        ici.pop(col)
        n += 1
    ordre_base = [c for c in base if c in cols_tel]
    if cols_tel != ordre_base + [c for c in cols_tel if c not in base]:      # rangés autrement sur le téléphone
        ordre_ici = [e["col"] for e in liste]
        meme = [c for c in ordre_ici if c in base] == [c for c in base if c in ici]
        voulu = [nouveaux.get(c, c) for c in cols_tel]
        voulu = [c for c in voulu if c in ici] + [c for c in ordre_ici if c not in voulu]
        if voulu != ordre_ici and (meme or str(reglages.get("ordre_modifie") or "") > quand):
            liste = [ici[c] for c in voulu]
            n += 1
    # [AGENDA-UNITES-PERIODES] fusion à trois : ajouté ou retiré là-bas depuis la dernière synchro
    for cle, valide, ajoutees in (("unites", unite_valide, unites_ajoutees), ("periodes", lire_periode, periodes_ajoutees)):
        tel_l, base_l = reglages.get(cle), reglages.get(cle + "_base")
        if not isinstance(tel_l, list) or not isinstance(base_l, list):
            continue                          # téléphone plus ancien
        av = ajoutees(d)
        ap = [x for x in av if x in tel_l or x not in base_l]
        ap += [x for x in tel_l[:100] if x not in ap and x not in base_l and valide(x)]
        if ap != av:
            d[cle + "_compteurs"] = ap
            n += 1
    if n:
        d["compteurs"] = liste
    return n, nouveaux


def compteurs_a_ecrire(agenda, modifs, jours, quand):
    """Nombres du téléphone à écrire ici : [(date, col, valeur)]. Changé aussi ici depuis : le plus récent l'emporte."""
    res = []
    cols = {e["col"] for e in compteurs_de(agenda.donnees)}
    for d_iso, m in (modifs or {}).items():
        if not agenda.lignes_jour(d_iso):
            continue                      # année pas créée dans cet agenda
        for col, x in m.items():
            v = x.get("v")
            if col not in cols or isinstance(v, bool) or not isinstance(v, (int, float)) or abs(v) > 1e9:
                continue
            ici = jours.get(d_iso, {}).get(col, 0)
            if abs(ici - v) < 0.005 or (abs(ici - (x.get("avant") or 0)) >= 0.005 and str(x.get("modifie") or "") <= quand):
                continue
            res.append((d_iso, col, int(v) if float(v).is_integer() else v))
    return res


def ecrire_compteur(agenda, d_iso, col, v):
    """La somme du jour devient v : écrite dans la ligne qui a déjà un nombre, sinon dans la ligne du jour."""
    lignes, nombre = agenda.lignes_jour(d_iso), Rangement.nombre
    ligne = (next((l for l in lignes if nombre(l, col)), None)
             or next((l for l in lignes if Rangement.du_jour(l)), None) or lignes[0])
    _poser_nombre(ligne, col, v - sum(nombre(l, col) or 0 for l in lignes if l is not ligne))


# [AGENDA-SYNCHRO-REGLAGES] 20/12/2026 (demandé) : les réglages de l'agenda dans les deux sens (repos, jour actuel,
# ligne JOURNÉE, ouverture, heures affichées, il y a un an, catégories cachées et leur ordre). Le téléphone envoie
# {réglage: valeur} et « modifie » ; la base (agenda_synchro.json, « reglages ») dit qui a changé quoi.
REGLAGES_TEL_DEFAUT = {"repos_demis": [], "repos_couleur": "#C0C0C0", "repos_libelle": "", "repos_case_entiere": False,
                       "repos_numeros": False, "repos_couleur_numeros": "#CC2222", "ouverture": "", "toute": True,
                       "debut": 7 * 60, "fin": 21 * 60, "un_an": True, "caches": []}
REGLAGES_TEL_DEFAUT.update({f"{x}_{k}": v for x in ("jour_actuel", "ligne_journee")
                            for k, v in (("cadre", 4), ("couleur", None), ("fond", True), ("couleur_fond", None))})

# [AGENDA-COULEURS-TEL] 22/12 (demandé) : couleurs des vues, PLANNING et jours passés, réglables aussi sur le téléphone.
# {clé de la synchro: (réglage de l'agenda, clé)} ; None = couleur d'origine de chaque appli
COULEURS_TEL = {**{f"couleur_vue_{v}_{k}": ("couleurs_vues", f"{v}_{k}") for v in ("jour", "semaine", "mois") for k in ("fond", "texte")},
                **{f"couleur_planning_{k}": ("planning", k) for k in BaseAgenda.PLANNING_DEFAUT},
                "couleur_passes_bg": ("passes", "bg"), "couleur_passes_fg": ("passes", "fg")}
CASES_TEL = {"planning_bandeau_debut": ("planning", "bandeau_debut", True), "planning_bandeau_fin": ("planning", "bandeau_fin", True),
             "passes_actif": ("passes", "actif", False)}
REGLAGES_TEL_DEFAUT.update({k: None for k in COULEURS_TEL})
REGLAGES_TEL_DEFAUT.update({k: v[2] for k, v in CASES_TEL.items()})


def _lire_fenetre_agenda(dossier_app):
    try:
        with open(os.path.join(dossier_app, FICHIER_FENETRE), "r", encoding="utf-8") as f:
            g = json.load(f)
        return g if isinstance(g, dict) else {}
    except (OSError, ValueError):
        return {}


def reglages_pour_tel(base, dossier_app, tel):
    """{réglage: valeur} de cet agenda, au format du téléphone (« tel » : ce qu'il a envoyé). Couleur None = celle d'origine."""
    d = base.donnees
    toute, h0, h1 = base.affichage_journee()
    j = d.get("journee") or {}
    # le téléphone règle à la minute près, ici à l'heure : sa valeur exacte est gardée à côté
    mn0, mn1 = j.get("debut_mn"), j.get("fin_mn")
    m_actif, m_coul, _ = base.reglage_minical()
    r = {"repos_demis": sorted(base.repos_demis()), "repos_couleur": base.couleur_repos().upper(),
         "repos_libelle": base.libelle_repos(), "repos_case_entiere": base.repos_case_entiere(),
         "repos_numeros": m_actif, "repos_couleur_numeros": m_coul.upper(), "toute": toute,
         "debut": mn0 if isinstance(mn0, int) and mn0 // 60 == h0 else h0 * 60,
         "fin": mn1 if isinstance(mn1, int) and -(-mn1 // 60) == h1 else h1 * 60,
         "un_an": base.fiche_un_an(), "caches": sorted({c.upper() for c in base.caches()}),
         "ordre": [e["bg"].upper() for e in d.get("palette", []) if e.get("bg")]}
    for nom, lu in (("jour_actuel", base.reglage_jour_actuel()), ("ligne_journee", base.reglage_ligne_journee())):
        brut = d.get(nom) or {}
        r[nom + "_cadre"] = 0 if brut.get("couleur") == "" else lu["cadre"]      # sans couleur = pas de cadre
        r[nom + "_couleur"] = (brut.get("couleur") or "").upper() or None
        r[nom + "_fond"] = lu["fond"]
        r[nom + "_couleur_fond"] = (brut.get("couleur_fond") or "").upper() or None
    for k, (nom, cle) in COULEURS_TEL.items():
        r[k] = ((d.get(nom) or {}).get(cle) or "").upper() or None
    for k, (nom, cle, defaut) in CASES_TEL.items():
        r[k] = bool((d.get(nom) or {}).get(cle, defaut))
    vue = _lire_fenetre_agenda(dossier_app).get("ouverture") or ""
    # un téléphone d'avant la vue PLANNING ne connaît pas cette ouverture
    if vue in ("", "jour", "semaine", "mois") or (vue == "planning" and "couleur_planning_fond" in tel):               # SEMAINES n'existe pas sur le téléphone : chacun la sienne
        r["ouverture"] = vue
    return r


def _reglage_valable(k, v):
    if k == "repos_demis":
        return isinstance(v, list) and all(isinstance(x, str) and re.match(r"^[0-6][MA]$", x) for x in v)
    if k in ("caches", "ordre"):
        return isinstance(v, list) and all(isinstance(x, str) and re.match(r"^#[0-9A-F]{6}$", x) for x in v)
    if k.endswith("_cadre"):
        return v in (0, 2, 4, 6) and not isinstance(v, bool)
    if k in ("debut", "fin"):
        return isinstance(v, int) and not isinstance(v, bool) and 0 <= v <= 24 * 60
    if k == "repos_libelle":
        return isinstance(v, str)
    if k == "ouverture":
        return v in ("", "jour", "semaine", "mois") or (v == "planning" and planning_disponible())
    if "couleur" in k:
        return (v is None and not k.startswith("repos")) or (isinstance(v, str) and bool(re.match(r"^#[0-9A-F]{6}$", v)))
    return isinstance(v, bool)


def fusionner_reglages(pc, tel, base, tel_plus_recent):
    """Réglages à trois ; rend (résultat, {réglage: valeur} à changer ici). Sans base (1re fois) : ceux d'ici,
    sauf un réglage jamais touché ici et choisi sur le téléphone."""
    res, changes = dict(pc), {}
    for k, p in pc.items():
        if k not in tel:
            continue
        t = tel[k].upper() if isinstance(tel[k], str) and "couleur" in k else tel[k]
        if t == p or not _reglage_valable(k, t):
            continue
        if k in (base or {}):
            b = base[k]
            du_tel = p == b or (t != b and tel_plus_recent)
        else:
            du_tel = k in REGLAGES_TEL_DEFAUT and p == REGLAGES_TEL_DEFAUT[k]
        if du_tel:
            res[k] = changes[k] = t
    if res["fin"] <= res["debut"]:                           # un bout de chaque côté : ceux d'ici
        for k in ("debut", "fin"):
            res[k] = pc[k]
            changes.pop(k, None)
    return res, changes


def appliquer_reglages_tel(base, dossier_app, changes):
    """Écrit dans cet agenda les réglages venus du téléphone."""
    d = base.donnees
    for k, v in changes.items():
        if k == "ouverture":
            g = _lire_fenetre_agenda(dossier_app)
            g["ouverture"] = v
            with open(os.path.join(dossier_app, FICHIER_FENETRE), "w", encoding="utf-8") as f:
                json.dump(g, f)
        elif k == "caches":
            exact = {e["bg"].upper(): e["bg"] for e in d.get("palette", []) if e.get("bg")}
            d["caches"] = sorted(exact.get(c, c) for c in v)
        elif k == "ordre":
            rang = {bg: i for i, bg in enumerate(v)}
            d["palette"] = sorted(d.get("palette", []), key=lambda e: rang.get((e.get("bg") or "").upper(), len(rang))
                                  if e.get("bg") else len(rang) + 1)
        elif k in ("toute", "debut", "fin"):
            j = d.setdefault("journee", {})
            if k == "toute":
                j["toute"] = v
            else:
                j[k + "_mn"] = v
                j[k] = v // 60 if k == "debut" else -(-v // 60)
        elif k == "un_an":
            base.regler_fiche(un_an=v)
        elif k in COULEURS_TEL or k in CASES_TEL:             # [AGENDA-COULEURS-TEL]
            nom, cle = (COULEURS_TEL.get(k) or CASES_TEL[k])[:2]
            d[nom] = {**(d.get(nom) or {}), cle: "" if v is None else v}
        elif k.startswith("repos_"):
            cle = {"numeros": "minical", "couleur_numeros": "couleur_minical"}.get(k[6:], k[6:])
            d.setdefault("repos", {})[cle] = v
        else:
            nom = "jour_actuel" if k.startswith("jour_actuel_") else "ligne_journee"
            cle = k[len(nom) + 1:]
            x = d[nom] = dict(d.get(nom) or {})
            if v is None:
                x.pop(cle, None)
            else:
                x[cle] = v
            if cle == "cadre" and v and x.get("couleur") == "":
                x.pop("couleur")


def repos_sauf_pour_tel(base):
    """Demi-journées où le repos ne se montre pas : retirées à la main, et jours fériés (d'il y a un an à dans trois ans)."""
    an = date.today().year
    feries = {f"{j.isoformat()}{x}" for a in range(an - 1, an + 4) for j in jours_feries(a) for x in "MA"}
    return sorted(base.repos_sauf() | feries)


def synchroniser_agenda(dossier_app, tel, ecrire=True):
    """Synchro avec le téléphone. tel : {"evenements": [...], "categories": [...]}. Rend
    {"evenements", "supprimes", "categories", "venus", "partis"} ; ecrire False = à blanc."""
    chemin_base = os.path.join(dossier_app, FICHIER_AGENDA_SYNCHRO)
    try:
        with open(chemin_base, "r", encoding="utf-8") as f:
            etat = json.load(f)
    except (OSError, ValueError):
        etat = {}
    base_evs = etat.get("evenements") or {}
    base_cats = etat.get("categories")
    if not tel.get("deja_synchro"):
        # téléphone qui n'a jamais fait cette synchro (ou appli réinstallée) : réunion des deux côtés,
        # rien n'est effacé ici parce qu'il ne l'a pas
        base_evs, base_cats = {}, None
    agenda = BaseAgenda(dossier_app)                    # AGENDA.json
    appliquer_compteurs(agenda.donnees)                 # [AGENDA-COMPTEURS-REGLABLES]
    try:
        quand = datetime.fromtimestamp(os.path.getmtime(agenda.chemin)).isoformat(timespec="seconds")
    except OSError:
        quand = datetime.now().isoformat(timespec="seconds")
    nommees = _nommer_jours_comptes(agenda)             # [AGENDA-SYNCHRO-JOURS-COULEUR]
    pc, groupes = evenements_de_l_agenda(agenda, base_evs, quand)
    tel_evs = {e["id"]: e for e in (tel.get("evenements") or []) if isinstance(e, dict) and e.get("id") and e.get("du")}
    # 22/12/2026 (audit de sécurité) : la couleur finit dans des textes HTML et des feuilles de style ;
    # seul un vrai code #RRGGBB est accepté du téléphone, ici et pour les catégories
    for e in tel_evs.values():
        if e.get("bg") and not _code_couleur(e["bg"]):
            e["bg"] = ""
    # [AGENDA-FICHE-TEL] retirés des évènements : ce ne sont pas des champs de la fusion
    aspects, calculs_tel, recus_tel = {}, {}, {}
    for i, e in tel_evs.items():
        recus_tel[i] = e.pop("recu", None)             # [COMPTEUR-RECU-EVENEMENTS] arrivé avec un compteur partagé
        a, c = _lire_aspect_tel(e.pop("aspect_tel", None)), e.pop("calculs_tel", None)
        e.pop("aspect", None)
        e.pop("calculs", None)
        if a:
            aspects[i] = a
        if isinstance(c, dict):
            calculs_tel[i] = c
    # [AGENDA-SON-SYNCHRO] 16/12/2026 (demandé) : avec ou sans son, comme ici sur le téléphone. Il n'envoie « son »
    # (vide) que pour un rendez-vous dont il vient de couper le son : coupé ici aussi
    sans_son = {i for i, e in tel_evs.items() if e.pop("son", None) == ""}
    sons_coupes = [u for i in sans_son for u in groupes.get(i, []) if u.get("son")]
    res, a_ecrire, venus, partis = fusionner_agenda(pc, tel_evs, base_evs)
    tel_cats = {str(c.get("bg")).upper(): str(c.get("nom") or "") for c in (tel.get("categories") or [])
                if isinstance(c, dict) and _code_couleur(c.get("bg"))}
    cats, cats_change = fusionner_categories(agenda.donnees.get("palette", []), tel_cats, base_cats,
                                             {str(e.get("bg") or "").upper() for e in tel_evs.values()})
    venus += 1 if cats_change else 0                   # les catégories comptent pour un changement
    effaces = sum(1 for ev in a_ecrire.values() if ev is None)
    if effaces > 20 and effaces * 2 > len(pc):
        raise ValueError(_TF("la synchro effacerait {0} évènements sur {1} dans l'AGENDA de COURRIER : refusée", (effaces), (len(pc))))
    if base_cats is not None and len(tel_cats) == 0:
        cats, cats_change = [(e["bg"].upper(), e.get("nom", "")) for e in agenda.donnees.get("palette", []) if e.get("bg")], False
    partis += 1 if dict(cats) != tel_cats else 0
    # [AGENDA-COMPTEURS-SYNCHRO] téléphone plus ancien : pas de « compteurs », rien à faire
    cpt_tel = tel.get("compteurs") if isinstance(tel.get("compteurs"), dict) else None
    cpt_ecrire, cpt_regles, cpt_nouveaux = [], 0, {}
    if cpt_tel is not None:
        cpt = compteurs_pour_tel(agenda)
        # [AGENDA-REGLAGES-COMPTEURS-TEL] les réglages d'abord : un compteur ajouté là-bas reçoit ses nombres
        cpt_regles, cpt_nouveaux = regler_compteurs_du_tel(agenda, cpt_tel.get("reglages"), quand)
        if cpt_regles and ecrire:
            appliquer_compteurs(agenda.donnees)
        modifs = {j: {cpt_nouveaux.get(c, c): x for c, x in m.items()} for j, m in (cpt_tel.get("modifs") or {}).items()}
        cpt_ecrire = compteurs_a_ecrire(agenda, modifs, cpt["jours"], quand)
        venus += len(cpt_ecrire) + cpt_regles
        partis += 1 if cpt["empreinte"] != cpt_tel.get("empreinte") else 0
    # [COMPTEUR-RECU-EVENEMENTS] reçus sur le téléphone : la marque vient avec eux, si leur compteur est bien le même ici
    # (son étiquette a pu resservir)
    noms_ici = {e["col"]: e["nom"] for e in compteurs_de(agenda.donnees)}
    liste_tel = ((cpt_tel or {}).get("reglages") or {}).get("liste") or []
    noms_tel = {e["col"]: e.get("nom") for e in liste_tel if isinstance(e, dict) and isinstance(e.get("col"), str)}
    recus = {}
    for i, col in recus_tel.items():
        if i in res and isinstance(col, str) and (col in cpt_nouveaux or (col in noms_ici and noms_tel.get(col) == noms_ici[col])):
            if not _recu_unites(agenda, groupes.get(i, [])):
                recus[i] = cpt_nouveaux.get(col, col)
    # [AGENDA-SYNCHRO-REGLAGES] téléphone plus ancien : pas de « reglages », rien à faire
    regl_tel = tel.get("reglages") if isinstance(tel.get("reglages"), dict) else None
    regl, regl_changes = etat.get("reglages"), {}
    if regl_tel is not None:
        regl, regl_changes = fusionner_reglages(reglages_pour_tel(agenda, dossier_app, regl_tel), regl_tel,
                                                regl if tel.get("deja_synchro") else None,
                                                str(regl_tel.get("modifie") or "") > quand)
        venus += len(regl_changes)
        partis += sum(1 for k, v in regl.items() if k not in regl_tel or regl_tel[k] != v)
        partis += 1 if regl_tel.get("repos_sauf") != repos_sauf_pour_tel(agenda) else 0
    # [AGENDA-FICHE-TEL] présentation et nombres par évènement changés sur le téléphone
    cols = [e["col"] for e in compteurs_de(agenda.donnees)]
    aspects = {i: a for i, a in aspects.items() if i in res and (i in a_ecrire or any(
        {k: v for k, v in _aspect_unite(agenda, u).items() if k in a} != a for u in groupes.get(i, [])))}
    venus += sum(1 for i in aspects if i not in a_ecrire)
    def _calculs(i):
        return _calculs_evenement(agenda, cols, groupes.get(i, []))
    calculs = {}
    for i, c in calculs_tel.items():
        c = {cpt_nouveaux.get(k, k): v for k, v in c.items()
             if isinstance(v, (int, float)) and not isinstance(v, bool) and abs(v) <= 1e9}
        c = {k: v for k, v in c.items() if k in cols and v}
        if i in res and (i in a_ecrire or _calculs(i) != c):
            calculs[i] = c
    for i, ev in a_ecrire.items():             # évènement déplacé ou réécrit : ses nombres le suivent
        if ev is not None and i not in calculs and _calculs(i):
            calculs[i] = _calculs(i)
    if ecrire:
        for u in sons_coupes:                          # [AGENDA-SON-SYNCHRO]
            u["son"] = ""
            for x in Rangement.demis(u["demi"]):
                Rangement.retirer_info(agenda.ligne(u["ligne"]) or {}, x, "son")
        if a_ecrire or cats_change or sons_coupes or cpt_ecrire or cpt_regles or aspects or calculs or regl_changes or recus:
            # [AGENDA-FICHE-TEL] jours dont le total change : la part de ces évènements est refaite plus bas
            changes = {(j, c) for j, c, _v in cpt_ecrire}
            for i in set(calculs) | set(a_ecrire):
                for u in groupes.get(i, []):
                    for c in cols:
                        if (u["date"], c) in changes and agenda.ligne(u["ligne"]):
                            _poser_nombre_demi(agenda.ligne(u["ligne"]), u["demi"], c, 0)
            for x in cpt_ecrire:                       # avant les évènements : une ligne qui a un nombre est gardée
                ecrire_compteur(agenda, *x)
            for i, ev in a_ecrire.items():
                _ecrire_dans_l_agenda(agenda, i, ev, groupes.get(i, []), aspects.get(i))
            for i, a in aspects.items():                   # [AGENDA-FICHE-TEL]
                if i not in a_ecrire:
                    _ecrire_aspect(agenda, groupes.get(i, []), a)
            if calculs:
                places = evenements_de_l_agenda(agenda, res, quand)[1]
                for i, c in calculs.items():
                    _placer_calculs(agenda, cols, places.get(i, []), c)
            if recus:                                      # [COMPTEUR-RECU-EVENEMENTS]
                places = evenements_de_l_agenda(agenda, res, quand)[1]
                for i, col in recus.items():
                    for u in places.get(i, []):
                        for x in Rangement.demis(u["demi"]):
                            Rangement.poser_infos(agenda.ligne(u["ligne"]), x,
                                                  dict(Rangement.infos(agenda.ligne(u["ligne"]), x), recu=col))
            if cats_change:
                ici = {bg: nom for bg, nom in cats}
                pal = [e for e in agenda.donnees.get("palette", []) if not e.get("bg") or e["bg"].upper() in ici]
                connus = {e["bg"].upper() for e in pal if e.get("bg")}
                for e in pal:
                    if e.get("bg") and ici.get(e["bg"].upper()) is not None:
                        e["nom"] = ici[e["bg"].upper()]
                pal += [{"bg": bg, "nom": nom} for bg, nom in cats if bg not in connus]
                agenda.donnees["palette"] = pal
            if regl_changes:                               # après les catégories : leur ordre en dépend
                appliquer_reglages_tel(agenda, dossier_app, regl_changes)
            _retirer_noms(nommees)
            agenda.enregistrer(sauvegarde_forcee=True)
            # relu : la base est ce que l'agenda dit maintenant (même traduction qu'à la prochaine synchro)
            agenda = BaseAgenda(dossier_app)
            _nommer_jours_comptes(agenda)
            relu, groupes = evenements_de_l_agenda(agenda, res, quand)
            res = {i: relu.get(i, ev) for i, ev in res.items() if i in relu}
        if regl_tel is not None:
            regl = reglages_pour_tel(agenda, dossier_app, regl_tel)
        # un réglage que ce téléphone ne connaît pas encore n'est pas « déjà échangé » : sinon, une fois mis à
        # jour, sa valeur par défaut passerait pour un choix et effacerait celui d'ici
        connus = {k: v for k, v in (regl or {}).items()
                  if k in (regl_tel or {}) or (k not in COULEURS_TEL and k not in CASES_TEL)}
        tmp = chemin_base + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump({"evenements": res, "categories": {bg: nom for bg, nom in cats},
                       **({"reglages": connus} if regl else {})}, f, ensure_ascii=False)
        os.replace(tmp, chemin_base)
    # [AGENDA-SON-SYNCHRO] « son » ajouté à la réponse seulement (pas dans la base) : fichier du PC, vide = sans son
    # [AGENDA-FG-TEL] 18/12/2026 (demandé) : la couleur du texte affichée ici, et le fond auquel elle va
    # (catégorie changée sur le téléphone depuis : il repasse en automatique) ; réponse seulement
    def _fg(i):
        us = groupes.get(i) or [{}]
        r = {"fg": (us[0].get("fg") or "").upper(), "fg_bg": (us[0].get("bg") or "").upper()}
        if us[0]:                                      # [AGENDA-FICHE-TEL]
            r["aspect"] = _aspect_unite(agenda, us[0])
            r["calculs"] = _calculs_evenement(agenda, cols, us)
            r["recu"] = _recu_unites(agenda, us)       # [COMPTEUR-RECU-EVENEMENTS]
        return r
    cols = [e["col"] for e in compteurs_de(agenda.donnees)]
    reponse = [dict(ev, son=next((u["son"] for u in groupes.get(i, []) if u.get("son")), ""), **_fg(i))
               for i, ev in res.items()]
    r = {"evenements": reponse, "supprimes": {},
         "categories": [{"bg": bg, "nom": nom} for bg, nom in cats], "venus": venus, "partis": partis}
    if cpt_tel is not None:
        # « reglages » : cet agenda sait recevoir les réglages du téléphone
        r["compteurs"] = dict(compteurs_pour_tel(agenda), reglages=True, nouveaux=cpt_nouveaux)
    if regl_tel is not None:
        r["reglages"] = dict(regl, repos_sauf=repos_sauf_pour_tel(agenda))
    return r
