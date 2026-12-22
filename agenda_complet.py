# -*- coding: utf-8 -*-
"""AGENDA de COURRIER.

Reprend AGENDA.xlsx (une ligne par jour, lignes ajoutées sous le jour,
matin / après-midi, couleurs case par case, compteurs HEURES, C, FRAIS, COMPTEUR 4,
COMPTEUR 5, KM) et l'affiche en quatre vues : TABLEUR (éditable, fidèle au
fichier), SEMAINE, MOIS, ANNÉE (lecture ; un clic ramène au TABLEUR).

Ce fichier n'est PAS embarqué par la build (patch.py ne copie que
courrier.py) : le bouton AGENDA n'apparaît que s'il est à côté de
courrier.py. Données : [AGENDA-DOSSIER] 09/12 : un fichier .json par agenda
dans DOSSIER_APP/AGENDAS (AGENDA.json = l'ancien agenda_complet.json),
sauvegarde quotidienne dans AGENDAS/SAUVEGARDES ; AGENDA.xlsx importé une
fois (jamais modifié). Un agenda .json peut aussi être ouvert ailleurs (clé
USB…), et un .xlsx au modèle d'AGENDA.xlsx est converti à l'ouverture.
"""
from langue import _T, _TF, _TE, _TV, _TN, _TM, langue as _LANGUE  # [LANGUE] traduire.py
import calendar
from html import escape as ech_html
import copy
import functools
import importlib
import json
import os
import re
import shutil
import sys
import time
from collections import Counter
from datetime import date, datetime, timedelta

from PySide6.QtCore import Qt, Signal, QObject, QRectF, QTimer, QPointF, QPoint, QRect, QEvent
from PySide6.QtGui import (QColor, QFont, QPainter, QPen, QPixmap, QIcon,
                           QKeySequence, QShortcut, QFontMetrics, QBrush,
                           QTextLayout, QTextOption, QKeyEvent)
from PySide6.QtWidgets import (QDialog, QWidget, QVBoxLayout, QHBoxLayout,
                               QPushButton, QLabel, QTableWidget,
                               QTableWidgetItem, QStackedWidget, QMenu,
                               QMessageBox, QAbstractItemView, QScrollArea,
                               QFrame, QStyledItemDelegate, QLineEdit,
                               QColorDialog, QStyle, QSizePolicy, QCalendarWidget, QApplication,
                               QToolButton, QComboBox, QCheckBox, QDateEdit,
                               QPlainTextEdit, QGridLayout, QAbstractItemDelegate, QHeaderView)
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
SOUS_SAUVEGARDES = "SAUVEGARDES"
NOM_DEFAUT = "AGENDA.json"
MARQUE_XLSX = "AGENDA COURRIER"       # titre des .xlsx enregistrés par l'agenda
NB_SAUVEGARDES = 20                   # copies datées gardées dans SAUVEGARDES
NB_SAUVEGARDES_MENU = 10              # proposées par OUVRIR ▲
NB_RECENTS = 10                       # derniers agendas proposés par OUVRIR ▲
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
XLSX_DEFAUT = os.path.join(os.path.expanduser("~"), "Documents", "AGENDA.xlsx")
# [VERSION-SANS-TABLEUR] 18/12/2026 (demandé) : True dans la version des utilisateurs
# (mis par COURRIER, AGENDA_TABLEUR_DISPONIBLE False) : agenda neuf sans les compteurs
# de l'auteur, sans proposer AGENDA.xlsx, années créées sans question
VERSION_UTILISATEURS = False

COLONNES = list("ABCDEFGHIJKLMNO")
EDITABLES = set("DEFGHIJKLMNO")
COMPTEURS = [("J", _T('HEURES', 'HOURS')), ("K", "C"), ("L", _T('FRAIS', 'EXPENSES')), ("M", _T('COMPTEUR 4', 'COUNTER 4')), ("N", _T('COMPTEUR 5', 'COUNTER 5')), ("O", "KM")]
COLS_COMPTEURS = [c for c, _ in COMPTEURS]
ENTETES = ["", "", "", _T('heure', 'time'), _T('matin', 'morning'), _T('lieu', 'place'), _T('heure', 'time'), _T('après midi', 'afternoon'), _T('lieu', 'place')] + [n for _, n in COMPTEURS]
LARGEURS_DEFAUT = {"A": 36, "B": 84, "C": 28, "D": 72, "E": 220, "F": 106, "G": 84,
                   "H": 220, "I": 106, "J": 52, "K": 52, "L": 52, "M": 52, "N": 52, "O": 58}
JOURS = [_TN('lundi', 'Monday'), _TN('mardi', 'Tuesday'), _TN('mercredi', 'Wednesday'), _TN('jeudi', 'Thursday'), _TN('vendredi', 'Friday'), _TN('samedi', 'Saturday'), _TN('dimanche', 'Sunday')]
MOIS = [_TN('JANVIER', 'JANUARY'), _TN('FÉVRIER', 'FEBRUARY'), _TN('MARS', 'MARCH'), _TN('AVRIL', 'APRIL'), _TN('MAI', 'MAY'), _TN('JUIN', 'JUNE'), _TN('JUILLET', 'JULY'), _TN('AOÛT', 'AUGUST'),
        _TN('SEPTEMBRE', 'SEPTEMBER'), _TN('OCTOBRE', 'OCTOBER'), _TN('NOVEMBRE', 'NOVEMBER'), _TN('DÉCEMBRE', 'DECEMBER')]
ABREV = (_T(["Ja", "Fé", "Ma", "Av", "Ma", "Jn", "Jl", "Ao", "Se", "Oc", "No", "Dé"], ['Ja', 'Fe', 'Mr', 'Ap', 'My', 'Jn', 'Jl', 'Au', 'Se', 'Oc', 'No', 'De']))
MOIS_CLES = _TM({"JANVIER": 1, "FEVRIER": 2, "FÉVRIER": 2, "MARS": 3, "AVRIL": 4, "MAI": 5,
             "JUIN": 6, "JUILLET": 7, "AOUT": 8, "AOÛT": 8, "SEPTEMBRE": 9,
             "OCTOBRE": 10, "NOVEMBRE": 11, "DECEMBRE": 12, "DÉCEMBRE": 12})
# Couleur de fond (et de texte) des cartes de compteurs : celles des colonnes du .xlsx
COULEURS_COMPTEURS = {"J": ("#FF6600", "#FFFFFF"), "K": ("#FFFF00", "#000000"),
                      "L": ("#000080", "#FFFFFF"), "M": ("#FFCC00", "#000000"),
                      "N": ("#CC99FF", "#000000"), "O": ("#FF9900", "#000000")}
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


def est_sans_couleur(bg):
    return str(bg or "").upper() in _CODES_SANS_COULEUR


ROLE_ALIGN = Qt.ItemDataRole.UserRole + 1
ROLE_BORD = Qt.ItemDataRole.UserRole + 2     # bordures d'une case {"h"|"b"|"g"|"d": épaisseur}
ROLE_COM = Qt.ItemDataRole.UserRole + 3      # commentaire d'une case
ROLE_CACHE = Qt.ItemDataRole.UserRole + 4    # CACHE : couleur, « FLOU TOTAL » ou « FLOU TEXTE »
ROLE_LIEN = Qt.ItemDataRole.UserRole + 5     # LIEN : adresse ouverte par Ctrl+clic
ROLE_CLOCHE = Qt.ItemDataRole.UserRole + 7   # [AGENDA-CLOCHE] 🔔 dessinée devant le texte (jamais dans la case)
ROLE_AUJ = Qt.ItemDataRole.UserRole + 6      # aujourd'hui : cadre or (g = bord gauche, d = droit)
FLOU_TOTAL, FLOU_TEXTE = _T('FLOU TOTAL'), _T('FLOU TEXTE')
FLOUS = (FLOU_TOTAL, FLOU_TEXTE)


# ── [AGENDA-COMPTEURS-REGLABLES] 15/12/2026 (demandé) : la rubrique CONGÉS des
# RÉGLAGES devient COMPTEURS. Chaque compteur : nom (carte et titre de colonne),
# couleur de carte, total par an facultatif (avec un total = décompteur, ex.
# « Congés restants 8 / 56 »), carte affichée ou non. Les 6 colonnes d'origine
# (J-O) restent ; un compteur ajouté est une colonne libre (colonnes_sup, avec
# "compteur": True) dont les cases sont des nombres.
# donnees["compteurs"] = [{"col", "nom", "bg", "fg", "total"?, "carte"?}] ;
# absent = les 6 d'origine (+ le total de congés d'avant sur C).
# COMPTEURS, COLS_COMPTEURS et COULEURS_COMPTEURS sont mis à jour sur place
# (appliquer_compteurs) : tout le reste du code les lit comme avant.
COMPTEURS_ORIGINE = list(COMPTEURS)
COLS_ORIGINE = [c for c, _ in COMPTEURS_ORIGINE]
COULEURS_ORIGINE = dict(COULEURS_COMPTEURS)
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
    d = donnees or {}
    sup = {c["id"]: c for c in d.get("colonnes_sup", []) if c.get("compteur")}
    liste = d.get("compteurs")
    # [VERSION-SANS-TABLEUR] liste vide = aucun compteur (agenda neuf des utilisateurs) ;
    # seulement absente (ancien agenda) = les compteurs d'origine
    if liste is None:
        quota = lire_total((d.get("conges") or {}).get("annuel"))
        liste = []
        for col, _n in COMPTEURS_ORIGINE:
            bg, fg = COULEURS_ORIGINE[col]
            e = {"col": col, "nom": titre_colonne(d, col), "bg": bg, "fg": fg}
            if col == "K" and quota is not None:
                e["nom"], e["total"] = _T('Congés'), quota
            liste.append(e)
    res = []
    for e in liste:
        col = e.get("col")
        if col not in COLS_ORIGINE and col not in sup:
            continue                      # colonne supprimée entre-temps
        e = dict(e)
        e["nom"] = e.get("nom") or titre_colonne(d, col) or col
        if not e.get("bg"):
            e["bg"] = COULEURS_ORIGINE.get(col, ("#C0C0C0", "#000000"))[0]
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


def retirer_colonne_compteur(donnees, lignes, col):
    """[AGENDA-SUPPRIMER-TOUS-COMPTEURS] 19/12/2026 (demandé) : tout compteur se supprime, avec ses nombres de toutes
    les années. Ajouté : sa colonne disparaît ; d'origine (J-O) : elle est vidée et cachée, les autres gardent leur place.
    La liste donnees["compteurs"] est à mettre à jour par l'appelant."""
    if col in COLS_ORIGINE:
        caches = donnees.setdefault("colonnes_cachees", [])
        if col not in caches:
            caches.append(col)
    else:
        donnees["colonnes_sup"] = [c for c in donnees.get("colonnes_sup", []) if c["id"] != col]
        if donnees.get("ordre_colonnes"):
            donnees["ordre_colonnes"] = [c for c in donnees["ordre_colonnes"] if c != col]
    for l in lignes:
        l["c"].pop(col, None)


def appliquer_compteurs(donnees):
    """Met COMPTEURS, COLS_COMPTEURS et COULEURS_COMPTEURS à jour pour cet agenda."""
    liste = compteurs_de(donnees)
    COMPTEURS[:] = [(e["col"], e["nom"]) for e in liste]
    COLS_COMPTEURS[:] = [e["col"] for e in liste]
    COULEURS_COMPTEURS.clear()
    COULEURS_COMPTEURS.update({e["col"]: (e["bg"], e["fg"]) for e in liste})


def titre_colonne(donnees, col):
    """[AGENDA-TITRES-COLONNES] 09/12 : titre affiché d'une colonne. Les colonnes
    de l'agenda (heure, matin, lieu… KM) peuvent être renommées :
    donnees["titres_colonnes"] = {"E": "travail", …} ; sinon titre d'origine."""
    perso = (donnees or {}).get("titres_colonnes", {})
    if col in perso:
        return perso[col]
    if col in COLONNES:
        return ENTETES[COLONNES.index(col)]
    for c in (donnees or {}).get("colonnes_sup", []):
        if c["id"] == col:
            return c.get("titre", "")
    return col


# ───────────────────────────── outils ─────────────────────────────

def _flag(f):
    return f.value if hasattr(f, "value") else int(f)


def fmt_nombre(v):
    """0.5 → « 0,5 », 23.0 → « 23 » (affichage à la française)."""
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        return "" if v is None else str(v)
    v = round(float(v), 2)
    if v.is_integer():
        return str(int(v))
    return (f"{v:.2f}".rstrip("0").rstrip(".")).replace(".", "." if _LANGUE == "en" else ",")


# [AGENDA-KM-SANS-VIRGULE] 19/12/2026 (demandé) : les kilomètres s'affichent sans décimales (« 1700 / 1365 ») ;
# la valeur tapée reste exacte, et se revoit entière dans la fenêtre de saisie et dans les cases du tableur.
def est_km(e):
    """Compteur en km : son unité, ou « KM » dans son nom s'il n'a pas d'unité."""
    u = e.get("unite") or ""
    return u == "km" or (not u and re.search(r"\bkms?\b", e.get("nom") or "", re.I) is not None)


def fmt_compteur(v, e):
    """fmt_nombre pour le compteur e (entrée de compteurs_de)."""
    if est_km(e) and isinstance(v, (int, float)) and not isinstance(v, bool):
        v = round(v)
    t = fmt_nombre(v)
    if (e.get("unite") or "") == "€" and re.search(r",\d$", t):     # [AGENDA-EURO-CARTES] 21,5 → 21,50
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


def _txt(cellules, col):
    v = cellules.get(col, {}).get("v")
    if v is None:
        return ""
    return fmt_valeur(v, col).strip()


# ───────────────────────────── import du .xlsx ─────────────────────────────

def _rgb(couleur):
    try:
        if couleur is None or getattr(couleur, "type", None) != "rgb":
            return None
        v = couleur.rgb
        if isinstance(v, str) and len(v) == 8:
            return "#" + v[2:].upper()
    except Exception:
        pass
    return None


def _lire_cellule(cell, col, complet=False):
    d = {}
    v = cell.value
    if v is not None:
        if col in ("D", "G") and isinstance(v, (int, float)) and not isinstance(v, bool):
            # Heure saisie en nombre (9.3, 14) : texte « 9.30 », « 14 », jamais « 9.3 »
            entier = int(v)
            mn = int(round((v - entier) * 100))
            v = f"{entier}.{mn:02d}" if mn else str(entier)
        elif isinstance(v, datetime):
            v = v.strftime("%d/%m/%Y")
        elif isinstance(v, str):
            v = v.rstrip()
            if not v.strip():
                v = None
        if v is not None:
            d["v"] = v
    try:
        if cell.fill is not None and cell.fill.fill_type:
            bg = _rgb(cell.fill.fgColor)
            if bg:
                d["bg"] = bg
    except Exception:
        pass
    try:
        if cell.font is not None:
            fg = _rgb(cell.font.color)
            if fg and fg != "#000000":
                d["fg"] = fg
            if cell.font.b:
                d["b"] = 1
    except Exception:
        pass
    try:
        al = cell.alignment.horizontal
        if al in ("center", "left", "right"):
            d["al"] = al
    except Exception:
        pass
    if complet:
        # .xlsx enregistré par l'agenda : tout ce que l'agenda y avait mis revient
        try:
            f = cell.font
            if f.i:
                d["i"] = 1
            if f.u:
                d["s"] = 1
            if f.strike:
                d["x"] = 1
            if f.name and f.name != "Verdana":
                d["police"] = f.name
            if f.sz and float(f.sz) != TAILLE_XLSX:
                d["taille"] = int(f.sz) if float(f.sz).is_integer() else float(f.sz)
            if d.get("fg") == "#0000FF" and cell.hyperlink is not None:
                d.pop("fg")
        except Exception:
            pass
        try:
            bd = {}
            for k, cote in (("h", cell.border.top), ("b", cell.border.bottom),
                            ("g", cell.border.left), ("d", cell.border.right)):
                if cote is not None and cote.style and _rgb(cote.color) != "#BDBDBD":
                    bd[k] = 2 if cote.style in ("medium", "thick") else 1
            if bd:
                d["bd"] = bd
        except Exception:
            pass
        if cell.comment is not None and cell.comment.text:
            d["com"] = cell.comment.text
        if cell.hyperlink is not None and cell.hyperlink.target:
            d["lien"] = cell.hyperlink.target
    return d


def importer_xlsx(chemin=XLSX_DEFAUT):
    """Lit les feuilles « 2026 », « 2027 »... de AGENDA.xlsx (sans jamais
    l'écrire) et renvoie les données de l'agenda. Ligne de jour = colonne B
    « lundi »... et C = numéro du jour ; les lignes non vides qui suivent,
    jusqu'au jour suivant ou à un en-tête de mois, sont les lignes ajoutées
    de ce jour. En-têtes, totaux et lignes de séparation sont ignorés."""
    import openpyxl
    from openpyxl.utils import get_column_letter
    wb = openpyxl.load_workbook(chemin)
    lignes, annees, largeurs = [], {}, {}
    rapport = []
    nid = 1
    # .xlsx enregistré par l'agenda (ENREG. SOUS) : polices, bordures, commentaires,
    # liens, fusions et colonnes ajoutées reviennent aussi
    complet = (wb.properties.title or "") == MARQUE_XLSX
    colonnes_sup, cachees = [], []
    for ws in wb.worksheets:
        titre = ws.title.strip()
        if not re.fullmatch(r"\d{4}", titre):
            continue
        an = int(titre)
        cols_feuille = list(COLONNES)
        if complet:
            for j in range(len(COLONNES) + 1, ws.max_column + 1):
                t = ws.cell(11, j).value
                if t is None and all(ws.cell(r, j).value is None for r in range(12, ws.max_row + 1)):
                    continue
                cid = f"S{j - len(COLONNES)}"
                cols_feuille.append(cid)
                if not any(c["id"] == cid for c in colonnes_sup):
                    colonnes_sup.append({"id": cid, "titre": str(t or "").strip()})
            for j, col in enumerate(cols_feuille, 1):
                if ws.column_dimensions[get_column_letter(j)].hidden and col not in cachees:
                    cachees.append(col)
        fusions, couvertes = {}, set()
        for plage in ws.merged_cells.ranges:
            if plage.min_row == plage.max_row and plage.min_row >= 12 and plage.max_col > plage.min_col:
                fusions[(plage.min_row, plage.min_col)] = plage.max_col - plage.min_col + 1
                couvertes.update((plage.min_row, c) for c in range(plage.min_col + 1, plage.max_col + 1))

        def lire_rangee(r):
            cell = {}
            for i, col in enumerate(cols_feuille):
                if (r, i + 1) in couvertes and complet:
                    cell[col] = {}            # case cachée sous une fusion : rien à lire
                    continue
                cd = _lire_cellule(ws.cell(r, i + 1), col, complet)
                if (r, i + 1) in fusions and complet:
                    cd["fus"] = fusions[(r, i + 1)]
                cell[col] = cd
            return cell
        # 1er passage : couleurs « vides » (fond des cases sans rien)
        fonds_a, fonds_d = Counter(), Counter()
        for r in range(12, ws.max_row + 1):
            b = ws.cell(r, 2).value
            if isinstance(b, str) and b.strip().lower() in JOURS:
                c = _lire_cellule(ws.cell(r, 1), "A")
                fonds_a[c.get("bg")] += 1
                # fond des cases vides des lignes de jour seulement (pas des lignes moto)
                for k in (4, 5, 6, 7, 8, 9):
                    cell = ws.cell(r, k)
                    if cell.value is None:
                        fonds_d[_lire_cellule(cell, "D").get("bg")] += 1
        couleur_jour = (fonds_a.most_common(1) or [(None, 0)])[0][0] or "#99CC00"
        couleur_vide = (fonds_d.most_common(1) or [(None, 0)])[0][0] or couleur_jour
        quota = ws["K3"].value
        try:
            quota = float(str(quota).replace(",", "."))
            quota = int(quota) if quota.is_integer() else quota
        except (TypeError, ValueError):
            quota = None
        annees[str(an)] = {"quota_C": quota, "couleur_jour": couleur_jour,
                           "couleur_vide": couleur_vide}
        if not largeurs or an == max(int(a) for a in annees):
            for col in COLONNES:
                w = ws.column_dimensions[col].width
                if w:
                    largeurs[col] = int(w * 7 + 5)
            # Colonnes d'heure assez larges pour « 9.30 -10.30 »
            for col in ("D", "G"):
                largeurs[col] = max(largeurs.get(col, 0), 92)
        mois, jour_cour = None, None
        nb_jours = nb_extra = decal = 0
        for r in range(1, ws.max_row + 1):
            vals = [ws.cell(r, k).value for k in range(1, 16)]
            b, c = vals[1], vals[2]
            # En-tête de mois : « JANVIER » en B, ou en E et H à la fois
            nom_mois = None
            if isinstance(b, str) and b.strip().upper() in MOIS_CLES:
                nom_mois = b.strip().upper()
            elif (isinstance(vals[4], str) and vals[4].strip().upper() in MOIS_CLES
                  and str(vals[7] or "").strip().upper() == vals[4].strip().upper()):
                nom_mois = vals[4].strip().upper()
            if nom_mois:
                mois = MOIS_CLES[nom_mois]
            est_jour = (isinstance(b, str) and b.strip().lower() in JOURS
                        and isinstance(c, (int, float)) and not isinstance(c, bool))
            if est_jour and mois:
                try:
                    d = date(an, mois, int(c))
                except ValueError:
                    rapport.append(_TF('{0} ligne {1} : date impossible ({2} {3})', (an), (r), (c), (MOIS[mois - 1])))
                    jour_cour = None
                    continue
                if JOURS[d.weekday()] != b.strip().lower():
                    decal += 1
                    rapport.append(_TF('{0} ligne {1} : {2} {3} {4} ≠ {5}', (an), (r), (b), (int(c)), (MOIS[mois - 1]), (JOURS[d.weekday()])))
                jour_cour = d
                cell = lire_rangee(r)
                cell = {k: v for k, v in cell.items() if v}
                lignes.append({"id": nid, "date": d.isoformat(), "jour": 1, "c": cell})
                nid += 1
                nb_jours += 1
                continue
            entete = r < 12 or nom_mois is not None or any(
                isinstance(v, str) and (v.startswith("=")
                                        or v.strip().lower() in (_TE('matin', 'morning'), _TE('après midi', 'afternoon'), "apres midi"))
                for v in vals)
            if entete:
                jour_cour = None
                continue
            if jour_cour is None:
                continue
            cell = lire_rangee(r)
            a_valeur = any("v" in cd for col, cd in cell.items() if col not in "ABC")
            colore = any(cell[col].get("bg") not in (None, couleur_vide, couleur_jour) for col in "DEFGHI")
            # .xlsx de l'agenda : chaque ligne écrite est une vraie ligne, même vide
            if not (a_valeur or colore or (complet and any(cell.values()))):
                continue
            cell = {k: v for k, v in cell.items() if v}
            lignes.append({"id": nid, "date": jour_cour.isoformat(), "c": cell})
            nid += 1
            nb_extra += 1
        rapport.insert(0, _TF('{0} : {1} jours, {2} lignes ajoutées, {3} jour(s) de semaine différent(s)', (an), (nb_jours), (nb_extra), (decal)
))
    lignes.sort(key=lambda l: l["date"])  # tri stable : ordre du fichier gardé dans le jour
    # Palette : couleurs des cases écrites, nommées par leur texte le plus fréquent
    par_couleur = {}
    for l in lignes:
        for col in "EH":
            cd = l["c"].get(col, {})
            if cd.get("bg") and cd.get("v"):
                par_couleur.setdefault(cd["bg"], Counter())[str(cd["v"]).strip().upper()[:22]] += 1
    palette = []
    for bg, textes in sorted(par_couleur.items(), key=lambda kv: -sum(kv[1].values()))[:24]:
        palette.append({"bg": bg, "nom": textes.most_common(1)[0][0]})
    donnees = {"version": 1, "source": chemin,
               "importe_le": datetime.now().isoformat(timespec="seconds"),
               "annees": annees, "largeurs": largeurs or dict(LARGEURS_DEFAUT),
               "palette": palette, "lignes": lignes}
    if colonnes_sup:
        donnees["colonnes_sup"] = colonnes_sup
    if cachees:
        donnees["colonnes_cachees"] = cachees
    return donnees, rapport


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

    def enregistrer_sous(self, chemin):
        """L'agenda est écrit sous un autre nom et devient l'agenda ouvert."""
        self.chemin = chemin
        self.enregistrer(sauvegarde_forcee=True)

    def existe(self):
        return os.path.exists(self.chemin)

    def charger(self):
        if self.existe():
            with open(self.chemin, "r", encoding="utf-8") as f:
                self.donnees = json.load(f)
        else:
            self.donnees = {"version": 1, "annees": {}, "largeurs": dict(LARGEURS_DEFAUT),
                            "palette": [], "lignes": []}
            if VERSION_UTILISATEURS:
                # [VERSION-SANS-TABLEUR] agenda neuf : aucun compteur (chacun crée les
                # siens) ; colonnes HEURES…KM cachées (export .xlsx compris)
                self.donnees["compteurs"] = []
                self.donnees["colonnes_cachees"] = list(COLS_ORIGINE)
        self._migrer_texte_auto()
        self._migrer_bleus_journee()
        self._reindexer()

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

    def remplacer(self, donnees):
        self.donnees = donnees
        self.pile.clear()
        self._reindexer()
        self.enregistrer(sauvegarde_forcee=True)

    def _reindexer(self):
        self.par_date = {}
        for l in self.donnees["lignes"]:
            self.par_date.setdefault(l["date"], []).append(l)
        self._prochain_id = max((l.get("id", 0) for l in self.donnees["lignes"]), default=0) + 1

    @property
    def lignes(self):
        return self.donnees["lignes"]

    # ── [AGENDA-SAUVEGARDES] 09/12 (demandé), comme TABLEUR, TEXTE et le carnet :
    # copies datées AGENDAS\SAUVEGARDES\<nom>_AAAA-MM-JJ_HH-MM-SS.json, faites
    # avant la première écriture de chaque séance (l'état d'avant), puis au plus
    # une par heure, et à la fermeture (l'état final). Les 20 plus récentes sont
    # gardées ; OUVRIR ▲ propose les 10 dernières.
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
                v = l["c"].get(c, {}).get("v")
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    s[c] += v
        return s

    # Annulation (Ctrl+Z) : copie du ou des mois touchés avant chaque modification
    CLES_REGLAGES = ("formats", "colonnes_sup", "ordre_colonnes", "colonnes_cachees", "palette", "caches",
                     "repos", "passes", "compteurs", "unites_compteurs", "periodes_compteurs", "titres_colonnes", "conges",   # 15/12 : + compteurs
                     "jour_actuel", "ligne_journee")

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
                self.donnees["lignes"] = copie
                continue
            reste = [l for l in self.lignes if not l["date"].startswith(prefixe)]
            pos = next((i for i, l in enumerate(reste) if l["date"] >= prefixe), len(reste))
            reste[pos:pos] = copie
            self.donnees["lignes"] = reste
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

    def copier_vers(self, ligne, d_iso):
        """Copie le contenu D-O d'une ligne sous les lignes d'un autre jour."""
        n = self.inserer_apres_jour(d_iso)
        for col in "DEFGHIJKLMNO":
            if col in ligne["c"]:
                n["c"][col] = copy.deepcopy(ligne["c"][col])
        return n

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

    # ── [AGENDA-CONGES-ANNUELS] 13/12 (demandé) : total des jours de congés de
    # l'année, saisi dans RÉGLAGES ; seul ce chiffre fait foi pour la carte
    # « Congés restants » (l'ancien quota K3 du .xlsx importé est ignoré).
    # donnees["conges"] = {"annuel": nombre} ; absent ou vide = pas de décompte
    def conges_annuels(self):
        v = (self.donnees.get("conges") or {}).get("annuel")
        try:
            v = float(str(v).replace(",", "."))
        except (TypeError, ValueError):
            return None
        return int(v) if v.is_integer() else v

    def regler_conges(self, annuel):
        self.donnees.setdefault("conges", {})["annuel"] = annuel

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

    def retirer_repos(self, d_iso, demi):
        r = self.donnees.setdefault("repos", {})
        sauf = set(r.get("sauf", []))
        sauf.update(f"{d_iso}{x}" for x in (("M", "A") if demi == "J" else (demi,)))
        r["sauf"] = sorted(sauf)

    # ── [AGENDA-CATEGORIES-EDITION] 09/12 : couleur, ajout, suppression ──
    COLS_CATEGORIES = "DEFGHI"           # les cases dont la couleur dit la catégorie

    def categorie(self, bg):
        return next((e for e in self.donnees.setdefault("palette", []) if e.get("bg") == bg), None)

    def compter_cases(self, bg):
        return sum(1 for l in self.lignes for c in self.COLS_CATEGORIES
                   if (l["c"].get(c) or {}).get("bg") == bg)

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
            blanc = couleur_texte_auto(nouveau) == "#FFFFFF"
            for l in self.lignes:
                for col in self.COLS_CATEGORIES:
                    cd = l["c"].get(col)
                    if cd and cd.get("bg") == ancien:
                        cd["bg"] = nouveau
                        if blanc:
                            cd["fg"] = "#FFFFFF"
                        elif cd.get("fg") == "#FFFFFF":
                            cd.pop("fg")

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
            if l["date"].startswith(prec + "-") and l.get("jour"):
                d = date.fromisoformat(l["date"])
                modeles.setdefault((d.month, d.weekday()), l)
                modeles.setdefault((0, d.weekday()), l)
        d = date(an, 1, 1)
        nouvelles = []
        while d.year == an:
            m = modeles.get((d.month, d.weekday())) or modeles.get((0, d.weekday()))
            cell = {}
            for col, cd in (m or {}).get("c", {}).items():
                fmt = {k: v for k, v in cd.items() if k in ("bg", "fg", "b", "al")}
                if fmt:
                    cell[col] = fmt
            for col, v in (("A", ABREV[d.month - 1]), ("B", JOURS[d.weekday()]), ("C", d.day)):
                cell.setdefault(col, {"b": 1, "bg": info.get("couleur_jour") or "#339966"})["v"] = v
            nouvelles.append({"id": self._prochain_id, "date": d.isoformat(), "jour": 1, "c": cell})
            self._prochain_id += 1
            d += timedelta(days=1)
        self.donnees["lignes"] = [l for l in self.lignes if not l["date"].startswith(f"{an}-")] + nouvelles
        self.donnees["lignes"].sort(key=lambda l: l["date"])      # tri stable : l'ordre d'un jour reste
        self._reindexer()
        self.enregistrer(sauvegarde_forcee=True)

    def inserer_avant(self, ref):
        """[AGENDA-INSERER-LIGNE] 09/12 (demandé, comme TABLEUR) : ligne vide
        insérée juste au-dessus de la ligne ref, avec le format de celle-ci
        (couleurs, police, bordures) sans son contenu. Au-dessus de la ligne
        d'un jour, elle devient la dernière ligne du jour d'avant (c'est là
        qu'elle se voit) ; sinon elle appartient au même jour que ref."""
        idx = next(i for i, l in enumerate(self.lignes) if l is ref)
        d_iso = ref["date"]
        if ref.get("jour") and idx > 0 and self.lignes[idx - 1]["date"][:7] == d_iso[:7]:
            d_iso = self.lignes[idx - 1]["date"]
        cell = {}
        for col, cd in ref.get("c", {}).items():
            m = {k: v for k, v in cd.items() if k not in ("v", "com", "lien", "fus", "cache")}
            if m:
                cell[col] = m
        nouvelle = {"id": self._prochain_id, "date": d_iso, "c": cell}
        self._prochain_id += 1
        self.lignes.insert(idx, nouvelle)
        self._reindexer()
        return nouvelle

    def inserer_apres_jour(self, d_iso):
        """Nouvelle ligne sous les lignes du jour : couleurs de jour en A-C,
        fond vide en D-I, couleurs des colonnes de compteurs reprises."""
        modele = next((l for l in self.lignes_jour(d_iso) if l.get("jour")), None)
        info = self.annee(int(d_iso[:4]))
        cell = {}
        for col in "ABC":
            bg = (modele or {}).get("c", {}).get(col, {}).get("bg") or info.get("couleur_jour")
            if bg:
                cell[col] = {"bg": bg}
        # [AGENDA-DEMI-PRISE] 10/12 : fond « vert neutre » comme ses lignes
        # ajoutées à la main (AGENDA.xlsx 2026, 2 déc.) ; plus le jaune pâle
        # #FFFF99 deviné à l'import de 2026, qui est aussi une catégorie.
        for col in "DEFGHI":
            cell[col] = {"bg": VERT_NEUTRE, "b": 1}
        for col in COLS_COMPTEURS:
            bg = (modele or {}).get("c", {}).get(col, {}).get("bg")
            if bg:
                cell[col] = {"bg": bg, "b": 1, "al": "center"}
        nouvelle = {"id": self._prochain_id, "date": d_iso, "c": cell}
        self._prochain_id += 1
        idx = max((i for i, l in enumerate(self.lignes) if l["date"] == d_iso), default=None)
        if idx is None:
            idx = next((i for i, l in enumerate(self.lignes) if l["date"] > d_iso), len(self.lignes)) - 1
        self.lignes.insert(idx + 1, nouvelle)
        self._reindexer()
        return nouvelle

    def supprimer(self, ligne):
        if ligne.get("jour"):
            for cd in ligne["c"].values():
                cd.pop("v", None)
        else:
            self.lignes.remove(ligne)
        self._reindexer()


def evenements_jour(base, d_iso, filtrer=True):
    """Les « événements » d'un jour pour les vues SEMAINE / MOIS / ANNÉE,
    tirés des lignes : une moitié matin (D-E-F), une moitié après-midi
    (G-H-I). Même texte et même couleur des deux côtés, sans heure =
    journée entière. [AGENDA-SANS-COMPTEURS] 10/12 (demandé) : les colonnes
    de calcul (HEURES, C…) ne font plus de bloc ; elles restent en petit, en bas
    (« compteurs »)."""
    res = []
    for l in base.lignes_jour(d_iso):
        c = l["c"]
        demis = []
        for ch, ct, cl, demi in (("D", "E", "F", "M"), ("G", "H", "I", "A")):
            h, t, lieu = _txt(c, ch), _txt(c, ct), _txt(c, cl)
            if not (t or lieu):
                continue
            bg = c.get(ct, {}).get("bg") or c.get(cl, {}).get("bg") or "#FFFFFF"
            # [AGENDA-COULEUR-TEXTE] 10/12 : la couleur du tableur ; aucune = noir, comme
            # le tableur (avant : blanc d'office sur fond foncé, ex. « OK RDV »)
            fg = c.get(ct, {}).get("fg") or c.get(cl, {}).get("fg") or "#000000"
            deb, fin = lire_heures(h)
            # [AGENDA-DESC-PLAGE] 10/12 (demandé) : description affichée dans la case si choisi
            infos = (l.get("ev") or {}).get(demi, {})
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
                          # [AGENDA-GRAS] 10/12 : le gras du tableur (avant : tout en gras)
                          "gras": bool(c.get(ct if t else cl, {}).get("b")),
                          "ligne": l["id"], "jour": bool(l.get("jour"))})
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
    ligne = None : rien dans le tableur ; Modifier / Supprimer passent par les
    exceptions (BaseAgenda.retirer_repos)."""
    rm, ra = base.repos_du_jour(d_iso)
    demis = ["J"] if rm and ra else ["M"] * rm + ["A"] * ra
    bg = base.couleur_repos()
    titre = base.libelle_repos() or _T('REPOS')
    # [AGENDA-REPOS-TAILLE-12] 20/12 (demandé) : en 12, comme les évènements
    return [{"repos": True, "desc": "", "desc_plage": False, "taille": TAILLE_REPOS, "serie": None,
             "evenement": False, "rappel": None, "son": None, "rappel_jours": None, "cloche": "",
             "tid": None, "date": d_iso, "demi": demi, "heure": "", "deb": None, "fin": None,
             "titre": titre, "lieu": "", "bg": bg, "fg": couleur_texte_auto(bg), "gras": True,
             "ligne": None, "jour": True} for demi in demis]


# ── [AGENDA-NOUVEL-EVENEMENT] 09/12 (demandé) : fenêtre « Nouvel évènement ».
# Rien n'est gardé à part : l'évènement est écrit dans les lignes du tableur
# (heure / titre / lieu du matin D-E-F ou de l'après-midi G-H-I, couleur de la
# catégorie), et les vues JOUR … ANNÉE le relisent comme le reste. Si la
# demi-journée est prise sur toutes les lignes du jour, une ligne est ajoutée
# sous le jour. Les colonnes ne servent qu'aux comptes : la description et le
# lien de série sont rangés dans la ligne, sans colonne (ligne["ev"][demi]).
DEMIS_COLS = {"M": ("D", "E", "F"), "A": ("G", "H", "I")}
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
    for col in DEMIS_COLS[demi]:
        if col in DEMIS_COLS[demi][1:] and _txt(ligne["c"], col):
            return False
        if (ligne["c"].get(col, {}).get("bg") or "").upper() not in neutres:
            return False
    return True


def _ecrire_demi(ligne, demi, heure, ev, infos):
    for col, v in zip(DEMIS_COLS[demi], (heure, ev["titre"], ev["lieu"])):
        cd = ligne["c"].setdefault(col, {})
        if v:
            cd["v"] = v
        else:
            cd.pop("v", None)
        if "gras" in ev:                       # [AGENDA-GRAS] 10/12 (demandé)
            if ev["gras"]:
                cd["b"] = 1
            else:
                cd.pop("b", None)
        if ev.get("fg"):
            # [AGENDA-COULEUR-TEXTE] 10/12 (demandé) : couleur choisie à la saisie
            cd["fg"] = ev["fg"]
            if ev.get("bg"):
                cd["bg"] = ev["bg"]
        elif ev.get("bg"):
            cd["bg"] = ev["bg"]
            if couleur_texte_auto(ev["bg"]) == "#FFFFFF":
                cd["fg"] = "#FFFFFF"
            else:
                cd.pop("fg", None)
    if infos:
        ligne.setdefault("ev", {})[demi] = dict(infos)


def _vider_evenement(base, ev):
    """[AGENDA-MODIFIER-EVENEMENT] efface la demi-journée (ou la journée) de
    l'évènement : textes, couleur de catégorie et infos ; renvoie la ligne.
    10/12 (demandé) : la case redevient vert neutre, ligne du jour comprise."""
    ligne = base.ligne(ev["ligne"])
    if ligne is None:
        return None
    neutre = VERT_NEUTRE
    demis = ("M", "A") if ev["demi"] == "J" else (ev["demi"],)
    if ev["demi"] == "M" and _deborde_apres_midi(_txt(ligne["c"], "D")):
        # [AGENDA-DEBORDE-APREM] l'après-midi sans texte, de la même couleur, part avec
        c = ligne["c"]
        if (not any(_txt(c, col) for col in DEMIS_COLS["A"])
                and (c.get("H", {}).get("bg") or "").upper() == (c.get("E", {}).get("bg") or "").upper()):
            demis = ("M", "A")
    for demi in demis:
        for col in DEMIS_COLS[demi]:
            cd = ligne["c"].setdefault(col, {})
            cd.pop("v", None)
            cd.pop("fg", None)
            if not ev.get("brouillon"):        # [AGENDA-CREER-DEPUIS-CASES] fond d'origine gardé
                cd["bg"] = neutre
        (ligne.get("ev") or {}).pop(demi, None)
    if "ev" in ligne and not ligne["ev"]:
        del ligne["ev"]
    ligne.pop("parts", None)                   # [AGENDA-NOMBRES-PAR-EVENEMENT]
    return ligne


def _deborde_apres_midi(heure):
    """[AGENDA-DEBORDE-APREM] 10/12 (demandé) : un évènement du matin qui finit
    après 13 h (« 8-18 ») couvre aussi l'après-midi : dans le tableur, G-H-I
    prennent sa couleur, sans texte (comme ses lignes « 9.30 RDV » en rouge
    sur toute la ligne) ; les vues JOUR … ANNÉE ne lisent que le matin."""
    deb, fin = lire_heures(heure)
    return deb is not None and deb < DEBUT_APRES_MIDI and fin is not None and fin > DEBUT_APRES_MIDI


# [AGENDA-NOMBRES-PAR-EVENEMENT] 19/12/2026 (demandé) : chaque évènement a ses propres nombres, comme sur le
# téléphone. Un évènement du matin et un de l'après-midi peuvent être rangés ensemble : la case du compteur garde
# leur somme (les totaux ne changent pas), et ligne["parts"] = {col: part de l'après-midi}. Sans « parts » (avant
# cette date) : le nombre va à l'évènement de la couleur du compteur (DÉLÉGATION…), sinon à celui du matin.
def _nombre(ligne, col):
    v = ligne["c"].get(col, {}).get("v")
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0


def _poser_nombre(ligne, col, v):
    v = round(v, 4)
    cd = ligne["c"].setdefault(col, {})
    if v:
        cd["v"] = int(v) if float(v).is_integer() else v
        cd.setdefault("b", 1)
    else:
        cd.pop("v", None)


def _a_du_texte(ligne, demi):
    return any(_txt(ligne["c"], col) for col in DEMIS_COLS[demi][1:])


def _fond_demi(ligne, demi):
    _ch, ct, cl = DEMIS_COLS[demi]
    return (ligne["c"].get(ct, {}).get("bg") or ligne["c"].get(cl, {}).get("bg") or "#FFFFFF").upper()


def _partagee(ligne):
    """Deux évènements différents, matin et après-midi (pas un seul sur la journée, voir evenements_jour)."""
    if not (_a_du_texte(ligne, "M") and _a_du_texte(ligne, "A")):
        return False
    c = ligne["c"]
    sans_heure = lire_heures(_txt(c, "D"))[0] is None and lire_heures(_txt(c, "G"))[0] is None
    meme = (_txt(c, "E") or _txt(c, "F")) == (_txt(c, "H") or _txt(c, "I"))
    return not (sans_heure and meme and _fond_demi(ligne, "M") == _fond_demi(ligne, "A"))


def _nombre_demi(ligne, demi, col):
    """Nombre de l'évènement de cette demi-journée (« J » : toute la journée)."""
    n = _nombre(ligne, col)
    if not _partagee(ligne):
        return n
    if isinstance(ligne.get("parts"), dict):
        apm = ligne["parts"].get(col, 0)
        if 0 <= n < apm:                       # nombre du jour baissé depuis
            apm = n
    else:
        coul = str((COULEURS_COMPTEURS.get(col) or ("",))[0] or "").upper()
        apm = n if _fond_demi(ligne, "A") == coul != _fond_demi(ligne, "M") else 0
    return apm if demi == "A" else round(n - apm, 4)


def _fixer_parts(ligne):
    """Écrit qui a quoi, avant un changement (la couleur peut changer avec l'évènement)."""
    if not _partagee(ligne):
        ligne.pop("parts", None)
    else:
        parts = {col: _nombre_demi(ligne, "A", col) for col in COLS_COMPTEURS}
        ligne["parts"] = {col: v for col, v in parts.items() if v}


def _poser_nombre_demi(ligne, demi, col, v):
    v = v or 0
    if _partagee(ligne):
        _fixer_parts(ligne)
        autre = _nombre_demi(ligne, "M" if demi == "A" else "A", col)
        apm = v if demi == "A" else autre
        if apm:
            ligne["parts"][col] = apm
        else:
            ligne["parts"].pop(col, None)
        v += autre
    _poser_nombre(ligne, col, v)


def _retirer_evenement(base, ev):
    """_vider_evenement, et ses nombres partent avec lui si un autre évènement reste à côté."""
    ligne = base.ligne(ev["ligne"])
    if ligne is not None and ev["demi"] != "J" and _partagee(ligne):
        for col in COLS_COMPTEURS:
            _poser_nombre_demi(ligne, ev["demi"], col, 0)
    return _vider_evenement(base, ev)


def _ecrire_calculs(ligne, calculs):
    """[AGENDA-CALCULS-EVENEMENT] colonnes de calcul de la ligne : nombre écrit,
    None = case vidée (sa couleur et son format restent)."""
    if ligne is None:
        return
    for col, v in calculs.items():
        if v is None:
            ligne["c"].get(col, {}).pop("v", None)
        else:
            ligne["c"].setdefault(col, {})["v"] = v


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
    infos = (ligne.get("ev") or {}).get(demi) or {}
    m = infos.get("rappel")
    if m is None or m < 0:
        return False
    try:
        jour = date.fromisoformat(str(ligne["date"])[:10])
    except ValueError:
        return False
    if _debut_et_rappel(jour, _txt(ligne["c"], DEMIS_COLS[demi][0]), m,
                        infos.get("rappel_jours"))[1] <= datetime.now():
        return False
    if infos.get("rappel_jours") is not None:      # [AGENDA-RAPPEL-CHAQUE-JOUR]
        return True
    s = infos.get("serie")
    return not (s and any(i.get("serie") == s
                          for l in base.lignes_jour((jour - timedelta(days=1)).isoformat())
                          for i in (l.get("ev") or {}).values()))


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
        lignes = donnees.get("lignes") or []
        series_vues = {}
        for l in lignes:
            for demi, infos in (l.get("ev") or {}).items():
                if infos.get("serie"):
                    series_vues.setdefault(infos["serie"], set()).add(l.get("date", ""))
        for l in lignes:
            evs = l.get("ev") or {}
            d = str(l.get("date", ""))[:10]
            if not evs or not d:
                continue
            try:
                jour = date.fromisoformat(d)
            except ValueError:
                continue
            if not (j0 <= jour <= j1):
                continue
            c = l.get("c") or {}
            for demi, infos in evs.items():
                m = infos.get("rappel")
                if m is None or m < 0 or demi not in DEMIS_COLS:
                    continue
                s = infos.get("serie")
                if (s and infos.get("rappel_jours") is None       # [AGENDA-RAPPEL-CHAQUE-JOUR]
                        and (jour - _td(days=1)).isoformat() in series_vues.get(s, ())):
                    continue          # suite d'un évènement sur plusieurs jours
                ch, ct, cl = DEMIS_COLS[demi]
                h, t, lieu = _txt(c, ch), _txt(c, ct), _txt(c, cl)
                debut, moment = _debut_et_rappel(jour, h, m, infos.get("rappel_jours"))
                if demi == "A" and "M" in evs and not h and t and t == _txt(c, "E") and not _txt(c, "D") \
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
            for demi, infos in (l.get("ev") or {}).items()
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
        vieux = dict((l.get("ev") or {}).get(demi) or {})
        infos = {"serie": vieux.get("serie")}
        for cle in ("tid",):                       # [AGENDA-SYNCHRO] suivi téléphone gardé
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
        col_h = DEMIS_COLS[demi][0]
        heure = _txt(l["c"], col_h)
        if heure_changee and (heure or "").strip() == heure_anc:
            heure = heure_nouv
        for col in DEMIS_COLS[demi]:               # la demi-journée remise à neuf
            cd = l["c"].setdefault(col, {})
            cd.pop("v", None)
            cd.pop("fg", None)
            cd["bg"] = VERT_NEUTRE
        _ecrire_demi(l, demi, heure, ev, infos)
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
    # [AGENDA-EVENEMENT-JOURNEE] 12/12 (demandé) : case « Évènement » = affiché
    # en haut du jour (bande « journée »), heure ou pas ; jamais sur la ligne du
    # jour (elle garde l'emploi du temps) : une ligne ajoutée sous le jour
    evenement = bool(ev.get("evenement"))
    if evenement:
        infos["evenement"] = True
    places = []
    for d, demi, heure in jours:
        d_iso = d.isoformat()
        demis = ("M", "A") if demi == "J" else (demi,)
        deborde = (not evenement and demi == "M"
                   and _deborde_apres_midi(heure))     # [AGENDA-DEBORDE-APREM]
        libres = ("M", "A") if deborde else demis
        ligne = next((l for l in base.lignes_jour(d_iso)
                      if not (evenement and l.get("jour"))
                      and all(_demi_libre(base, l, x) for x in libres)), None)
        if ligne is None:
            ligne = base.inserer_apres_jour(d_iso)
        # [AGENDA-NOMBRES-PAR-EVENEMENT] les nombres déjà là restent à l'évènement déjà là
        deja = {col: _nombre(ligne, col) for col in COLS_COMPTEURS if demi == "M" and _nombre(ligne, col)}
        for x in demis:
            _ecrire_demi(ligne, x, heure, ev, infos)
        if _partagee(ligne):
            ligne["parts"] = deja
        if deborde:
            _ecrire_demi(ligne, "A", "", dict(ev, titre="", lieu=""), None)
        places.append((d_iso, ligne["id"]))
    return places


def lire_heure_saisie(texte):
    """« 9 », « 09:00 », « 9h50 », « 9.15 », « 950 » → minutes ; sinon None."""
    t = (texte or "").strip().lower().replace(" ", "")
    m = re.fullmatch(r"(\d{1,2})(?:[:h.,](\d{1,2})?)?", t) or re.fullmatch(r"(\d{1,2})(\d{2})", t)
    if not m:
        return None
    mn = m.group(2) or "0"
    h, mn = int(m.group(1)), int(mn) * (10 if len(mn) == 1 else 1)     # « 9.5 » = 9 h 50, comme le tableur
    if h > 23 or mn > 59:
        return None
    return h * 60 + mn


# ───────────────────────────── vue TABLEUR ─────────────────────────────

class DelegueCellule(QStyledItemDelegate):
    """Dessine chaque case avec sa couleur (pas de surlignage bleu à la
    sélection : un cadre noir, pour garder les couleurs lisibles)."""

    def paint(self, p, option, index):
        p.save()
        r = option.rect
        bg = index.data(Qt.ItemDataRole.BackgroundRole)
        p.fillRect(r, bg.color() if isinstance(bg, QBrush) else (bg or QColor("#FFFFFF")))
        texte = index.data(Qt.ItemDataRole.DisplayRole) or ""
        cache = index.data(ROLE_CACHE)
        if cache == FLOU_TOTAL:
            p.fillRect(r, QBrush(QColor("#9a9a9a"), Qt.BrushStyle.Dense4Pattern))
            texte = ""
        elif cache == FLOU_TEXTE and texte:
            texte = "▒" * max(1, len(texte))
        elif cache:
            p.fillRect(r, QColor(cache))
            texte = ""
        if texte and not cache and index.data(ROLE_CLOCHE):     # [AGENDA-CLOCHE]
            texte = index.data(ROLE_CLOCHE) + texte
        if texte:
            police = index.data(Qt.ItemDataRole.FontRole) or option.font
            fg = index.data(Qt.ItemDataRole.ForegroundRole)
            p.setFont(police)
            p.setPen(fg.color() if isinstance(fg, QBrush) else (fg or QColor("#000000")))
            al = index.data(ROLE_ALIGN) or "left"
            h = {"center": Qt.AlignmentFlag.AlignHCenter, "right": Qt.AlignmentFlag.AlignRight}.get(
                al, Qt.AlignmentFlag.AlignLeft)
            zone = r.adjusted(3, 0, -3, 0)
            texte = QFontMetrics(police).elidedText(texte, Qt.TextElideMode.ElideRight, zone.width())
            p.drawText(zone, _flag(h) | _flag(Qt.AlignmentFlag.AlignVCenter), texte)
        # Bordures (BORDURES ▾ en plein écran) : {"h","b","g","d"} → épaisseur
        bords = index.data(ROLE_BORD)
        if bords:
            for cote, ep in bords.items():
                p.setPen(QPen(QColor("#000000"), ep))
                d = ep / 2
                if cote == "h":
                    p.drawLine(QPointF(r.left(), r.top() + d), QPointF(r.right() + 1, r.top() + d))
                elif cote == "b":
                    p.drawLine(QPointF(r.left(), r.bottom() + 1 - d), QPointF(r.right() + 1, r.bottom() + 1 - d))
                elif cote == "g":
                    p.drawLine(QPointF(r.left() + d, r.top()), QPointF(r.left() + d, r.bottom() + 1))
                elif cote == "d":
                    p.drawLine(QPointF(r.right() + 1 - d, r.top()), QPointF(r.right() + 1 - d, r.bottom() + 1))
        # Commentaire : petit triangle rouge en haut à droite, comme TABLEUR et Excel
        if index.data(ROLE_COM):
            from PySide6.QtGui import QPolygonF
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QColor("#FF0000"))
            x, y = r.right() + 1, r.top()
            p.drawPolygon(QPolygonF([QPointF(x - 7, y), QPointF(x, y), QPointF(x, y + 7)]))
        # 09/12 : aujourd'hui = bande or en cadre autour des colonnes du jour (A-C),
        # le fond reste la couleur de la case (le nuancier se voit aussi ce jour-là)
        auj = index.data(ROLE_AUJ)
        if auj:
            p.setPen(QPen(QColor(OR), 3))
            p.setBrush(Qt.BrushStyle.NoBrush)
            x1, x2, y1, y2 = r.left() + 1.5, r.right() - 0.5, r.top() + 1.5, r.bottom() - 0.5
            p.drawLine(QPointF(r.left(), y1), QPointF(r.right() + 1, y1))
            p.drawLine(QPointF(r.left(), y2), QPointF(r.right() + 1, y2))
            if "g" in auj:
                p.drawLine(QPointF(x1, r.top()), QPointF(x1, r.bottom() + 1))
            if "d" in auj:
                p.drawLine(QPointF(x2, r.top()), QPointF(x2, r.bottom() + 1))
        if option.state & QStyle.StateFlag.State_Selected:
            p.setPen(QPen(QColor("#000000"), 2))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawRect(r.adjusted(1, 1, -1, -1))
        p.restore()

    def createEditor(self, parent, option, index):
        e = QLineEdit(parent)
        e.setStyleSheet("background:#FFFFFF;color:#000000;border:2px solid #DAA520;"
                        "font-family:Verdana;font-size:11px;font-weight:bold;")
        # [TABLEUR-FLECHES-VALIDENT] 13/12 : saisie commencée en tapant → les 4 flèches
        # valident ; commencée par F2 / double-clic → seules ↑ ↓ valident (← → dans le texte)
        vue = self.parent()
        e.setProperty("saisie_directe", bool(getattr(vue, "_saisie_directe", False)))
        return e

    FLECHES = (Qt.Key.Key_Up, Qt.Key.Key_Down, Qt.Key.Key_Left, Qt.Key.Key_Right)

    def eventFilter(self, ed, ev):
        """[TABLEUR-FLECHES-VALIDENT] 13/12 (demandé) : comme Excel, une flèche
        valide la case et passe à la voisine, sans Entrée avant."""
        if (ev.type() == QEvent.Type.KeyPress and isinstance(ed, QLineEdit)
                and ev.key() in self.FLECHES
                and not (ev.modifiers() & (Qt.KeyboardModifier.ShiftModifier
                                           | Qt.KeyboardModifier.ControlModifier
                                           | Qt.KeyboardModifier.AltModifier))):
            k = ev.key()
            if k in (Qt.Key.Key_Up, Qt.Key.Key_Down) or ed.property("saisie_directe"):
                vue = self.parent()
                self.commitData.emit(ed)
                self.closeEditor.emit(ed, QAbstractItemDelegate.EndEditHint.SubmitModelCache)
                if vue is not None:
                    vue.setFocus()
                    QApplication.sendEvent(vue, QKeyEvent(QEvent.Type.KeyPress, k,
                                                          Qt.KeyboardModifier.NoModifier))
                return True
        return super().eventFilter(ed, ev)


class VueTableur(QTableWidget):
    modifie = Signal()
    ligne_choisie = Signal(str, object)

    def keyPressEvent(self, e):
        # [TABLEUR-FLECHES-VALIDENT] une lettre tapée sur une case ouvre la saisie
        # « directe » (les flèches la valident) ; F2 / double-clic non
        if e.key() == Qt.Key.Key_Escape and self._copie:
            self.effacer_copie()   # [TABLEUR-FOURMIS] Échap : comme Excel
        t = e.text()
        self._saisie_directe = bool(t) and t.isprintable() and e.key() != Qt.Key.Key_F2
        try:
            super().keyPressEvent(e)
        finally:
            self._saisie_directe = False

    def __init__(self, base, parent=None):
        super().__init__(parent)
        self.base = base
        self._lignes = []
        self._row_total, self._row_debut, self._row_titre = {}, {}, {}
        self.zoom = 1.0
        self._chargement = False
        self.an = self.mois = None
        self.cols, self.editables = list(COLONNES), set(EDITABLES)
        self.verticalHeader().hide()
        self.verticalHeader().setDefaultSectionSize(20)
        self.setItemDelegate(DelegueCellule(self))
        self.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked
                             | QAbstractItemView.EditTrigger.EditKeyPressed
                             | QAbstractItemView.EditTrigger.AnyKeyPressed)
        self.setStyleSheet(
            "QTableWidget{background:#FFFFFF;color:#000000;gridline-color:#BDBDBD;"
            "font-family:Verdana;font-size:11px;border:none;}"
            "QHeaderView::section{background:#CCFFFF;color:#000000;border:1px solid #BDBDBD;"
            "padding:2px;font-family:Verdana;font-size:11px;}")
        self.horizontalHeader().setMinimumSectionSize(16)   # sinon Qt élargit C, J, K… d'office
        self.appliquer_colonnes()
        self.horizontalHeader().sectionResized.connect(self._largeur_changee)
        # [AGENDA-PLEIN-ECRAN] 12/12 (demandé) : le petit carré au-dessus de la barre
        # de défilement est retiré ; bouton « Plein écran » dans la barre du titre
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOn)
        # 12/12 (demandé) : coin entre les deux barres de défilement en noir (était blanc)
        coin = QWidget()
        coin.setStyleSheet("background:#000000;")
        self.setCornerWidget(coin)
        self.verticalScrollBar().valueChanged.connect(self._mois_visible_change)
        self.itemChanged.connect(self._case_changee)
        self.currentCellChanged.connect(self._cellule_courante_changee)
        # [TABLEUR-FOURMIS] 13/12 (demandé) : pointillés qui défilent autour des
        # cases copiées, comme dans TABLEUR (et Excel)
        self._copie = None            # {"lignes": (id haut, id bas), "cols": (G, D), "texte", "coupe"}
        self._decalage_fourmis = 0
        self.minuterie_fourmis = QTimer(self)
        self.minuterie_fourmis.setInterval(120)
        self.minuterie_fourmis.timeout.connect(self._avancer_fourmis)
        QApplication.clipboard().dataChanged.connect(self._presse_papiers_change)
        self.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.customContextMenuRequested.connect(self._menu)
        self.horizontalHeader().setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.horizontalHeader().customContextMenuRequested.connect(self._menu_entetes)
        # [SUPPR-AMBIGU] 13/12 : le context= passé au constructeur n'était pas pris
        # (raccourci de fenêtre) → en conflit avec Suppr des tâches, aucun ne marchait
        sc = QShortcut(QKeySequence(Qt.Key.Key_Delete), self, self.effacer_selection)
        sc.setContext(Qt.ShortcutContext.WidgetShortcut)

    # ── [AGENDA-COLONNES] 10/12 : + COLONNE / − COLONNE ──
    # Les 15 colonnes de l'agenda (A-O) restent ; − COLONNE les masque seulement.
    # + COLONNE ajoute une colonne libre (S1, S2…) à gauche de la case courante :
    # donnees["colonnes_sup"] = [{"id", "titre"}], donnees["ordre_colonnes"],
    # donnees["colonnes_cachees"].
    def entete(self, col):
        return titre_colonne(self.base.donnees, col)

    def appliquer_colonnes(self):
        d = self.base.donnees
        sup = [c["id"] for c in d.get("colonnes_sup", [])]
        ordre = [c for c in d.get("ordre_colonnes", []) if c in COLONNES or c in sup]
        ordre += [c for c in COLONNES + sup if c not in ordre]
        avant = self._chargement
        self._chargement = True
        self.cols, self.editables = ordre, set(EDITABLES) | set(sup)
        self.setColumnCount(len(ordre))
        self.setHorizontalHeaderLabels([self.entete(c) for c in ordre])
        caches = set(d.get("colonnes_cachees", []))
        for i, col in enumerate(ordre):
            self.setColumnWidth(i, int(d.get("largeurs", {}).get(col, LARGEURS_DEFAUT.get(col, 90))))
            self.setColumnHidden(i, col in caches)
        self._chargement = avant

    def ajouter_colonne(self):
        from PySide6.QtWidgets import QInputDialog
        titre, ok = QInputDialog.getText(self, _T('+ COLONNE'), _T('Titre de la nouvelle colonne :'))
        if not ok:
            return
        d = self.base.donnees
        self.base.memoriser(self.an or date.today().year, self.mois or 1)
        sup = d.setdefault("colonnes_sup", [])
        n = 1
        while any(c["id"] == f"S{n}" for c in sup):
            n += 1
        cid = f"S{n}"
        sup.append({"id": cid, "titre": titre.strip()})
        ordre = list(self.cols)
        ci = self.currentColumn()
        ordre.insert(ci if ci >= 3 else len(ordre), cid)    # jamais avant les colonnes du jour
        d["ordre_colonnes"] = ordre
        self.base.enregistrer()
        self.appliquer_colonnes()
        self.afficher(self.an, self.mois)
        self.modifie.emit()

    def retirer_colonne(self):
        """Colonne libre : supprimée (avec son contenu). Colonne de l'agenda :
        masquée seulement (clic droit sur les en-têtes → réafficher)."""
        ci = self.currentColumn()
        if ci < 0:
            return None
        col = self.cols[ci]
        d = self.base.donnees
        if col in COLONNES:
            if col in "ABC":
                return _T('Les colonnes du jour ne se retirent pas')
            self.base.memoriser(self.an, self.mois)
            caches = d.setdefault("colonnes_cachees", [])
            if col not in caches:
                caches.append(col)
            msg = _TF('Colonne « {0} » masquée (− COLONNE : clic droit pour la réafficher)', (self.entete(col) or col))
        else:
            if QMessageBox.question(self, _T('− COLONNE'), _TF('Supprimer la colonne « {0} » et tout son contenu, sur toutes les années ?', (self.entete(col))
)) \
                    != QMessageBox.StandardButton.Yes:
                return None
            self.base.memoriser(self.an, self.mois, tout=True)
            d["colonnes_sup"] = [c for c in d.get("colonnes_sup", []) if c["id"] != col]
            d["ordre_colonnes"] = [c for c in self.cols if c != col]
            for l in self.base.lignes:
                l["c"].pop(col, None)
            if d.get("compteurs"):          # [AGENDA-COMPTEURS-REGLABLES]
                d["compteurs"] = [e for e in d["compteurs"] if e.get("col") != col]
            appliquer_compteurs(d)
            msg = _T('Colonne supprimée (Ctrl+Z pour la retrouver)')
        self.base.enregistrer()
        self.appliquer_colonnes()
        self.afficher(self.an, self.mois)
        self.modifie.emit()
        return msg

    def reafficher_colonnes(self):
        self.base.memoriser(self.an, self.mois)
        self.base.donnees["colonnes_cachees"] = []
        self.base.enregistrer()
        self.appliquer_colonnes()
        self.afficher(self.an, self.mois)

    def _menu_entetes(self, pos):
        m = QMenu(self)
        m.setStyleSheet("QMenu{background:#2a2a2a;color:white;font-family:Verdana;font-size:11px;}"
                        "QMenu::item:selected{background:#DAA520;color:black;}")
        caches = self.base.donnees.get("colonnes_cachees", [])
        ci = self.horizontalHeader().logicalIndexAt(pos)
        if ci >= 0 and self.cols[ci] not in "ABC":
            col = self.cols[ci]
            m.addAction(_T('Renommer cette colonne…'), lambda: self.renommer_colonne(col))
            if col in self.base.donnees.get("titres_colonnes", {}):
                m.addAction(_TF("Revenir au titre d'origine « {0} »", (ENTETES[COLONNES.index(col)])),
                            lambda: self.renommer_colonne(col, origine=True))
        act = m.addAction(_TF('Réafficher les colonnes masquées ({0})', (len(caches))), self.reafficher_colonnes)
        act.setEnabled(bool(caches))
        m.exec(self.horizontalHeader().mapToGlobal(pos))

    def renommer_colonne(self, col, origine=False):
        """Toutes les colonnes sauf A-B-C (mois, jour, n°) : colonnes ajoutées
        comme colonnes de l'agenda (heure, matin, lieu, HEURES… KM)."""
        from PySide6.QtWidgets import QInputDialog
        if origine:
            titre, ok = None, True
        else:
            titre, ok = QInputDialog.getText(self, _T('COLONNE'), _T('Titre de la colonne :'), text=self.entete(col))
        if not ok:
            return
        d = self.base.donnees
        self.base.memoriser(self.an, self.mois)
        if col in COLONNES:
            perso = d.setdefault("titres_colonnes", {})
            if titre is None or titre.strip() == ENTETES[COLONNES.index(col)]:
                perso.pop(col, None)
            else:
                perso[col] = titre.strip()
        else:
            for c in d.get("colonnes_sup", []):
                if c["id"] == col:
                    c["titre"] = titre.strip()
        self.base.enregistrer()
        self.appliquer_colonnes()
        if self.an is not None:
            self.afficher(self.an, self.mois)
        self.ajuster_colonnes()
        self.modifie.emit()

    annee_voisine = Signal(int)     # -1 / +1 : la roulette dépasse le début ou la fin de l'année

    def wheelEvent(self, e):
        """[AGENDA-ROULETTE-ANNEES] 09/12 : déjà tout en bas de décembre, un cran de
        plus passe à janvier de l'année suivante ; tout en haut de janvier, à
        décembre de l'année d'avant."""
        vsb = self.verticalScrollBar()
        dy = e.angleDelta().y()
        if False and self.an is not None and dy:     # 09/12 : inutile, toutes les années sont à la suite
            if dy < 0 and vsb.value() >= vsb.maximum():
                self.annee_voisine.emit(1)
                e.accept()
                return
            if dy > 0 and vsb.value() <= vsb.minimum():
                self.annee_voisine.emit(-1)
                e.accept()
                return
        super().wheelEvent(e)

    def _largeur_changee(self, i, _avant, apres):
        if self._chargement:
            return
        self.base.donnees.setdefault("largeurs", {})[self.cols[i]] = apres
        QTimer.singleShot(800, self.base.enregistrer)

    # [AGENDA-LARGEURS-AUTO] 08/12 : colonnes ajustées au contenu de l'année,
    # la place restante va aux colonnes de texte (matin, après-midi, lieux)
    COLS_SOUPLES = {"E": 3, "H": 3, "F": 1, "I": 1}   # part de la place restante
    MAX_FIXE = 140                                     # colonne étroite : jamais plus large

    def resizeEvent(self, e):
        super().resizeEvent(e)
        if not hasattr(self, "_minut_largeurs"):
            self._minut_largeurs = QTimer(self)
            self._minut_largeurs.setSingleShot(True)
            self._minut_largeurs.timeout.connect(self._apres_redimension)
        self._minut_largeurs.start(120)

    def _apres_redimension(self):
        """[AGENDA-TABLEUR-GAUCHE] fenêtre ouverte ou rétrécie : largeurs
        recalculées, puis tableur calé à gauche (les jours restent visibles)."""
        self.ajuster_colonnes()
        hb = self.horizontalScrollBar()
        hb.setValue(hb.minimum())

    def _besoins(self):
        """Largeur utile de chaque colonne, calculée sur toute l'année affichée."""
        fm_n = QFontMetrics(self._police(False))
        fm_g = QFontMetrics(self._police(True))
        besoin = {}
        for i, col in enumerate(self.cols):
            h = self.horizontalHeaderItem(i)
            besoin[col] = fm_g.horizontalAdvance(h.text() if h else col) + 10
        besoin["B"] = max(besoin["B"], fm_g.horizontalAdvance("mercredi") + 10)
        for col in self.cols:
            if col not in COLONNES:
                besoin[col] = max(besoin[col], 60)
        besoin["A"] = max(besoin["A"], fm_g.horizontalAdvance("Déc") + 10)
        besoin["C"] = max(besoin["C"], fm_g.horizontalAdvance("31") + 10)
        # en-tête de B = nom du mois visible : le plus long
        besoin["B"] = max(besoin["B"], max(fm_g.horizontalAdvance(m) for m in MOIS) + 10)
        if self.an is None:
            return besoin
        # 10/12 : lignes de total comprises (« total septembre », sommes du mois)
        besoin["I"] = max(besoin["I"], max(fm_g.horizontalAdvance(f"total {m.lower()}") for m in MOIS) + 10)
        self._min_total_I = besoin["I"]
        for a, m in self._row_total:
            s = self.base.sommes(f"{a}-{m:02d}-")
            for col in COLS_COMPTEURS:
                if s[col]:
                    besoin[col] = max(besoin[col], fm_g.horizontalAdvance(fmt_nombre(s[col])) + 10)
        for l in self.base.lignes:
            for col, cd in l["c"].items():
                if col not in besoin or cd.get("fus"):     # case fusionnée : sa place est déjà large
                    continue
                perso = cd.get("taille") or cd.get("police") or cd.get("i")
                if col in "ABC":
                    if perso:     # colonnes du jour agrandies : place pour le plus long
                        fm = QFontMetrics(self.police_case(cd, True))
                        exemples = {"A": ABREV, "B": JOURS, "C": ["31"]}[col]
                        besoin[col] = max(besoin[col], max(fm.horizontalAdvance(x) for x in exemples) + 10)
                    continue
                txt = fmt_valeur(cd.get("v"), col)
                if txt:
                    fm = QFontMetrics(self.police_case(cd)) if perso else (fm_g if cd.get("b") else fm_n)
                    if col in "EFHI" and l.get("ev") and col in self._cases_cloche(l):
                        txt = self._cases_cloche(l)[col] + txt                 # [AGENDA-CLOCHE]
                    besoin[col] = max(besoin[col], fm.horizontalAdvance(txt) + 10)
        for cle, cols in self.base.donnees.get("formats", {}).items():
            if cle.startswith("total-"):
                for col, cd in cols.items():
                    if col in besoin and (cd.get("taille") or cd.get("police")):
                        txt = "total septembre" if col == "I" else "000,0"
                        besoin[col] = max(besoin[col], QFontMetrics(self.police_case(cd, True))
                                          .horizontalAdvance(txt) + 10)
        return besoin

    # [AGENDA-AJUSTER-CHOIX] 11/12 (demandé) : bouton AJUSTER = choix
    # automatique (recalcul à chaque changement) ou manuel (largeurs tirées à
    # la main gardées) ; « ajuster une fois » possible en manuel
    def largeurs_auto(self):
        return bool(self.base.donnees.get("largeurs_auto", True))

    def regler_largeurs_auto(self, auto):
        d = self.base.donnees
        if not auto:
            # passage en manuel : les largeurs affichées deviennent celles gardées
            larg = d.setdefault("largeurs", {})
            for i, col in enumerate(self.cols):
                if not self.isColumnHidden(i):
                    larg[col] = self.columnWidth(i)
        d["largeurs_auto"] = bool(auto)
        self.base.enregistrer()
        if auto:
            self.ajuster_colonnes()

    def remettre_largeurs_enregistrees(self):
        """Mode manuel : largeurs enregistrées (tirées à la main) remises."""
        larg = self.base.donnees.get("largeurs", {})
        avant = self._chargement
        self._chargement = True
        for i, col in enumerate(self.cols):
            if not self.isColumnHidden(i):
                self.setColumnWidth(i, int(larg.get(col, LARGEURS_DEFAUT.get(col, 90))))
        self._chargement = avant

    def ajuster_colonnes(self, force=False):
        """force : ajuster une fois même en mode manuel (largeurs alors gardées)."""
        if not force and not self.largeurs_auto():
            self.remettre_largeurs_enregistrees()
            return
        besoin = self._besoins()
        largeurs = {}
        caches = set(self.base.donnees.get("colonnes_cachees", []))
        for col in self.cols:
            largeurs[col] = 0 if col in caches else besoin[col]   # 10/12 : rien n'est coupé
        souples = {c: p for c, p in self.COLS_SOUPLES.items() if c not in caches}
        dispo = self.viewport().width() - 1
        vsb = self.verticalScrollBar()
        hauteur_lignes = sum(self.rowHeight(r) for r in range(self.rowCount()) if not self.isRowHidden(r))
        if not vsb.isVisible() and hauteur_lignes > self.viewport().height():
            dispo -= vsb.sizeHint().width()     # la barre de défilement va apparaître
        if dispo < 200:
            return
        total = sum(largeurs.values())
        parts = sum(souples.values()) or 1
        if total < dispo:
            # place en trop : répartie sur les colonnes de texte
            reste = dispo - total
            for col, p in souples.items():
                largeurs[col] += reste * p // parts
        # 10/12 (demandé) : trop large → aucune colonne coupée, le tableur défile
        # en largeur (barre en bas) ; plein écran pour tout voir d'un coup
        if total < dispo:
            # arrondis : le reste au pixel près va à la colonne « matin »
            if souples:
                largeurs[next(iter(souples))] += dispo - sum(largeurs.values())
        avant = self._chargement
        self._chargement = True          # ces largeurs-là ne sont pas enregistrées
        for i, col in enumerate(self.cols):
            if col not in caches:
                self.setColumnWidth(i, int(largeurs[col]))
        self._chargement = avant
        if force and not self.largeurs_auto():
            # ajustement demandé en mode manuel : ces largeurs deviennent les siennes
            larg = self.base.donnees.setdefault("largeurs", {})
            for col in self.cols:
                if col not in caches:
                    larg[col] = int(largeurs[col])
            self.base.enregistrer()

    def _police(self, gras):
        f = QFont("Verdana")
        f.setPixelSize(max(6, round(11 * self.zoom)))
        f.setBold(bool(gras))
        return f

    def police_case(self, cd, gras_force=False):
        """Police d'une case : gras/italique/souligné/barré, police et taille
        choisies en plein écran (taille en points, comme TABLEUR), zoom compris."""
        f = self._police(cd.get("b") or gras_force)
        if cd.get("police"):
            f.setFamily(cd["police"])
        if cd.get("taille"):
            f.setPointSizeF(float(cd["taille"]) * self.zoom)
        f.setItalic(bool(cd.get("i")))
        f.setUnderline(bool(cd.get("s")))
        f.setStrikeOut(bool(cd.get("x")))
        return f

    def _cases_cloche(self, l):
        """[AGENDA-CLOCHE] {colonne à marquer (le titre, sinon le lieu): 🔔 ou 🔔🔔}."""
        return {(ct if _txt(l["c"], ct) else cl): cloche_du_son(l["ev"][demi].get("son"))
                for demi, (_ch, ct, cl) in DEMIS_COLS.items()
                if (l.get("ev") or {}).get(demi) and rappel_a_venir(self.base, l, demi)}

    def afficher(self, an, mois, ligne_id=None, d_iso=None):
        """[AGENDA-TABLEUR-ANNEE] 09/12 : TOUTES les années à la suite (2026 puis
        2027…), d'un seul tenant : roulette et touches passent d'une année à
        l'autre sans saut. Sous chaque mois, sa ligne de total.
        self._lignes[row] = la ligne, ou None (titre ou total) ;
        _row_titre / _row_debut / _row_total : clé (an, mois)."""
        self._chargement = True
        self.an, self.mois = an, mois
        self._lignes, self._row_total, self._row_debut, self._row_titre = [], {}, {}, {}
        par_mois = {}
        for l in self.base.lignes:
            par_mois.setdefault((int(l["date"][:4]), int(l["date"][5:7])), []).append(l)
        for cle in sorted(par_mois):
            # [AGENDA-TITRE-MOIS] 10/12 : une ligne titre au début de chaque mois
            self._row_titre[cle] = len(self._lignes)
            self._lignes.append(None)
            self._row_debut[cle] = len(self._lignes)
            self._lignes.extend(par_mois[cle])
            self._row_total[cle] = len(self._lignes)
            self._lignes.append(None)
        self.clearContents()
        self.clearSpans()
        self.setRowCount(0)          # remet toutes les hauteurs de ligne à zéro
        self.setHorizontalHeaderItem(self.cols.index("B"), QTableWidgetItem(MOIS[mois - 1]))
        auj = date.today().isoformat()
        if not self._lignes:
            self.setRowCount(1)
            it = QTableWidgetItem(_TF("Rien pour {0} : l'année n'existe pas encore dans l'agenda.", (an)))
            it.setFlags(Qt.ItemFlag.ItemIsEnabled)
            self.setItem(0, 4, it)
            self._chargement = False
            return
        self.verticalHeader().setDefaultSectionSize(max(12, round(20 * self.zoom)))   # zoom
        self.setRowCount(len(self._lignes))
        coul_repos = self.base.couleur_repos()
        for row, l in enumerate(self._lignes):
            if l is None:
                continue
            d = date.fromisoformat(l["date"])
            cells = l["c"]
            jour = bool(l.get("jour"))
            # [AGENDA-REPOS] demi-journée de repos : fond des cases vides (sans couleur propre)
            rep_m, rep_a = self.base.repos_du_jour(d)
            neutres = {None, "#FFFFFF", self.base.annee(d.year).get("couleur_vide")}
            cloches = self._cases_cloche(l)
            for ci, col in enumerate(self.cols):
                cd = cells.get(col, {})
                if col == "A":
                    txt = (cd.get("v") or ABREV[d.month - 1]) if jour else ""
                elif col == "B":
                    txt = JOURS[d.weekday()] if jour else ""
                elif col == "C":
                    txt = str(d.day) if jour else ""
                else:
                    txt = fmt_valeur(cd.get("v"), col)
                it = QTableWidgetItem(txt)
                if col in cloches:
                    it.setData(ROLE_CLOCHE, cloches[col])
                bulle = txt if (txt and col in "EFHI") else ""     # texte entier au survol
                if cd.get("com"):
                    bulle = (bulle + "\n\n" if bulle else "") + _T('Commentaire : ') + cd["com"]
                    it.setData(ROLE_COM, cd["com"])
                if bulle:
                    it.setToolTip(sans_html(bulle))
                if cd.get("bd"):
                    it.setData(ROLE_BORD, dict(cd["bd"]))
                if cd.get("cache"):
                    it.setData(ROLE_CACHE, cd["cache"])
                if cd.get("lien"):
                    it.setData(ROLE_LIEN, cd["lien"])
                    it.setToolTip(sans_html((bulle + "\n\n" if bulle else "") + _TF("Lien : {0}\n(Ctrl+clic pour l'ouvrir)", (cd['lien']))))
                bg = cd.get("bg") or "#FFFFFF"
                if ((rep_m and col in ("D", "E", "F")) or (rep_a and col in ("G", "H", "I")))                         and cd.get("bg") in neutres:
                    bg = "#FFFFFF" if est_sans_couleur(coul_repos) else coul_repos
                if col in "ABC" and l["date"] == auj:
                    bg = OR      # 09/12 : il préfère garder le fond or du jour en cours (pas le cadre)
                fg = cd.get("fg") or ("#0000FF" if cd.get("lien") else "#000000")
                if est_sans_couleur(bg):           # [SANS-COULEUR] case blanche, texte noir
                    bg, fg = "#FFFFFF", "#000000" if fg.upper() == "#FFFFFF" else fg
                it.setBackground(QColor(bg))
                it.setForeground(QColor(fg))
                police = self.police_case(cd, col in "ABC")
                if cd.get("lien"):
                    police.setUnderline(True)      # lien bleu souligné, comme TABLEUR
                it.setFont(police)
                it.setData(ROLE_ALIGN, cd.get("al") or ("center" if col in "CDGJKLMNO" else "left"))
                drapeaux = Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable
                if col in self.editables:
                    drapeaux |= Qt.ItemFlag.ItemIsEditable
                it.setFlags(drapeaux)
                self.setItem(row, ci, it)
        # cases fusionnées (FUSIONNER) : la première couvre les suivantes de la ligne
        for row, l in enumerate(self._lignes):
            if l is None:
                continue
            for ci, col in enumerate(self.cols):
                n = l["c"].get(col, {}).get("fus")
                if n and n > 1:
                    self.setSpan(row, ci, 1, min(n, len(self.cols) - ci))
        for cle in self._row_total:
            self._ligne_total(cle)
        police_titre = QFont("Verdana")
        police_titre.setPixelSize(max(8, round(15 * self.zoom)))
        police_titre.setBold(True)
        police_titre.setLetterSpacing(QFont.SpacingType.AbsoluteSpacing, 3)
        for (a, m), row in self._row_titre.items():
            fmt = self.format_special(row, "A")
            it = QTableWidgetItem(f"{MOIS[m - 1]} {a}")
            it.setBackground(QColor(fmt.get("bg") or "#A52A2A"))
            it.setForeground(QColor(fmt.get("fg") or "#FFFFFF"))
            pt = QFont(police_titre)
            if fmt.get("police"):
                pt.setFamily(fmt["police"])
            if fmt.get("taille"):
                pt.setPointSizeF(float(fmt["taille"]) * self.zoom)
            pt.setItalic(bool(fmt.get("i")))
            pt.setUnderline(bool(fmt.get("s")))
            pt.setStrikeOut(bool(fmt.get("x")))
            it.setFont(pt)
            it.setData(ROLE_ALIGN, fmt.get("al") or "center")
            if fmt.get("bd"):
                it.setData(ROLE_BORD, dict(fmt["bd"]))
            it.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
            self.setItem(row, 0, it)
            self.setSpan(row, 0, 1, len(self.cols))
            self.setRowHeight(row, max(16, round(30 * self.zoom), QFontMetrics(pt).height() + 8))
        self._ajuster_hauteurs()
        # Catégories décochées à gauche : leurs lignes ajoutées sont cachées
        # (jamais les lignes de jour)
        caches = self.base.caches()
        for row, l in enumerate(self._lignes):
            cacher = False
            if l is not None and caches and not l.get("jour"):
                evs = [e for e in evenements_jour(self.base, l["date"], filtrer=False) if e["ligne"] == l["id"]]
                cacher = bool(evs) and all(e["bg"] in caches for e in evs)
            self.setRowHidden(row, cacher)
        cible = None
        if ligne_id is not None:
            cible = next((i for i, l in enumerate(self._lignes) if l and l["id"] == ligne_id), None)
        if cible is None and d_iso:
            cible = next((i for i, l in enumerate(self._lignes) if l and l["date"] == d_iso), None)
        self.ajuster_colonnes()
        if cible is not None:
            self.setCurrentCell(cible, self.cols.index("E"))
            self.scrollToItem(self.item(cible, self.cols.index("E")), QAbstractItemView.ScrollHint.PositionAtCenter)
        elif (an, mois) in self._row_debut:
            # seulement le mois demandé (flèches du mini-calendrier) : son titre en haut
            self.setCurrentCell(self._row_debut[(an, mois)], self.cols.index("E"))
            self.scrollToItem(self.item(self._row_titre[(an, mois)], 0), QAbstractItemView.ScrollHint.PositionAtTop)
        # [AGENDA-TABLEUR-GAUCHE] 09/12 (demandé) : fenêtre étroite, le tableur
        # restait poussé à droite (la case choisie, colonne E, centrée) ; il
        # s'ouvre calé à gauche pour qu'on voie les jours. Deux fois : Qt peut
        # refaire le défilement au tour suivant.
        hb = self.horizontalScrollBar()
        hb.setValue(hb.minimum())
        QTimer.singleShot(0, lambda: hb.setValue(hb.minimum()))
        self._chargement = False
        self._mois_visible_change()

    # ── mois visible pendant le défilement ──
    mois_visible = Signal(int, int)    # an, mois du milieu de l'écran

    def _mois_au_milieu(self):
        row = self.rowAt(self.viewport().height() // 2)
        if row < 0:
            row = self.rowAt(0)
        titres = {r: cle for cle, r in self._row_titre.items()}
        for r in range(row, -1, -1):          # une ligne de total : on prend le mois au-dessus
            if r in titres:
                return titres[r]
            l = self._ligne_de(r)
            if l is not None:
                return int(l["date"][:4]), int(l["date"][5:7])
        return self.an, self.mois

    def _mois_visible_change(self, *_):
        if self._chargement or not self._lignes:
            return
        a, m = self._mois_au_milieu()
        if m and (a, m) != (self.an, self.mois):
            self.an, self.mois = a, m
            self.setHorizontalHeaderItem(self.cols.index("B"), QTableWidgetItem(MOIS[m - 1]))
            self.mois_visible.emit(a, m)

    def _cellule_courante_changee(self, row, _col, ancien_row, _ancien_col):
        if self._chargement or row == ancien_row:
            return
        l = self._ligne_de(row)
        if l is not None:
            self.ligne_choisie.emit(l["date"], l["id"])

    def selection(self):
        l = self._ligne_de(self.currentRow())
        return (l["date"], l["id"]) if l else (None, None)

    def _ajuster_hauteurs(self, rangees=None):
        """Une ligne s'agrandit si une de ses cases a une police plus grande."""
        base = max(12, round(20 * self.zoom))
        titres = set(self._row_titre.values())
        for row in (rangees if rangees is not None else range(self.rowCount())):
            if row in titres:
                continue
            h = base
            for ci in range(self.columnCount()):
                it = self.item(row, ci)
                if it is not None and it.text():
                    f = it.font()
                    if f.pointSizeF() > 0 or f.family() != "Verdana":
                        h = max(h, QFontMetrics(f).height() + 6)
            if self.rowHeight(row) != h:
                self.setRowHeight(row, h)

    def _ligne_total(self, cle):
        row = self._row_total.get(cle)
        if row is None:
            return
        an, mois = cle
        s = self.base.sommes(f"{an}-{mois:02d}-")
        was = self._chargement
        self._chargement = True
        for ci, col in enumerate(self.cols):
            txt = ""
            if col == "I":
                txt = f"total {MOIS[mois - 1].lower()}"
            elif col in COLS_COMPTEURS and s[col]:
                txt = fmt_compteur(s[col], next((x for x in compteurs_de(self.base.donnees) if x["col"] == col), {}))
            fmt = self.format_special(row, col)
            it = QTableWidgetItem(txt)
            it.setBackground(QColor(fmt.get("bg") or "#E8E8E8"))
            it.setForeground(QColor(fmt.get("fg") or "#000000"))
            it.setFont(self.police_case(fmt, True))
            it.setData(ROLE_ALIGN, fmt.get("al") or ("right" if col == "I" else "center"))
            if fmt.get("bd"):
                it.setData(ROLE_BORD, dict(fmt["bd"]))
            it.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
            self.setItem(row, ci, it)
        self._chargement = was

    def _ligne_de(self, row):
        return self._lignes[row] if 0 <= row < len(self._lignes) else None

    def _memoriser(self, lignes):
        """Copie pour Ctrl+Z de tous les mois touchés par ces lignes."""
        mois = sorted({(int(l["date"][:4]), int(l["date"][5:7])) for l in lignes if l is not None})
        if not mois and self.an:
            mois = [(self.an, self.mois)]   # titres/totaux seuls : leurs formats sont gardés aussi
        if mois:
            self.base.memoriser(mois[0][0], mois[0][1], *mois[1:])

    def _case_changee(self, it):
        if self._chargement:
            return
        self.effacer_copie()
        l = self._ligne_de(it.row())
        col = self.cols[it.column()]
        if l is None or col not in self.editables:
            return
        texte = it.text().strip()
        val = lire_nombre(texte) if col in COLS_COMPTEURS else (texte or None)
        if l["c"].get(col, {}).get("v") == val:
            return
        self._memoriser([l])
        cd = l["c"].setdefault(col, {})
        if val is None:
            cd.pop("v", None)
        else:
            cd["v"] = val
            if col in self.editables and "b" not in cd:
                cd["b"] = 1
        self.base.enregistrer()
        self._chargement = True
        it.setText(fmt_valeur(val, col))
        self._chargement = False
        if col in COLS_COMPTEURS:
            self._ligne_total((int(l["date"][:4]), int(l["date"][5:7])))
        self.modifie.emit()

    def _cases_editables(self):
        res = []
        for it in self.selectedItems():
            l = self._ligne_de(it.row())
            if l is not None and self.cols[it.column()] in self.editables:
                res.append((l, self.cols[it.column()]))
        return res

    # [AGENDA-FORMAT-PARTOUT] 10/12 : la mise en forme (taille, couleurs, gras…)
    # vaut pour TOUTES les cases : colonnes du jour (A-C), titre du mois, totaux.
    # Titres et totaux gardent leur format dans donnees["formats"].
    def _cle_speciale(self, row):
        for (a, m), r in self._row_titre.items():
            if r == row:
                return f"titre-{a}-{m:02d}"
        for (a, m), r in self._row_total.items():
            if r == row:
                return f"total-{a}-{m:02d}"
        return None

    def _cd_de(self, row, ci):
        """Dictionnaire de format (et de valeur pour une ligne) d'une case."""
        col = self.cols[ci]
        l = self._ligne_de(row)
        if l is not None:
            return l["c"].setdefault(col, {})
        cle = self._cle_speciale(row)
        if cle is None:
            return None
        if cle.startswith("titre"):
            col = "A"                     # le titre occupe toute la ligne
        return self.base.donnees.setdefault("formats", {}).setdefault(cle, {}).setdefault(col, {})

    def format_special(self, row, col):
        cle = self._cle_speciale(row)
        return (self.base.donnees.get("formats", {}).get(cle, {}).get(col, {})) if cle else {}

    def _cases_format(self):
        """[(cd, ligne ou None)] de toutes les cases choisies, sans doublon."""
        res, vus = [], set()
        for it in self.selectedItems():
            cd = self._cd_de(it.row(), it.column())
            if cd is not None and id(cd) not in vus:
                vus.add(id(cd))
                res.append((cd, self._ligne_de(it.row())))
        return res

    def effacer_selection(self):
        cases = [(l, c) for l, c in self._cases_editables() if "v" in l["c"].get(c, {})]
        if not cases:
            return
        self._memoriser([l for l, _c in cases])
        for l, c in cases:
            l["c"][c].pop("v", None)
        self.base.enregistrer()
        self.recharger()
        self.modifie.emit()

    def colorer_selection(self, bg):
        fg = couleur_texte_auto(bg) if bg else "#000000"

        def fonction(cd):
            if bg:
                cd["bg"] = bg
            else:
                cd.pop("bg", None)          # « aucun remplissage » : couleur d'origine
            if fg == "#FFFFFF":
                cd["fg"] = fg
            else:
                cd.pop("fg", None)
        self.modifier_cases(fonction)

    # ── [AGENDA-CONTROLES-TABLEUR] 10/12 : actions des barres de TABLEUR (plein écran) ──
    def modifier_cases(self, fonction):
        """Applique fonction(cd) à chaque case choisie (toutes, titres et totaux
        compris) ; Ctrl+Z possible."""
        cases = self._cases_format()
        if not cases:
            return False
        self._memoriser([l for _cd, l in cases])
        for cd, _l in cases:
            fonction(cd)
        self.base.enregistrer()
        self.recharger()
        self.modifie.emit()
        return True

    def case_courante(self):
        row, ci = self.currentRow(), self.currentColumn()
        l = self._ligne_de(row)
        col = self.cols[ci] if ci >= 0 else None
        if l is None and col:
            cle = self._cle_speciale(row)
            return self.format_special(row, "A" if cle and cle.startswith("titre") else col), None, col
        return (l["c"].get(col, {}) if l is not None and col else {}), l, col

    def aligner(self, al):
        self.modifier_cases(lambda cd: cd.__setitem__("al", al))

    def basculer_style(self, cle):
        """G / I / S / BARRÉ : allumé sur toutes les cases → éteint, sinon allumé."""
        cases = self._cases_format()
        if not cases:
            return
        tous = all(cd.get(cle) for cd, _l in cases)
        self.modifier_cases(lambda cd: cd.pop(cle, None) if tous else cd.__setitem__(cle, 1))

    def changer_police(self, famille):
        self.modifier_cases(lambda cd: cd.pop("police", None) if famille == "Verdana"
                            else cd.__setitem__("police", famille))

    def changer_taille(self, taille):
        self.modifier_cases(lambda cd: cd.__setitem__("taille", taille))

    def _plages_editables(self):
        """Toutes les cases de chaque plage choisie, avec leur place dans la plage."""
        res = []
        for p in self.selectedRanges():
            for r in range(p.topRow(), p.bottomRow() + 1):
                for ci in range(p.leftColumn(), p.rightColumn() + 1):
                    cd = self._cd_de(r, ci)
                    if cd is not None:
                        res.append((self._ligne_de(r), cd, r == p.topRow(), r == p.bottomRow(),
                                    ci == p.leftColumn(), ci == p.rightColumn()))
        return res

    def bordures(self, mode):
        cases = self._plages_editables()
        if not cases:
            return
        self._memoriser([c[0] for c in cases])
        for l, cd, haut, bas, gauche, droite in cases:
            bd = dict(cd.get("bd") or {})
            if mode == "aucune":
                bd = {}
            elif mode == "toutes":
                bd = {"h": 1, "b": 1, "g": 1, "d": 1}
            elif mode in ("contour", "contour_epais"):
                ep = 2 if mode == "contour_epais" else 1
                for cote, oui in (("h", haut), ("b", bas), ("g", gauche), ("d", droite)):
                    if oui:
                        bd[cote] = ep
            elif mode in ("b", "b2") and bas:
                bd["b"] = 2 if mode == "b2" else 1
            elif mode == "h" and haut:
                bd["h"] = 1
            elif mode == "g" and gauche:
                bd["g"] = 1
            elif mode == "d" and droite:
                bd["d"] = 1
            if bd:
                cd["bd"] = bd
            else:
                cd.pop("bd", None)
        self.base.enregistrer()
        self.recharger()
        self.modifie.emit()

    def commentaire(self):
        from PySide6.QtWidgets import QInputDialog
        cd, l, col = self.case_courante()
        if l is None or col not in self.editables:
            return
        texte, ok = QInputDialog.getMultiLineText(
            self, _T('COMMENTAIRE'), _T('Commentaire de la case (vide = supprimer) :'), cd.get("com", ""))
        if not ok:
            return
        self._memoriser([l])
        cd = l["c"].setdefault(col, {})
        if texte.strip():
            cd["com"] = texte.strip()
        else:
            cd.pop("com", None)
        self.base.enregistrer()
        self.recharger()
        self.modifie.emit()

    def lignes_choisies(self):
        vues, res = set(), []
        for it in self.selectedItems():
            l = self._ligne_de(it.row())
            if l is not None and l["id"] not in vues:
                vues.add(l["id"])
                res.append(l)
        if not res:
            _cd, l, _c = self.case_courante()
            if l is not None:
                res = [l]
        return res

    def supprimer_lignes(self):
        """− LIGNE : les lignes ajoutées sont supprimées, les lignes de jour vidées."""
        lignes = self.lignes_choisies()
        if not lignes:
            return
        self._memoriser(lignes)
        d = lignes[0]["date"]
        for l in lignes:
            self.base.supprimer(l)
        self.base.enregistrer()
        self.afficher(self.an, self.mois, d_iso=d)
        self.modifie.emit()

    def inserer_ligne(self):
        """+ LIGNE comme TABLEUR : une ligne vide au-dessus de la case choisie,
        au même format ; l'affichage ne saute pas (09/12, demandé)."""
        row, ci = self.currentRow(), self.currentColumn()
        l = self._ligne_de(row)
        if l is None:
            # titre ou total : la ligne va à la fin du mois du dessus / du jour
            prec = next((self._ligne_de(r) for r in range(row - 1, -1, -1) if self._ligne_de(r)), None)
            if prec is not None:
                self._ajouter_ligne(prec["date"])
            return
        self._memoriser([l])
        n = self.base.inserer_avant(l)
        self.base.enregistrer()
        haut = self.verticalScrollBar().value()
        self.afficher(self.an, self.mois, ligne_id=n["id"])
        self.verticalScrollBar().setValue(haut)
        r = next((i for i, x in enumerate(self._lignes) if x and x["id"] == n["id"]), None)
        if r is not None:
            self.setCurrentCell(r, max(ci, 0))
        self.modifie.emit()

    def texte_selection(self):
        plages = self.selectedRanges()
        if not plages:
            return ""
        p = plages[0]
        lignes = []
        for r in range(p.topRow(), p.bottomRow() + 1):
            if self.isRowHidden(r) or self._ligne_de(r) is None:
                continue
            lignes.append("\t".join((self.item(r, c).text() if self.item(r, c) else "")
                                    for c in range(p.leftColumn(), p.rightColumn() + 1)))
        return "\n".join(lignes)

    def copier(self, coupe=False):
        texte = self.texte_selection()
        plages = self.selectedRanges()
        self._copie = None
        if plages:
            p = plages[0]
            lh = next((self._ligne_de(r) for r in range(p.topRow(), p.bottomRow() + 1)
                       if self._ligne_de(r) is not None and not self.isRowHidden(r)), None)
            lb = next((self._ligne_de(r) for r in range(p.bottomRow(), p.topRow() - 1, -1)
                       if self._ligne_de(r) is not None and not self.isRowHidden(r)), None)
            if lh is not None and lb is not None:
                self._copie = {"lignes": (lh["id"], lb["id"]),
                               "cols": (self.cols[p.leftColumn()], self.cols[p.rightColumn()]),
                               "texte": texte, "coupe": coupe}
        QApplication.clipboard().setText(texte)
        self._montrer_copie()

    def couper(self):
        self.copier(coupe=True)
        self.effacer_selection()

    # ── [TABLEUR-FOURMIS] entourage des cases copiées ──
    def _montrer_copie(self):
        if self._copie:
            if not self.minuterie_fourmis.isActive():
                self.minuterie_fourmis.start()
        else:
            self.minuterie_fourmis.stop()
        self.viewport().update()

    def effacer_copie(self):
        """Échap, saisie d'une case, collage d'un couper ou copie faite ailleurs :
        l'entourage disparaît (le texte reste dans le presse-papiers)."""
        if self._copie:
            self._copie = None
            self._montrer_copie()

    def _presse_papiers_change(self):
        if self._copie and QApplication.clipboard().text() != self._copie["texte"]:
            self.effacer_copie()

    def _zone_copie(self):
        """Rectangle de la zone copiée à l'écran, ou None (autre mois, colonne cachée…)."""
        c = self._copie
        if not c:
            return None
        rows = {}
        for r, l in enumerate(self._lignes):
            if l and l["id"] in c["lignes"] and l["id"] not in rows:
                rows[l["id"]] = r
        if len(rows) < len(set(c["lignes"])) or any(x not in self.cols for x in c["cols"]):
            return None
        rh, rb = rows[c["lignes"][0]], rows[c["lignes"][1]]
        cg, cd = self.cols.index(c["cols"][0]), self.cols.index(c["cols"][1])
        zone = self.visualRect(self.model().index(rh, cg)).united(
            self.visualRect(self.model().index(rb, cd)))
        return zone if zone.isValid() else None

    def _avancer_fourmis(self):
        self._decalage_fourmis = (self._decalage_fourmis + 1) % 8
        zone = self._zone_copie()
        if zone is not None:
            from PySide6.QtGui import QRegion
            bande = QRegion(zone.adjusted(-3, -3, 3, 3)).subtracted(QRegion(zone.adjusted(4, 4, -4, -4)))
            self.viewport().update(bande)

    def paintEvent(self, e):
        super().paintEvent(e)
        zone = self._zone_copie()
        if zone is None:
            return
        p = QPainter(self.viewport())
        cadre = zone.adjusted(0, 0, -1, -1)
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.setPen(QPen(QColor("white"), 2))
        p.drawRect(cadre)
        stylo = QPen(QColor("black"), 2)
        stylo.setDashPattern([3, 3])
        stylo.setDashOffset(self._decalage_fourmis)
        p.setPen(stylo)
        p.drawRect(cadre)
        p.end()

    def coller(self):
        """Colle du texte (une ou plusieurs cases, séparées par tabulations et
        lignes) à partir de la case choisie ; seules les colonnes D à O changent."""
        from PySide6.QtWidgets import QApplication
        texte = QApplication.clipboard().text()
        if not texte or self.currentRow() < 0:
            return
        rangees = [t.split("\t") for t in texte.rstrip("\n").split("\n")]
        r0, c0 = self.currentRow(), self.currentColumn()
        cibles, r = [], r0
        for valeurs in rangees:
            while r < self.rowCount() and (self._ligne_de(r) is None or self.isRowHidden(r)):
                r += 1
            l = self._ligne_de(r)
            if l is None:
                break
            for j, v in enumerate(valeurs):
                ci = c0 + j
                if ci < len(self.cols) and self.cols[ci] in self.editables:
                    cibles.append((l, self.cols[ci], v.strip()))
            r += 1
        if not cibles:
            return
        self._memoriser([l for l, _c, _v in cibles])
        for l, col, v in cibles:
            cd = l["c"].setdefault(col, {})
            val = lire_nombre(v) if col in COLS_COMPTEURS else (v or None)
            if val is None:
                cd.pop("v", None)
            else:
                cd["v"] = val
        self.base.enregistrer()
        self.recharger()
        if self._copie and self._copie.get("coupe"):
            self.effacer_copie()
        self.modifie.emit()

    def zoomer(self, sens=0, valeur=None):
        self.zoom = valeur if valeur is not None else max(0.5, min(3.0, round(self.zoom + 0.1 * sens, 2)))
        self.recharger()

    # ── calculs, =, LIEN, CACHE ──
    def _nombre(self, row, ci):
        l = self._ligne_de(row)
        if l is None:
            return None
        v = l["c"].get(self.cols[ci], {}).get("v")
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return v
        v = lire_nombre(v if isinstance(v, str) else "")
        return v if isinstance(v, (int, float)) else None

    def _case_libre(self, row, ci, dr, dc):
        """Première case modifiable et vide en partant de (row, ci), vers le bas ou la droite."""
        while 0 <= row < self.rowCount() and 0 <= ci < len(self.cols):
            l = self._ligne_de(row)
            if l is None:
                return None              # total ou titre de mois : on ne passe pas au mois suivant
            if not self.isRowHidden(row) and self.cols[ci] in self.editables \
                    and l["c"].get(self.cols[ci], {}).get("v") in (None, ""):
                return row, ci
            row, ci = row + dr, ci + dc
        return None

    def operation(self, op):
        """+ − × ÷ comme TABLEUR : le résultat s'écrit dans la première case libre
        sous chaque colonne choisie (ou à droite d'une ligne). Sur une case vide
        seule, « + » additionne les nombres au-dessus. Résultat fixe : l'agenda
        n'a pas de formules (refaire le calcul si les nombres changent)."""
        plages = self.selectedRanges()
        if not plages:
            return None

        def calcul(vals):
            if op == "+":
                return sum(vals)
            res = vals[0]
            for v in vals[1:]:
                if op == "-":
                    res -= v
                elif op == "*":
                    res *= v
                elif v:
                    res /= v
                else:
                    return None
            return res

        p = plages[0]
        r1, c1, r2, c2 = p.topRow(), p.leftColumn(), p.bottomRow(), p.rightColumn()
        ecritures, sans_place = [], []
        if (r1, c1) == (r2, c2):
            if self._nombre(r1, c1) is not None or self._ligne_de(r1) is None:
                return _T('Choisissez plusieurs cases, ou une case vide sous des nombres')
            vals, r = [], r1 - 1
            while r >= 0 and self._nombre(r, c1) is not None:
                vals.insert(0, self._nombre(r, c1))
                r -= 1
            if vals:
                ecritures.append((r1, c1, calcul(vals)))
        elif r1 == r2:
            vals = [self._nombre(r1, c) for c in range(c1, c2 + 1) if self._nombre(r1, c) is not None]
            dest = self._case_libre(r1, c2 + 1, 0, 1)
            if vals:
                (ecritures if dest else sans_place).append((*(dest or (None, None)), calcul(vals)))
        else:
            for c in range(c1, c2 + 1):
                vals = [self._nombre(r, c) for r in range(r1, r2 + 1)
                        if not self.isRowHidden(r) and self._nombre(r, c) is not None]
                dest = self._case_libre(r2 + 1, c, 1, 0)
                if vals:
                    (ecritures if dest else sans_place).append((*(dest or (None, c)), calcul(vals)))
        ecritures = [e for e in ecritures if e[2] is not None]
        sans_place = [e for e in sans_place if e[2] is not None]
        if not ecritures:
            if sans_place:           # pas de case libre dessous : le résultat est seulement montré
                return _T('Résultat : ') + "   ".join(
                    (f"{self.entete(self.cols[c])} " if c is not None and len(sans_place) > 1 else "")
                    + fmt_nombre(round(v, 4)) for _r, c, v in sans_place) + _T('  (pas de case libre dessous)')
            return _T('Aucun nombre à calculer dans la sélection')
        self._memoriser([self._ligne_de(r) for r, _c, _v in ecritures])
        for r, c, v in ecritures:
            v = round(v, 4)
            self._ligne_de(r)["c"].setdefault(self.cols[c], {})["v"] = int(v) if float(v).is_integer() else v
        self.base.enregistrer()
        self.recharger()
        r, c, v = ecritures[-1]
        self.setCurrentCell(r, c)
        self.modifie.emit()
        return _TF('Résultat : {0}', (fmt_nombre(v)))

    def egal_depuis(self, cibles, row, ci):
        """« = » : chaque case visée reçoit la valeur de la case cliquée (copie fixe)."""
        l_src = self._ligne_de(row)
        if l_src is None:
            return
        src = l_src["c"].get(self.cols[ci], {}).get("v")
        cases = []
        for (r, c) in cibles:
            l = self._ligne_de(r)
            if l is not None and self.cols[c] in self.editables and (r, c) != (row, ci):
                cases.append((l, self.cols[c]))
        if not cases:
            return
        self._memoriser([l for l, _c in cases])
        for l, col in cases:
            cd = l["c"].setdefault(col, {})
            if src in (None, ""):
                cd.pop("v", None)
            else:
                cd["v"] = src
        self.base.enregistrer()
        self.recharger()
        self.modifie.emit()

    def lien(self):
        from PySide6.QtWidgets import QInputDialog
        cd, l, col = self.case_courante()
        if l is None or col not in self.editables:
            return
        adresse, ok = QInputDialog.getText(self, _T('LIEN'), _T('Adresse du lien (vide = supprimer) :'),
                                           text=cd.get("lien", ""))
        if not ok:
            return
        adresse = adresse.strip()
        if adresse and "://" not in adresse and not adresse.lower().startswith("mailto:"):
            adresse = ("mailto:" + adresse) if "@" in adresse else ("https://" + adresse)
        self._memoriser([l])
        cd = l["c"].setdefault(col, {})
        if adresse:
            cd["lien"] = adresse
            if cd.get("v") in (None, ""):
                cd["v"] = adresse
        else:
            cd.pop("lien", None)
        self.base.enregistrer()
        self.recharger()
        self.modifie.emit()

    def mousePressEvent(self, e):
        """Ctrl+clic sur une case à lien : l'ouvre (comme TABLEUR et Excel)."""
        if e.modifiers() & Qt.KeyboardModifier.ControlModifier:
            it = self.itemAt(e.position().toPoint())
            if it is not None and it.data(ROLE_LIEN):
                from PySide6.QtGui import QDesktopServices
                from PySide6.QtCore import QUrl
                QDesktopServices.openUrl(QUrl(it.data(ROLE_LIEN)))
                return
        super().mousePressEvent(e)

    def cacher(self, valeur):
        """CACHE : recouvre (couleur ou flou) ; déjà cachées ainsi → découvertes."""
        cases = self._cases_format()
        if cases and all(cd.get("cache") == valeur for cd, _l in cases):
            valeur = None
        self.modifier_cases(lambda cd: cd.__setitem__("cache", valeur) if valeur else cd.pop("cache", None))

    # ── FUSIONNER, − CELLULE, TRI ──
    GROUPES = ("DEFGHI", "JKLMNO")      # zone texte et zone compteurs

    def fusionner(self):
        """Fusionne les cases choisies d'une même ligne (ou les sépare)."""
        plages = self.selectedRanges()
        if not plages:
            return None
        p = plages[0]
        r, c1, c2 = p.topRow(), p.leftColumn(), p.rightColumn()
        l = self._ligne_de(r)
        cd = l["c"].get(self.cols[c1], {}) if l is not None else {}
        if l is not None and cd.get("fus"):
            self._memoriser([l])
            l["c"][self.cols[c1]].pop("fus", None)
        else:
            if p.bottomRow() != r or c2 == c1:
                return _T("Fusion : choisissez plusieurs cases d'une même ligne")
            if l is None or not all(self.cols[c] in self.editables for c in range(c1, c2 + 1)):
                return _T('Fusion : seulement entre les colonnes heure … KM')
            self._memoriser([l])
            l["c"].setdefault(self.cols[c1], {})["fus"] = c2 - c1 + 1
        self.base.enregistrer()
        self.recharger()
        self.modifie.emit()
        return None

    def supprimer_cellules(self, vers):
        """− CELLULE : « gauche » décale le reste de la ligne (dans sa zone, texte
        ou compteurs) ; « haut » remonte les lignes suivantes du même jour."""
        plages = self.selectedRanges()
        if not plages:
            return
        p = plages[0]
        r1, c1, r2, c2 = p.topRow(), p.leftColumn(), p.bottomRow(), p.rightColumn()
        lignes = [self._ligne_de(r) for r in range(r1, r2 + 1) if self._ligne_de(r) is not None]
        cols = [self.cols[c] for c in range(c1, c2 + 1) if self.cols[c] in self.editables]
        if not lignes or not cols:
            return
        if vers == "gauche":
            self._memoriser(lignes)
            for l in lignes:
                for g in self.GROUPES:
                    pris = [c for c in cols if c in g]
                    if not pris:
                        continue
                    debut = g.index(pris[0])
                    reste = [c for c in g[debut:] if c not in pris]
                    contenus = [l["c"].get(c, {}) for c in reste]
                    for i, c in enumerate(g[debut:]):
                        if i < len(contenus):
                            l["c"][c] = copy.deepcopy(contenus[i])
                        else:
                            l["c"].pop(c, None)
        else:
            jours = sorted({l["date"] for l in lignes})
            tous = [x for d in jours for x in self.base.lignes_jour(d)]
            self._memoriser(tous)
            ids = {l["id"] for l in lignes}
            for d in jours:
                du_jour = self.base.lignes_jour(d)
                for c in cols:
                    garde = [copy.deepcopy(x["c"].get(c, {})) for x in du_jour if x["id"] not in ids]
                    for i, x in enumerate(du_jour):
                        if i < len(garde):
                            x["c"][c] = garde[i]
                        else:
                            x["c"].pop(c, None)
        self.base.enregistrer()
        self.recharger()
        self.modifie.emit()

    def trier(self, decroissant):
        """TRI : range les lignes choisies de chaque jour selon la colonne de la
        case courante (A → Z ou Z → A). Les jours ne bougent pas : seul le
        contenu (heure … KM) change de ligne à l'intérieur d'un même jour."""
        lignes = self.lignes_choisies()
        ci = self.currentColumn()
        if len(lignes) < 2 or ci < 0:
            return _T("Tri : choisissez plusieurs lignes d'un même jour")
        col = self.cols[ci] if self.cols[ci] in self.editables else "E"
        par_jour = {}
        for l in lignes:
            par_jour.setdefault(l["date"], []).append(l)
        groupes = [g for g in par_jour.values() if len(g) > 1]
        if not groupes:
            return _T('Tri : les lignes choisies sont toutes de jours différents')
        self._memoriser(lignes)

        def cle(contenu):
            v = contenu.get(col, {}).get("v")
            if v in (None, ""):
                return (2, "")
            n = lire_nombre(str(v)) if not isinstance(v, (int, float)) else v
            return (0, n) if isinstance(n, (int, float)) else (1, str(v).lower())

        for g in groupes:
            contenus = [{c: copy.deepcopy(l["c"][c]) for c in self.editables if c in l["c"]} for l in g]
            vides = [x for x in contenus if cle(x)[0] == 2]
            pleins = sorted((x for x in contenus if cle(x)[0] != 2), key=cle, reverse=decroissant)
            for l, contenu in zip(g, pleins + vides):
                for c in self.editables:
                    l["c"].pop(c, None)
                l["c"].update(contenu)
        self.base.enregistrer()
        self.recharger()
        self.modifie.emit()
        return None

    def resume_selection(self):
        """Nb / Somme / Moyenne des cases choisies, comme la barre du bas de TABLEUR."""
        valeurs, nb = [], 0
        for it in self.selectedItems():
            if it.text():
                nb += 1
                v = lire_nombre(it.text())
                if isinstance(v, (int, float)):
                    valeurs.append(v)
        if nb < 2:
            return ""
        texte = _TF('Nb : {0}', (nb))
        if valeurs:
            s = sum(valeurs)
            texte += _TF('   Somme : {0}   Moyenne : {1}', (fmt_nombre(s)), (fmt_nombre(round(s / len(valeurs), 2))))
        return texte

    def colorer_texte(self, fg):
        """Nuancier TEXTE : couleur des lettres des cases choisies (None = noir)."""
        self.modifier_cases(lambda cd: cd.__setitem__("fg", fg) if fg and fg.upper() != "#000000"
                            else cd.pop("fg", None))

    def recharger(self):
        """Après une couleur ou un effacement : même défilement, même sélection."""
        row, col = self.currentRow(), self.currentColumn()
        plages = self.selectedRanges()
        defil = self.verticalScrollBar().value()
        nb = self.rowCount()
        l = self._ligne_de(row)
        self.afficher(self.an, self.mois, ligne_id=l["id"] if l else None)
        if self.rowCount() == nb:
            from PySide6.QtWidgets import QTableWidgetSelectionRange
            self._chargement = True
            if col >= 0:
                self.setCurrentCell(row, col)
            self.clearSelection()
            for p in plages:
                self.setRangeSelected(QTableWidgetSelectionRange(p.topRow(), p.leftColumn(),
                                                                 p.bottomRow(), p.rightColumn()), True)
            self.verticalScrollBar().setValue(defil)
            self._chargement = False
        elif l is not None and col >= 0:
            self.setCurrentCell(self.currentRow(), col)

    def _menu(self, pos):
        it = self.itemAt(pos)
        l = self._ligne_de(it.row()) if it else None
        m = QMenu(self)
        m.setStyleSheet("QMenu{background:#2a2a2a;color:white;border:1px solid #5a5a5a;"
                        "font-family:Verdana;font-size:11px;}"
                        "QMenu::item{padding:6px 20px;}QMenu::item:selected{background:#A52A2A;}"
                        "QMenu::item:disabled{color:#777;}")
        if l is not None:
            self._menu_evenements(m, l, it.column())
            d = date.fromisoformat(l["date"])
            a_ajout = m.addAction(_TF('Ajouter une ligne sous le {0} {1}', (JOURS[d.weekday()]), (d.day)))
            a_ajout.triggered.connect(lambda: self._ajouter_ligne(l["date"]))
            if l.get("jour"):
                a_sup = m.addAction(_T('Vider la ligne du jour (couleurs gardées)'))
            else:
                a_sup = m.addAction(_T('Supprimer cette ligne'))
            a_sup.triggered.connect(lambda: self._supprimer_ligne(l))
            m.addSeparator()
            a_eff = m.addAction(_T('Effacer le texte des cases choisies (Suppr)'))
            a_eff.triggered.connect(self.effacer_selection)
            sous = m.addMenu(_T('Couleur des cases choisies'))
            sous.setStyleSheet(m.styleSheet())
            info = self.base.annee(self.an)
            vus = set()
            entrees = list(self.base.donnees.get("palette", []))
            for bg, nom in ((info.get("couleur_vide"), _T('vide (fond du jour)')),
                            (info.get("couleur_jour"), _T('couleur des jours'))):
                if bg:
                    entrees.append({"bg": bg, "nom": nom})
            for e in entrees:
                if not e.get("bg") or e["bg"] in vus:
                    continue
                vus.add(e["bg"])
                pm = QPixmap(16, 16)
                pm.fill(QColor(e["bg"]))
                a = sous.addAction(QIcon(pm), e.get("nom") or e["bg"])
                a.triggered.connect(lambda _=False, c=e["bg"]: self.colorer_selection(c))
            sous.addSeparator()
            a_sans = sous.addAction(_pastille(None), _T('Sans couleur'))      # [SANS-COULEUR]
            a_sans.triggered.connect(lambda: self.colorer_selection(None))
            a_autre = sous.addAction(_T('Autre couleur…'))
            a_autre.triggered.connect(self._autre_couleur)
            m.addSeparator()
        a_ann = m.addAction(_T('Annuler la dernière modification (Ctrl+Z)'))
        a_ann.setEnabled(bool(self.base.pile))
        a_ann.triggered.connect(lambda: self.window().annuler())
        m.exec(self.viewport().mapToGlobal(pos))

    def _menu_evenements(self, m, l, ci):
        """[AGENDA-MENU-TABLEUR] 10/12 (demandé) : le clic droit sur une ligne du
        tableur propose, comme dans l'agenda, Modifier / Supprimer l'évènement
        (et la série) ; sur une ligne sans évènement, Nouvel évènement ce jour-là.
        L'évènement est celui de la moitié cliquée (D-F matin, G-I après-midi) ;
        ailleurs (ou après-midi coloré par un « 8-18 »), tous ceux de la ligne."""
        f = self.window()
        if not hasattr(f, "modifier_evenement"):
            return
        evs = [e for e in evenements_jour(self.base, l["date"], filtrer=False) if e["ligne"] == l["id"]]
        col = self.cols[ci] if 0 <= ci < len(self.cols) else ""
        demi = "M" if col in DEMIS_COLS["M"] else "A" if col in DEMIS_COLS["A"] else None
        ceux = [e for e in evs if demi and e["demi"] in (demi, "J")] or evs
        # [AGENDA-CREER-DEPUIS-CASES] 11/12 (demandé) : « Créer un évènement » toujours
        # proposé. Si la moitié cliquée (ou choisie) a été tapée à la main (heure
        # « 9-12 », le tiret sépare début et fin, titre, lieu) sans couleur de
        # catégorie, la fenêtre reprend ces cases et l'évènement les remplace.
        brouillon = self._brouillon_cases(l, demi)
        if brouillon:
            a = m.addAction(_T('Créer un évènement avec ces cases…'))
            a.triggered.connect(lambda: f.nouvel_evenement(l["date"], ancien=brouillon))
        a = m.addAction(_T('Créer un nouvel évènement ce jour-là…'))
        a.triggered.connect(lambda: f.nouvel_evenement(l["date"]))
        if not ceux:
            m.addSeparator()
            return
        for ev in ceux:
            nom = _TF(' « {0} »', (ev['titre'] or ev['lieu'])) if len(ceux) > 1 else ""
            a = m.addAction(_TF('Modifier{0}', (nom)))        # 12/12 (demandé)
            a.triggered.connect(lambda _=False, e=ev: f.modifier_evenement(e))
            a = m.addAction(_TF('Supprimer{0}', (nom)))
            a.triggered.connect(lambda _=False, e=ev: f.supprimer_evenement(e))
            if ev.get("serie"):
                a = m.addAction(_TF('Supprimer toute la série{0}…', (nom)))
                a.triggered.connect(lambda _=False, e=ev: f.supprimer_serie(e))
        m.addSeparator()

    def _brouillon_cases(self, l, demi):
        """[AGENDA-CREER-DEPUIS-CASES] cases D-E-F (matin) ou G-H-I (après-midi)
        tapées à la main → évènement « brouillon » pour la fenêtre ; None si la
        moitié est vide ou déjà un évènement avec sa couleur de catégorie."""
        if demi is None:
            # clic hors D-I : la moitié des cases choisies sur cette ligne
            for it in self.selectedItems():
                col = self.cols[it.column()]
                if self._ligne_de(it.row()) is l and col in DEMIS_COLS["M"] + DEMIS_COLS["A"]:
                    demi = "M" if col in DEMIS_COLS["M"] else "A"
                    break
        if demi is None:
            return None
        c = l["c"]
        ch, ct, cl = DEMIS_COLS[demi]
        h, t, lieu = _txt(c, ch), _txt(c, ct), _txt(c, cl)
        if not (h or t or lieu):
            return None
        info = self.base.annee(int(l["date"][:4]))
        neutres = {(x or "").upper() for x in ("", "#FFFFFF", VERT_NEUTRE, info.get("couleur_vide"),
                                               info.get("couleur_jour"), self.base.couleur_repos())}
        fonds = {(c.get(col, {}).get("bg") or "").upper() for col in (ct, cl)}
        if not fonds <= neutres:
            return None                    # déjà coloré : c'est « Modifier l'évènement »
        deb, fin = lire_heures(h)
        infos = (l.get("ev") or {}).get(demi, {})
        return {"brouillon": True, "date": l["date"], "demi": demi, "heure": h, "deb": deb, "fin": fin,
                "titre": t or lieu, "lieu": lieu if t else "", "bg": "", "ligne": l["id"],
                "jour": bool(l.get("jour")), "fg_case": None,
                "gras": bool(c.get(ct if t else cl, {}).get("b", 1)),
                "desc": infos.get("desc", ""), "taille": infos.get("taille"),
                "calculs": {col: _nombre_demi(l, demi, col) or None for col, _ in COMPTEURS}}

    def _autre_couleur(self):
        c = QColorDialog.getColor(QColor("#FFFFFF"), self, _T('Couleur des cases'))
        if c.isValid():
            self.colorer_selection(c.name().upper())

    def _ajouter_ligne(self, d_iso):
        self.base.memoriser(int(d_iso[:4]), int(d_iso[5:7]))
        n = self.base.inserer_apres_jour(d_iso)
        self.base.enregistrer()
        self.afficher(self.an, self.mois, ligne_id=n["id"])
        self.modifie.emit()

    def _supprimer_ligne(self, l):
        self._memoriser([l])
        self.base.supprimer(l)
        self.base.enregistrer()
        self.afficher(self.an, self.mois, d_iso=l["date"])
        self.modifie.emit()


# ───────────────────────────── vues dessinées ─────────────────────────────

def _police(px=11, gras=False):
    f = QFont("Verdana")
    f.setPixelSize(px)
    f.setBold(gras)
    return f


def _ecrire_libelle_repos(p, base, rect, px=12):
    """[AGENDA-LIBELLE-REPOS] le libellé des repos hebdomadaires, centré dans la
    demi-journée de repos (dessiné avant les évènements, qui passent dessus).
    Renvoie le rectangle du texte écrit (None si rien) : voir [AGENDA-TRAIT-HEURE]."""
    t = base.libelle_repos()
    if not t or rect.width() < 20 or rect.height() < 10:
        return None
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
    """Clic = fiche à droite ; double-clic = TABLEUR sur ce jour / cette ligne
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
            a_tab = None if TABLEUR_MASQUE else m.addAction(_T('Ouvrir dans TABLEUR'))   # [MODE-AGENDA]
            choix = m.exec(e.globalPos())
            if choix is None:
                return
            if choix is a_new:
                self.nouveau.emit(d_iso, mn)
            elif choix is a_tab:
                self.aller.emit(d_iso, None)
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
        a_tab = None if TABLEUR_MASQUE else m.addAction(_T('Ouvrir dans TABLEUR'))   # [MODE-AGENDA]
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
        elif choix is a_tab:
            self.aller.emit(ev["date"], ev["ligne"])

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
        return ([e for e in rep if e["demi"] != "A"] + evenements_jour(self.base, d_iso)
                + [e for e in rep if e["demi"] == "A"])


class VueSemaine(_VueDessinee):
    # [AGENDA-SEMAINE-24H] 12/12 (demandé) : 0 h à 24 h (avant : 7 h à 21 h, 44 px
    # par heure) ; les heures s'étirent pour remplir la hauteur, comme en JOUR
    H0, H1, PX, TETE, LIGNE_TJ = 0, 24, 20, 30, 23
    TAILLE_PUCE = 13      # [AGENDA-TAILLE-TEXTE] 10/12 (demandé) : plus gros en jour/semaine
    NB = 7                # nombre de jours affichés côte à côte
    barre = None          # ascenseur de la zone qui contient la vue

    def _px(self):
        """Hauteur d'une heure, en pixels : remplit la hauteur (PX au moins, sinon ascenseur)."""
        reste = self.height() - self.TETE - getattr(self, "hauteur_tj", 0) - 40
        return max(self.PX, reste / (self.H1 - self.H0))

    def _peut_defiler(self, sens):
        b = self.barre
        if b is None or b.maximum() <= 0:
            return False
        return b.value() > b.minimum() if sens < 0 else b.value() < b.maximum()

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
        mn = self.H0 * 60 + int((y - y0) / px * 60) // 30 * 30
        if mn >= self.H1 * 60:
            return None, None          # sous la grille : compteurs
        return d_iso, mn

    def afficher(self, lundi):
        self.lundi = lundi
        self.jours = [(lundi + timedelta(i)).isoformat() for i in range(self.NB)]
        self.evs = {d: evenements_jour(self.base, d) for d in self.jours}
        # [AGENDA-AFFICHAGE-JOURNEE] 12/12 : heures du réglage (toute la journée ou
        # de début à fin) ; un rendez-vous hors de ces heures monte dans « journée »
        self.H0, self.H1 = self.base.heures_affichees()

        def hors_heures(e):
            if e["deb"] is None:
                return False
            fin = e["fin"] if e["fin"] is not None else e["deb"] + 60
            return fin <= self.H0 * 60 or e["deb"] >= self.H1 * 60
        # [AGENDA-EVENEMENT-JOURNEE] les évènements cochés vont en haut, même avec une heure
        self.tj = {d: [e for e in self.evs[d] if e.get("evenement") or hors_heures(e)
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
        self.setMinimumHeight(int(self.TETE + self.hauteur_tj + (self.H1 - self.H0) * self.PX + 40))
        self.update()

    def paintEvent(self, _e):
        if not hasattr(self, "jours"):
            return
        self._zones = []
        self._puces = []
        self._textes = []           # [AGENDA-TRAIT-HEURE]
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, False)
        w = self.width()
        gx = 76
        px = self._px()
        cw = (w - gx) / self.NB
        p.fillRect(self.rect(), QColor("#1e1e1e"))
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
        p.fillRect(QRectF(0, 0, w, self.TETE), QColor("#1a1a1a"))
        for i, d in enumerate(self.jours if self.TETE else []):   # JOUR : pas d'en-tête
            dd = date.fromisoformat(d)
            r = QRectF(gx + i * cw, 0, cw, self.TETE)
            if d == auj:
                if coul_auj:                    # [SANS-COULEUR]
                    p.fillRect(r, QColor(coul_auj))
                if d == self.sel_date:          # jour choisi : trait blé sous le nom
                    p.fillRect(QRectF(r.left() + ep, r.bottom() - 4, cw - 2 * ep, 4), QColor(BLE))
            elif d == self.sel_date:
                p.fillRect(r, QColor("#3a3226"))
            p.setPen(QColor(couleur_texte_auto(coul_auj or "#1a1a1a") if d == auj else "#FFFFFF"))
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
        for h in range(self.H0, self.H1 + 1):
            yy = y0 + (h - self.H0) * px
            p.setPen(QColor("#333"))
            p.drawLine(int(gx), int(yy), int(w), int(yy))
            if fond:          # [AGENDA-JOUR-ACTUEL] traits des heures visibles sur le fond choisi
                p.setPen(QColor("#888888" if couleur_texte_auto(fond) == "#000000" else "#7A6A45"))
                p.drawLine(int(gx + ia * cw), int(yy), int(gx + (ia + 1) * cw), int(yy))
            if h < self.H1:
                p.setPen(QColor("#FFFFFF"))   # 13/12 (demandé) : heures en blanc
                # [AGENDA-HEURE-SUR-TRAIT] 10/12 (demandé) : « 13 h » centré sur son
                # trait (avant : écrit dessous, un bloc fini à 13 h semblait s'arrêter
                # vers 12 h 45) ; la première heure reste sous son trait
                haut_txt = yy if h == self.H0 else yy - 8
                p.drawText(QRectF(0, haut_txt, gx - 6, 16), _flag(Qt.AlignmentFlag.AlignRight)
                           | _flag(Qt.AlignmentFlag.AlignVCenter), f"{h} h")
        # [AGENDA-REPOS] matin = jusqu'à 13 h, après-midi = après
        repos = QColor(self.base.couleur_repos())      # [AGENDA-COULEUR-EXACTE] opaque
        # [AGENDA-RDV-SUR-REPOS] 20/12 (demandé) : un rendez-vous pendant le repos est
        # dessiné PAR-DESSUS, sur toute la largeur ; le repos reste visible avant et
        # après (du 10/12 au 20/12, il se mettait à côté).
        for i in range(self.NB + 1):
            p.setPen(QColor("#333"))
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
        # blocs
        for i, d in enumerate(self.jours):
            blocs = []
            # [AGENDA-RDV-SUR-REPOS] repos à part : peints d'abord, hors des colonnes
            rm, ra = self.base.repos_du_jour(d)
            if self.repos_entier.get(d):          # [AGENDA-REPOS-EN-JOURNEE] déjà en haut
                rm = ra = False
            # [AGENDA-AFFICHAGE-JOURNEE] bornés aux heures affichées (ex. 14 h à 20 h :
            # pas de bloc du matin)
            m0, m1 = self.H0 * 60, self.H1 * 60
            if rm and ra:                         # [AGENDA-REPOS-CASE-ENTIERE] un seul bloc, un libellé
                blocs.append([m0, m1, None, False, 0])
                rm = ra = False
            if rm and m0 < min(13 * 60, m1):
                blocs.append([m0, min(13 * 60, m1), None, False, 0])
            if ra and max(13 * 60, m0) < m1:
                blocs.append([max(13 * 60, m0), m1, None, False, 0])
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
            n = max(1, len(fins))
            mg = marges[d]             # [AGENDA-JOUR-ACTUEL]
            rects = {}                 # id(bloc) → rectangle de la puce

            def haut_bas(a, b):        # haut et hauteur d'un rendez-vous, en pixels
                t = y0 + (max(a, self.H0 * 60) - self.H0 * 60) / 60 * px
                return t, max(18, (min(b, self.H1 * 60) - max(a, self.H0 * 60)) / 60 * px - 2)

            def place_titre(bl, r):    # [AGENDA-TITRE-DESSOUS]
                caches = [haut_bas(o[0], o[1]) for o in dedans if parent[id(o)] is bl]
                return self._place_titre(r, bl[2], [(t, t + h + 2) for t, h in caches]) if caches else None
            for a, b, _ev, _est, _k in les_repos:      # demi-journées de repos
                yr0 = y0 + (a - self.H0 * 60) / 60 * px
                yr1 = y0 + (b - self.H0 * 60) / 60 * px
                # [AGENDA-JOURNEE-SANS-REPOS] sous le trait gris, sans le couvrir
                yr0 = max(yr0, y0 + 1)
                rr = QRectF(gx + i * cw + 1, yr0, cw - 1, yr1 - yr0)
                p.fillRect(rr, repos)
                # [AGENDA-RDV-SUR-REPOS] le libellé va dans la plus grande place
                # laissée libre par les rendez-vous ; pas écrit s'il n'y en a pas
                libre, bas = (yr0, yr0), yr0
                for t, h in sorted(haut_bas(o[0], o[1]) for o in blocs) + [(yr1, 0)]:
                    if min(t, yr1) - bas > libre[1] - libre[0]:
                        libre = (bas, min(t, yr1))
                    bas = max(bas, t + h + 2)
                place = None
                if libre[1] - libre[0] >= 14:
                    place = _ecrire_libelle_repos(
                        p, self.base, QRectF(rr.left(), libre[0], rr.width(), libre[1] - libre[0]), TAILLE_REPOS)
                self._noter_textes(rr, [place] if place is not None else [])
                # [AGENDA-REPOS-COMME-EVENEMENT] cliquable : clic droit, double-clic, Suppr
                demi_r = ("J" if a <= m0 and b >= m1 and all(self.base.repos_du_jour(d))
                          else "M" if a < 13 * 60 else "A")
                ev_r = next((e for e in evenements_repos(self.base, d) if e["demi"] == demi_r), None)
                if ev_r is not None:
                    self._puces.append((rr, None, ev_r))
                    self._zones.append((rr, d, None, _TF('{0}\n(double-clic : modifier)', (ev_r['titre']))))
            for bl_ in blocs:
                a, b, ev, estompe, k = bl_
                top, haut = haut_bas(a, b)
                x = gx + i * cw + mg + k * (cw - 2 * mg) / n
                r = QRectF(x, top + 1, (cw - 2 * mg) / n - 2, haut)
                rects[id(bl_)] = r
                if any(a < o[1] and b > o[0] for o in les_repos):
                    # liseré sombre : le rendez-vous se détache du repos
                    p.fillRect(r.adjusted(-1, -1, 1, 1), QColor("#1e1e1e"))
                self._puce(p, r, ev, d, estompe, place=place_titre(bl_, r))
            # [AGENDA-RDV-DANS-PLAGE] les plus longs d'abord : une plage dans une plage
            # est placée avant les rendez-vous qu'elle contient
            dedans.sort(key=lambda bl: (-(bl[1] - bl[0]), bl[0]))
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
                    # liseré sombre : le rendez-vous se détache de la plage, même couleur ou pas
                    p.fillRect(r.adjusted(-1, -1, 1, 1), QColor("#1e1e1e"))
                    self._puce(p, r, ev, d, estompe, place=place_titre(o, r))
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
        p.setPen(QColor("#FFFFFF"))
        p.setFont(_police(12, True))
        larg = p.fontMetrics().horizontalAdvance(_T('COMPTEURS'))
        p.drawText(QRectF(4, yc, larg + 2, 30), _flag(Qt.AlignmentFlag.AlignLeft), _T('COMPTEURS'))
        reglages = {e["col"]: e for e in compteurs_de(self.base.donnees)}     # [AGENDA-KM-SANS-VIRGULE]
        for i, d in enumerate(self.jours):
            s = self.base.sommes(d)
            t = " · ".join(f"{titre_colonne(self.base.donnees, c)} {avec_euro(fmt_compteur(s[c], reglages.get(c, {})), reglages.get(c, {}))}"
                           for c, n in COMPTEURS if s[c])
            # 11/12 (demandé) : les comptes en blanc gras ; « — » reste discret
            p.setPen(QColor("#FFFFFF" if t else "#555555"))
            if fond and i == ia:                  # [AGENDA-JOUR-ACTUEL]
                p.setPen(QColor(couleur_texte_auto(fond)))
            p.setFont(_police(11, bool(t)))
            x_txt = max(gx + i * cw + marges[d] + 2, 4 + larg + 10)
            p.drawText(QRectF(x_txt, yc, gx + (i + 1) * cw - marges[d] - 2 - x_txt, 30), _flag(Qt.AlignmentFlag.AlignLeft)
                       | _flag(Qt.TextFlag.TextWordWrap), t or "—")
        p.end()


class VueJour(VueSemaine):
    """[AGENDA-JOUR] 09/12 (demandé) : un seul jour, de 0 h à 24 h. Les heures
    s'étirent pour remplir la hauteur (20 px au moins, sinon ascenseur) ;
    ◀ ▶ et roulette = jour d'avant / d'après, comme les autres vues."""
    NB = 1        # H0, H1, PX et _px : ceux de VueSemaine (0 h à 24 h, étirées)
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
        p.fillRect(self.rect(), QColor("#1e1e1e"))
        tete = 26
        cw, ch = w / 7, (h - tete) / self.nb_lignes
        p.fillRect(QRectF(0, 0, w, tete), QColor("#1a1a1a"))
        p.setFont(_police(12, True))
        p.setPen(QColor("#FFFFFF"))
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
            p.fillRect(r, QColor("#191919" if hors else "#1e1e1e"))
            if hors:                                     # [AGENDA-MOIS-STRICT] case vide
                p.setPen(QColor("#333"))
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
                p.setPen(QColor(couleur_texte_auto(coul_auj or fond or "#1e1e1e")))
            elif rm:
                p.setPen(QColor(couleur_texte_auto(self.base.couleur_repos())))
            else:
                p.setPen(QColor("#555555" if hors else "#FFFFFF"))
            p.drawText(QRectF(x + e, y + e, 26, 17), _flag(Qt.AlignmentFlag.AlignCenter), str(d.day))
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


class _AncienMiniCalendrier(QWidget):
    """Ancien mini-calendrier dessiné à la main (gardé pour revenir en arrière)."""
    choisi = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedHeight(176)
        self.an, self.mois, self.cur = date.today().year, date.today().month, date.today()
        self._zones = []

    def afficher(self, cur):
        self.cur = cur
        self.an, self.mois = cur.year, cur.month
        self.update()

    def paintEvent(self, _e):
        self._zones = []
        self._puces = []
        p = QPainter(self)
        w = self.width()
        cw = w / 7
        p.setFont(_police(11, True))
        p.setPen(QColor(OR))
        p.drawText(QRectF(0, 0, w, 20), _flag(Qt.AlignmentFlag.AlignCenter), f"{MOIS[self.mois - 1]} {self.an}")
        p.setPen(QColor("#999"))
        p.setFont(_police(11))
        for i, j in enumerate(_T('LMMJVSD')):
            p.drawText(QRectF(i * cw, 20, cw, 18), _flag(Qt.AlignmentFlag.AlignCenter), j)
        premier = date(self.an, self.mois, 1)
        d = premier - timedelta(days=premier.weekday())
        auj = date.today()
        for k in range(42):
            r = QRectF((k % 7) * cw, 40 + (k // 7) * 22, cw, 22)
            if d == auj:
                p.fillRect(r.adjusted(1, 1, -1, -1), QColor(OR))
                p.setPen(QColor("#000000"))
                p.setFont(_police(11, True))
            else:
                p.setPen(QColor("#555555" if d.month != self.mois else "#FFFFFF"))
                p.setFont(_police(11))
            if d == self.cur:
                p.save()
                p.setPen(QPen(QColor(BLE), 2))
                p.drawRect(r.adjusted(1, 1, -1, -1))
                p.restore()
            p.drawText(r, _flag(Qt.AlignmentFlag.AlignCenter), str(d.day))
            self._zones.append((r, d.isoformat()))
            d += timedelta(days=1)
        p.end()

    def mousePressEvent(self, e):
        for r, di in self._zones:
            if r.contains(e.position()):
                self.choisi.emit(di)
                return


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


class BoutonCouleur(QWidget):
    """FOND / TEXTE comme dans Excel : le bouton applique la dernière couleur
    (soulignée sous le mot), la flèche ouvre la palette."""
    choisi = Signal(object)

    def __init__(self, libelle, couleur, libelle_aucune, bulle, style_bouton):
        super().__init__()
        from PySide6.QtWidgets import QWidgetAction
        from PySide6.QtCore import QPoint
        self.couleur = couleur
        self.style_bouton = style_bouton
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(1)
        self.principal = QPushButton(libelle)
        self.principal.setToolTip(bulle)
        self.principal.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.principal.setCursor(Qt.CursorShape.PointingHandCursor)
        self.principal.clicked.connect(lambda: self.choisi.emit(self.couleur))
        self.fleche = QPushButton("▾")
        self.fleche.setToolTip(_T('Choisir la couleur'))
        self.fleche.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.fleche.setCursor(Qt.CursorShape.PointingHandCursor)
        self.fleche.setStyleSheet(style_bouton.replace("padding: 5px 12px", "padding: 5px 5px"))
        lay.addWidget(self.principal)
        lay.addWidget(self.fleche)
        self.menu = QMenu(self)
        palette = PanneauPalette(libelle_aucune, style_bouton)
        action = QWidgetAction(self.menu)
        action.setDefaultWidget(palette)
        self.menu.addAction(action)
        palette.choisi.connect(self._choix)
        self.fleche.clicked.connect(lambda: self.menu.exec(self.principal.mapToGlobal(
            QPoint(0, self.principal.height()))))
        self._maj()

    def _choix(self, couleur):
        self.menu.close()
        self.couleur = couleur
        self._maj()
        self.choisi.emit(couleur)

    def _maj(self):
        c = self.couleur or "white"
        self.principal.setStyleSheet(self.style_bouton
                                     + f"QPushButton {{ border-bottom: 5px solid {c}; }}")


class BoutonCache(BoutonCouleur):
    """CACHE de TABLEUR : recouvre les cases d'une couleur, ou les floute
    (FLOU TOTAL : toute la case ; FLOU TEXTE : les lettres seulement)."""

    def __init__(self, style_bouton):
        super().__init__(_T('CACHE'), "#000000", [(SANS_COULEUR, None), (FLOU_TOTAL, FLOU_TOTAL),
                                              (FLOU_TEXTE, FLOU_TEXTE)],
                         _T("Cacher le contenu des cases sélectionnées :\nles recouvrir d'une couleur, ou les flouter\nFlèche ▾ : couleur, FLOU TOTAL ou FLOU TEXTE\nSur des cases déjà cachées ainsi : les découvrir\n(le contenu reste visible dans la barre de formule)"



), style_bouton)
        self.fleche.setToolTip(_T('Choisir la couleur du cache, FLOU TOTAL ou FLOU TEXTE\nSANS COULEUR : découvrir les cases'
))

    def _choix(self, couleur):
        if couleur is None:          # [SANS-COULEUR] découvre ; le bouton garde sa couleur
            self.menu.close()
            self.choisi.emit(None)
            return
        super()._choix(couleur)

    def _maj(self):
        flou = self.couleur in FLOUS
        self.principal.setText(self.couleur if flou else _T('CACHE'))
        trait = "#9a9a9a" if flou else self.couleur
        self.principal.setStyleSheet(self.style_bouton + f"QPushButton {{ border-bottom: 5px solid {trait}; }}")


# ── [AGENDA-BARRES-TABLEUR] 10/12 : barres de TABLEUR en plein écran ──
# Boutons de TABLEUR (plus serrés que ceux de COURRIER, allumés en or quand cochés)
STYLE_BOUTON_TABLEUR = """
    QPushButton, QToolButton {
        background-color: #A52A2A; color: white; border: none;
        border-bottom: 3px solid #6b1a1a; border-right: 2px solid #6b1a1a;
        padding: 3px 9px; font-family: Verdana; font-size: 11px; font-weight: bold;
    }
    QPushButton:pressed, QToolButton:pressed {
        border-bottom: 1px solid #6b1a1a; border-right: 1px solid #6b1a1a;
    }
    QPushButton:checked {
        background-color: #DAA520; color: black;
        border-bottom: 3px solid #8B6914; border-right: 2px solid #8B6914;
    }
    QPushButton:disabled { background-color: #4a3030; color: #8a7a7a;
        border-bottom: 3px solid #2e1d1d; border-right: 2px solid #2e1d1d; }
"""
STYLE_SURVOL_BAS_TABLEUR = """
    QPushButton:hover { background-color: #DAA520; color: black;
        border-bottom-color: #8B6914; border-right-color: #8B6914; }
"""
STYLE_CHAMP_TABLEUR = ("QComboBox, QFontComboBox, QLineEdit { background-color: white; color: black;"
                       " border: 1px solid #888; font-family: Verdana; font-size: 11px; padding: 2px 3px; }"
                       " QComboBox QWidget { background-color: white; color: black; }"
                       " QComboBox QAbstractItemView { background-color: white; color: black; border: 1px solid #888;"
                       " outline: none; selection-background-color: #A52A2A; selection-color: white; }")
STYLE_MENU_TABLEUR = ("QMenu { background-color: #2a2a2a; color: white; font-family: Verdana; font-size: 11px; }"
                      " QMenu::item { padding: 5px 18px; } QMenu::item:selected { background-color: #A52A2A;"
                      " color: white; }")
PAS_ENCORE = _T("\n\n(pas encore dans l'AGENDA)")


def _cases_a_sortir(t, annee):
    """Rangées et colonnes visibles du tableur à exporter ou imprimer."""
    if annee:                 # l'année du mois visible (le tableur montre toutes les années)
        cles = [c for c in t._row_titre if c[0] == t.an]
        debut = min((t._row_titre[c] for c in cles), default=0)
        fin = max((t._row_total[c] for c in cles), default=t.rowCount() - 1)
        rangees = [r for r in range(debut, fin + 1) if not t.isRowHidden(r)]
    else:
        cle = (t.an, t.mois)
        debut, fin = t._row_titre.get(cle, 0), t._row_total.get(cle, t.rowCount() - 1)
        rangees = [r for r in range(debut, fin + 1) if not t.isRowHidden(r)]
    colonnes = [c for c in range(t.columnCount()) if not t.isColumnHidden(c)]
    return rangees, colonnes


TAILLE_XLSX = 8          # points : la taille ordinaire des cases (11 px à l'écran)


def exporter_xlsx(base, chemin):
    """[AGENDA-EXPORT-XLSX] 09/12 : ENREG. SOUS en .xlsx au modèle d'AGENDA.xlsx,
    pour qu'il s'ouvre dans TABLEUR ou Excel ET revienne dans l'agenda :
    une feuille par année (« 2026 »), en-tête sur les lignes 1-11 (quota en K3),
    pour chaque mois une ligne titre (nom du mois en B), les lignes du mois
    (jour de la semaine en B, numéro en C, lignes ajoutées dessous) puis le
    total en formules =SOMME (calculé aussi par TABLEUR et Excel).
    Colonnes ajoutées après KM. Les caches (flous) ne sont pas gardés."""
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.comments import Comment
    d = base.donnees
    sup = [c for c in d.get("colonnes_sup", [])]
    cols = list(COLONNES) + [c["id"] for c in sup]
    titres_cols = [titre_colonne(d, c) for c in cols]
    caches = set(d.get("colonnes_cachees", []))
    largeurs = d.get("largeurs", {})
    gris = Side(style="thin", color="BDBDBD")
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    wb.properties.title = MARQUE_XLSX
    wb.properties.creator = "COURRIER"
    annees = sorted({l["date"][:4] for l in base.lignes})

    def fond(x, couleur):
        if couleur:
            x.fill = PatternFill("solid", fgColor=couleur.lstrip("#").upper())

    for an in annees:
        ws = wb.create_sheet(an)
        info = d.get("annees", {}).get(an, {})
        ws.cell(1, 1, f"{MARQUE_XLSX} — {base.nom} {an}").font = Font(name="Verdana", size=12, bold=True)
        ws.cell(3, 9, "quota C").font = Font(name="Verdana", size=TAILLE_XLSX)
        ws.cell(3, 11, base.conges_annuels())      # [AGENDA-CONGES-ANNUELS]
        for j, (col, titre) in enumerate(zip(cols, titres_cols), 1):
            x = ws.cell(11, j, titre or None)
            x.font = Font(name="Verdana", size=TAILLE_XLSX, bold=True)
            fond(x, "#CCFFFF")
            x.alignment = Alignment(horizontal="center")
            lettre = get_column_letter(j)
            ws.column_dimensions[lettre].width = max(3, (int(largeurs.get(col, LARGEURS_DEFAUT.get(col, 90))) - 5) / 7)
            if col in caches:
                ws.column_dimensions[lettre].hidden = True
        r = 12
        for m in range(1, 13):
            lm = base.lignes_mois(int(an), m)
            if not lm:
                continue
            # titre du mois : nom en B (l'import le reconnaît), bandeau rouge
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
                a_fusionner = []
                for j, col in enumerate(cols, 1):
                    cd = l["c"].get(col, {})
                    v = cd.get("v")
                    x = ws.cell(r, j, v if v not in ("",) else None)
                    sans = est_sans_couleur(cd.get("bg"))      # [SANS-COULEUR] case blanche, texte noir
                    if not sans:
                        fond(x, cd.get("bg"))
                    coul_txt = cd.get("fg") or ("#0000FF" if cd.get("lien") else "#000000")
                    if sans and coul_txt.upper() == "#FFFFFF":
                        coul_txt = "#000000"
                    taille = float(cd.get("taille") or TAILLE_XLSX)
                    x.font = Font(name=cd.get("police") or "Verdana", size=taille,
                                  bold=bool(cd.get("b")), italic=bool(cd.get("i")),
                                  underline="single" if cd.get("s") else None, strike=bool(cd.get("x")),
                                  color=coul_txt.lstrip("#"))
                    if cd.get("al"):
                        x.alignment = Alignment(horizontal=cd["al"], vertical="center")
                    bd = cd.get("bd") or {}
                    cote = lambda k: Side(style="medium" if bd.get(k) == 2 else "thin", color="000000") \
                        if bd.get(k) else gris
                    x.border = Border(top=cote("h"), bottom=cote("b"), left=cote("g"), right=cote("d"))
                    if cd.get("com"):
                        x.comment = Comment(cd["com"], _T('AGENDA'))
                    if cd.get("lien"):
                        x.hyperlink = cd["lien"]
                    if cd.get("fus", 0) > 1:
                        a_fusionner.append((j, min(len(cols), j + cd["fus"] - 1)))
                for j1, j2 in a_fusionner:          # après la ligne entière (cases couvertes écrites)
                    ws.merge_cells(start_row=r, start_column=j1, end_row=r, end_column=j2)
                r += 1
            # total du mois : formules (l'import ignore les lignes à formules)
            x = ws.cell(r, 9, f"total {MOIS[m - 1].lower()}")
            x.font = Font(name="Verdana", size=TAILLE_XLSX, bold=True)
            x.alignment = Alignment(horizontal="right")
            for col in COLS_COMPTEURS:
                j = cols.index(col) + 1
                lettre = get_column_letter(j)
                x = ws.cell(r, j, f"=SUM({lettre}{debut}:{lettre}{r - 1})")
                x.font = Font(name="Verdana", size=TAILLE_XLSX, bold=True)
                x.alignment = Alignment(horizontal="center")
            for j in range(1, len(cols) + 1):
                fond(ws.cell(r, j), "#E8E8E8")
            r += 1
        ws.freeze_panes = "A12"
    wb.save(chemin)


def imprimer_tableur(t, annee, parent, imp=None):
    """IMPRIMER par PDF-XChange (comme TABLEUR) ; mise à l'échelle sur la largeur.
    imp : imprimante déjà réglée (essais)."""
    from PySide6.QtPrintSupport import QPrinter, QPrinterInfo, QPrintDialog
    from PySide6.QtGui import QPageLayout
    from PySide6.QtCore import QMarginsF, QRect
    rangees, colonnes = _cases_a_sortir(t, annee)
    if not rangees:
        return _T('Rien à imprimer')
    nom = None
    if imp is not None:
        nom = _T('le fichier')
    else:
        imp = QPrinter(QPrinter.PrinterMode.HighResolution)
        nom = next((n for n in QPrinterInfo.availablePrinterNames() if "pdf-xchange" in n.lower()), None)
    if nom:
        if nom != _TE('le fichier'):
            imp.setPrinterName(nom)
    else:
        d = QPrintDialog(imp, parent)
        if d.exec() != QDialog.DialogCode.Accepted:
            return None
    mois = "" if annee else f" {MOIS[t.mois - 1].capitalize()}"
    imp.setDocName(f"AGENDA{mois} {t.an}")
    imp.setPageOrientation(QPageLayout.Orientation.Landscape)
    imp.setPageMargins(QMarginsF(8, 8, 8, 8), QPageLayout.Unit.Millimeter)
    largeurs = [t.columnWidth(c) for c in colonnes]
    total = sum(largeurs)
    p = QPainter()
    if not p.begin(imp):
        return _T("L'impression n'a pas pu démarrer")
    page = imp.pageLayout().paintRectPixels(imp.resolution())
    ech = min(imp.resolution() / 96 * 1.2, page.width() / max(total, 1))
    p.scale(ech, ech)
    haut_page = page.height() / ech
    titres = set(t._row_titre.values())
    entete_h = t.horizontalHeader().height()

    def entete(y):
        x = 0
        p.setFont(t._police(True))
        for c, w in zip(colonnes, largeurs):
            rc = QRect(x, y, w, entete_h)
            p.fillRect(rc, QColor("#CCFFFF"))
            p.setPen(QColor("#BDBDBD"))
            p.drawRect(rc)
            p.setPen(QColor("#000000"))
            h = t.horizontalHeaderItem(c)
            p.drawText(rc, Qt.AlignmentFlag.AlignCenter, h.text() if h else "")
            x += w
        return y + entete_h

    y = entete(0)
    for r in rangees:
        h = t.rowHeight(r)
        if y + h > haut_page:
            imp.newPage()
            y = entete(0)
        x = 0
        for k, (c, w) in enumerate(zip(colonnes, largeurs)):
            it = t.item(r, c)
            if r in titres:
                if k == 0:
                    rc = QRect(0, y, total, h)
                    p.fillRect(rc, it.background().color() if it else QColor("#A52A2A"))
                    p.setPen(it.foreground().color() if it else QColor("#FFFFFF"))
                    ft = QFont(it.font() if it else t._police(True))
                    ft.setLetterSpacing(QFont.SpacingType.PercentageSpacing, 112)   # écart en % : juste sur papier
                    p.setFont(ft)
                    p.drawText(rc, Qt.AlignmentFlag.AlignCenter, it.text() if it else "")
                break
            rc = QRect(x, y, w, h)
            if it is not None:
                p.fillRect(rc, it.background().color())
                cache = it.data(ROLE_CACHE)
                if cache and cache not in FLOUS:
                    p.fillRect(rc, QColor(cache))
                elif it.text() and cache != FLOU_TOTAL:
                    p.setPen(it.foreground().color())
                    p.setFont(it.font())
                    al = {"center": Qt.AlignmentFlag.AlignHCenter, "right": Qt.AlignmentFlag.AlignRight}.get(
                        it.data(ROLE_ALIGN) or "left", Qt.AlignmentFlag.AlignLeft)
                    texte = "▒" * len(it.text()) if cache == FLOU_TEXTE else it.text()
                    texte = QFontMetrics(it.font()).elidedText(texte, Qt.TextElideMode.ElideRight, w - 4)
                    p.drawText(rc.adjusted(2, 0, -2, 0), al | Qt.AlignmentFlag.AlignVCenter, texte)
            p.setPen(QColor("#BDBDBD"))
            p.drawRect(rc)
            x += w
        y += h
    p.end()
    return _TF('Envoyé à {0}', (nom or _T('l’imprimante')))


class BarresTableur:
    """Double barre du haut, barre de formule et barre du bas de TABLEUR,
    branchées sur le tableur de l'agenda. Les commandes qui n'ont pas de sens
    ici (fichiers, colonnes fixes…) sont là mais grisées, avec une bulle."""

    def __init__(self, fenetre, vue):
        from PySide6.QtWidgets import QFontComboBox, QComboBox
        from PySide6.QtCore import QPoint
        self.f, self.t = fenetre, vue
        st = STYLE_BOUTON_TABLEUR

        # ── double barre du haut ──
        self.haut = QFrame()
        self.haut.setStyleSheet("QFrame{background-color:#2a2a2a;}" + st + STYLE_CHAMP_TABLEUR)
        lh = QVBoxLayout(self.haut)
        lh.setContentsMargins(4, 4, 4, 4)
        lh.setSpacing(4)
        r1, r2 = QHBoxLayout(), QHBoxLayout()
        for r in (r1, r2):
            r.setSpacing(4)
            lh.addLayout(r)
        self._rangee = r1

        def bouton(texte, bulle, action=None, cochable=False, style="", actif=True):
            b = QPushButton(texte)
            b.setToolTip(bulle + ("" if actif else PAS_ENCORE))
            b.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            b.setCheckable(cochable)
            if style:
                b.setStyleSheet(f"QPushButton {{ {style} }}")
            if action is not None:
                b.clicked.connect(lambda _=False: action())
            if not actif:
                # 10/12 (demandé) : rouge comme dans TABLEUR, pas grisé ; un clic
                # le signale seulement dans la barre du bas
                nom = texte.replace(" ▾", "")
                b.clicked.connect(lambda _=False, n=nom: self.lbl_info.setText(
                    _TF("{0} : pas encore dans l'AGENDA", (n))))
            self._rangee.addWidget(b)
            return b

        def separateur():
            w = QWidget()
            w.setFixedSize(8, 22)
            self._rangee.addWidget(w)

        # rangée 1 : colonnes, cellule, fusion | lignes, alignement, bordures | lien, ajuster, recherche
        bouton(_T('− COLONNE'), _T("Retirer la colonne de la case courante :\nune colonne ajoutée est supprimée (Ctrl+Z possible),\nune colonne de l'agenda est seulement masquée\n(clic droit sur les en-têtes pour la réafficher)"


),
               lambda: self._message(vue.retirer_colonne()))
        bouton(_T('+ COLONNE'), _T('Insérer une colonne libre à gauche de la case courante'), vue.ajouter_colonne)
        btn_cell = bouton(_T('− CELLULE'), _T('Supprimer les cases sélectionnées\n(au choix : décaler vers le haut, dans le même jour, ou vers la gauche)'
))
        menu_cell = QMenu(btn_cell)
        menu_cell.setStyleSheet(STYLE_MENU_TABLEUR)
        menu_cell.addAction(_T('Décaler les cases vers la gauche'), lambda: vue.supprimer_cellules("gauche"))
        menu_cell.addAction(_T('Décaler les cases vers le haut (même jour)'), lambda: vue.supprimer_cellules("haut"))
        btn_cell.clicked.connect(lambda: menu_cell.exec(btn_cell.mapToGlobal(QPoint(0, btn_cell.height()))))
        bouton(_T('FUSIONNER'), _T("Fusionner les cases sélectionnées d'une même ligne (ou les séparer)"),
               lambda: self._message(vue.fusionner()))
        separateur()
        bouton(_T('− LIGNE'), _T('Supprimer les lignes choisies\n(une ligne de jour est vidée, pas supprimée) — Ctrl+Z annule'),
               vue.supprimer_lignes)
        bouton(_T('+ LIGNE'), _T('Insérer une ligne au-dessus de la case choisie (comme TABLEUR),\navec les couleurs de la ligne du dessous'
), vue.inserer_ligne)
        self.btn_gauche = bouton(_T('GAUCHE'), _T('Aligner à gauche'), lambda: vue.aligner("left"), True)
        self.btn_centre = bouton(_T('CENTRÉ'), _T('Centrer'), lambda: vue.aligner("center"), True)
        self.btn_droite = bouton(_T('DROITE'), _T('Aligner à droite'), lambda: vue.aligner("right"), True)
        btn_bordures = bouton(_T('BORDURES ▾'), _T('Bordures des cases sélectionnées'))
        menu = QMenu(btn_bordures)
        menu.setStyleSheet(STYLE_MENU_TABLEUR)
        for libelle, mode in ((_T('Toutes les bordures'), "toutes"), (_T('Contour'), "contour"),
                              (_T('Contour épais'), "contour_epais"), (_T('Bordure en bas'), "b"),
                              (_T('Bordure épaisse en bas'), "b2"), (_T('Bordure en haut'), "h"),
                              (_T('Bordure à gauche'), "g"), (_T('Bordure à droite'), "d"), (None, None),
                              (_T('Aucune bordure'), "aucune")):
            if libelle is None:
                menu.addSeparator()
            else:
                menu.addAction(libelle, lambda m=mode: vue.bordures(m))
        btn_bordures.clicked.connect(lambda: menu.exec(btn_bordures.mapToGlobal(QPoint(0, btn_bordures.height()))))
        separateur()
        bouton(_T('LIEN'), _T("Mettre un lien (site ou adresse mail) sur la case (Ctrl+K)\nCtrl+clic sur la case pour l'ouvrir"
), vue.lien)
        # [AGENDA-AJUSTER-CHOIX] 11/12 : menu automatique / manuel / une fois
        btn_ajuster = bouton(_T('AJUSTER ▾'), _T('Largeur des colonnes :\nautomatique (ajustée au contenu à chaque changement)\nou manuelle (les largeurs tirées à la main sont gardées)'

))
        menu_aj = QMenu(btn_ajuster)
        menu_aj.setStyleSheet(STYLE_MENU_TABLEUR)
        act_auto = menu_aj.addAction(_T('Automatique : ajustées au contenu à chaque changement'))
        act_manuel = menu_aj.addAction(_T('Manuelle : garder les largeurs tirées à la main'))
        for a in (act_auto, act_manuel):
            a.setCheckable(True)
        menu_aj.addSeparator()
        act_une_fois = menu_aj.addAction(_T('Ajuster une fois maintenant (puis garder)'))

        def _maj_menu_aj():
            auto = vue.largeurs_auto()
            act_auto.setChecked(auto)
            act_manuel.setChecked(not auto)
            act_une_fois.setEnabled(not auto)

        def _choix_aj(auto):
            vue.regler_largeurs_auto(auto)
            self.lbl_info.setText(_T('Colonnes : largeur automatique') if auto
                                  else _T('Colonnes : largeur manuelle (tirer sur les en-têtes)'))

        act_auto.triggered.connect(lambda: _choix_aj(True))
        act_manuel.triggered.connect(lambda: _choix_aj(False))
        act_une_fois.triggered.connect(lambda: (vue.ajuster_colonnes(force=True),
                                                self.lbl_info.setText(_T('Colonnes ajustées une fois'))))
        btn_ajuster.clicked.connect(lambda: (_maj_menu_aj(),
                                             menu_aj.exec(btn_ajuster.mapToGlobal(QPoint(0, btn_ajuster.height())))))
        bouton(_T('RECHERCHE'), _T("Rechercher un texte dans l'année affichée\n(F3 : suivant)"), self.rechercher)
        r1.addStretch(1)

        # rangée 2 : + − × ÷ = | fond, texte, cache, police, taille, G I S BARRÉ | commentaire
        self._rangee = r2
        for signe, nom, op in (("+", _T('Additionner'), "+"), ("−", _T('Soustraire'), "-"),
                               ("×", _T('Multiplier'), "*"), ("÷", _T('Diviser'), "/")):
            bouton(signe, _TF("{0} les cases sélectionnées\n(le résultat s'écrit dessous ou à droite ;\nc'est un nombre fixe : refaire le calcul si les nombres changent)", (nom)
),
                   lambda op=op: self._operation(op), style="font-size: 13px; padding: 1px 10px;")
        self.egal_cibles = None
        self.btn_egal = bouton("=", _T('Rendre les cases choisies égales à une autre :\ncliquer sur « = », puis sur la case à recopier\n(« = » à nouveau pour annuler)'
),
                               self._egal, style="font-size: 13px; padding: 1px 10px;")
        vue.cellClicked.connect(self._egal_clic)
        separateur()
        self.btn_fond = BoutonCouleur(_T('FOND'), "#FFFF00", SANS_COULEUR,
                                      _T('Couleur de fond des cases choisies'), st)
        self.btn_fond.choisi.connect(vue.colorer_selection)
        r2.addWidget(self.btn_fond)
        self.btn_texte = BoutonCouleur(_T('TEXTE'), "#FF0000", _T('SANS COULEUR (NOIR)'),
                                       _T('Couleur du texte des cases choisies'), st)
        self.btn_texte.choisi.connect(vue.colorer_texte)
        r2.addWidget(self.btn_texte)
        self.btn_cache = BoutonCache(st)
        self.btn_cache.choisi.connect(vue.cacher)
        r2.addWidget(self.btn_cache)
        self.choix_police = QFontComboBox()
        self.choix_police.setCurrentFont(QFont("Verdana"))
        self.choix_police.setFixedWidth(150)
        self.choix_police.currentFontChanged.connect(lambda f: (vue.changer_police(f.family()), vue.setFocus()))
        r2.addWidget(self.choix_police)
        self.choix_taille = QComboBox()
        self.choix_taille.setEditable(True)
        self.choix_taille.addItems([str(t) for t in (8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72)])
        self.choix_taille.setCurrentText("8")
        self.choix_taille.setFixedWidth(56)
        self.choix_taille.activated.connect(lambda _: self._taille())
        self.choix_taille.lineEdit().returnPressed.connect(self._taille)
        r2.addWidget(self.choix_taille)
        self.btn_gras = bouton("G", _T('Gras (Ctrl+G)'), lambda: vue.basculer_style("b"), True)
        self.btn_italique = bouton("I", _T('Italique (Ctrl+I)'), lambda: vue.basculer_style("i"), True,
                                   "font-style: italic;")
        self.btn_souligne = bouton("S", _T('Souligné (Ctrl+U)'), lambda: vue.basculer_style("s"), True,
                                   "text-decoration: underline;")
        self.btn_barre = bouton(_T('BARRÉ'), _T('Barré'), lambda: vue.basculer_style("x"), True,
                                "text-decoration: line-through;")
        separateur()
        # CÔTE À CÔTE de TABLEUR : retiré ici (un seul tableau dans l'agenda)
        bouton(_T('COMMENTAIRE'), _T('Écrire, modifier ou supprimer le commentaire de la case\nUne case commentée porte un petit triangle rouge ; le survoler affiche le texte'
),
               vue.commentaire)
        r2.addStretch(1)

        # barre de formule : case choisie + son contenu
        bf = QHBoxLayout()
        bf.setSpacing(4)
        self.lbl_nom = QLabel("")
        self.lbl_nom.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_nom.setStyleSheet("background-color:#A52A2A;color:white;font-family:Verdana;"
                                   "font-size:12px;font-weight:bold;padding:3px;")
        # largeur fixe (le nom le plus long) : la barre de formule ne bouge pas d'une case à l'autre
        police_nom = QFont("Verdana")
        police_nom.setPixelSize(12)
        police_nom.setBold(True)
        self.lbl_nom.setFixedWidth(QFontMetrics(police_nom).horizontalAdvance(_T('heure après-midi · 31/12')) + 20)
        self.formule = QLineEdit()
        self.formule.setStyleSheet(STYLE_CHAMP_TABLEUR.replace("font-size: 11px", "font-size: 12px"))
        self.formule.setPlaceholderText(_T('Contenu de la case — Entrée pour valider'))
        self.formule.returnPressed.connect(self._valider_formule)
        bf.addWidget(self.lbl_nom)
        bf.addWidget(self.formule, 1)
        lh.addLayout(bf)

        # ── barre du bas (simple) ──
        self.bas = QFrame()
        self.bas.setStyleSheet("QFrame{background-color:#2a2a2a;}" + st + STYLE_SURVOL_BAS_TABLEUR)
        lb = QHBoxLayout(self.bas)
        lb.setContentsMargins(4, 4, 4, 4)
        lb.setSpacing(4)
        self._rangee = lb
        btn_nouv = bouton(_T('NOUVEAU ▾'), _T("Créer l'année suivante dans cet agenda,\nou un nouvel agenda vide"))
        menu_nouv = QMenu(btn_nouv)
        menu_nouv.setStyleSheet(STYLE_MENU_TABLEUR)
        menu_nouv.addAction(_T('Année suivante dans cet agenda'), self._nouvelle_annee)
        menu_nouv.addAction(_T('Nouvel agenda vide…'), self._nouvel_agenda)
        btn_nouv.clicked.connect(lambda: menu_nouv.exec(btn_nouv.mapToGlobal(QPoint(0, -menu_nouv.sizeHint().height()))))
        self.btn_ouvrir = bouton(_T('OUVRIR ▲'), _TF("Les {0} derniers agendas ouverts,\nles {1} dernières sauvegardes datées de l'agenda affiché,\nou PARCOURIR… :\n• .json : agenda de COURRIER (dossier AGENDAS, clé USB…), tout fonctionne\n• .xlsx au modèle d'AGENDA.xlsx : converti en agenda dans AGENDAS\n• autre tableur : proposé à TABLEUR", (NB_RECENTS), (NB_SAUVEGARDES_MENU)




), self._menu_ouvrir)
        bouton(_T('ENREGISTRER'), _T("L'agenda s'enregistre tout seul à chaque modification\n(ce bouton l'enregistre encore une fois)"
), self._enregistrer)
        bouton(_T('ENREG. SOUS'), _T("Enregistrer l'agenda :\n• .json (interne, ou ailleurs : clé USB…) : tout est gardé ;\n  il devient l'agenda ouvert\n• .xlsx au modèle d'AGENDA.xlsx (externe) : s'ouvre dans TABLEUR\n  ou Excel, et revient dans l'agenda par OUVRIR\n(AGENDA.xlsx n'est jamais remplacé)"




), self._enregistrer_sous)
        btn_imp = bouton(_T('IMPRIMER'), _T("Imprimer avec PDF-XChange : le mois affiché ou toute l'année"))
        menu_imp = QMenu(btn_imp)
        menu_imp.setStyleSheet(STYLE_MENU_TABLEUR)
        menu_imp.addAction(_T('Imprimer le mois affiché'), lambda: self._imprimer(False))
        menu_imp.addAction(_T("Imprimer toute l'année"), lambda: self._imprimer(True))
        btn_imp.clicked.connect(lambda: menu_imp.exec(btn_imp.mapToGlobal(QPoint(0, -menu_imp.sizeHint().height()))))
        btn_tri = bouton(_T('TRI ▾'), _T("Trier les lignes choisies selon la colonne de la case\nA → Z ou Z → A (à l'intérieur de chaque jour)"
))
        menu_tri = QMenu(btn_tri)
        menu_tri.setStyleSheet(STYLE_MENU_TABLEUR)
        menu_tri.addAction(_T('Trier de A à Z'), lambda: self._message(vue.trier(False)))
        menu_tri.addAction(_T('Trier de Z à A'), lambda: self._message(vue.trier(True)))
        btn_tri.clicked.connect(lambda: menu_tri.exec(btn_tri.mapToGlobal(QPoint(0, -menu_tri.sizeHint().height()))))
        bouton(_T('ANNULER'), _T('Annuler la dernière modification (Ctrl+Z)'), fenetre.annuler)
        bouton(_T('RÉTABLIR'), _T('Refaire ce qui a été annulé (Ctrl+Y)'), fenetre.retablir)
        lb.addStretch(1)
        lb.addWidget(self._cadre_presse_papiers())
        self.lbl_info = QLabel("")
        self.lbl_info.setTextFormat(Qt.TextFormat.PlainText)      # [SECURITE-TEXTE-QT]
        self.lbl_info.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        self.lbl_info.setStyleSheet("font-family:Verdana;font-size:11px;color:white;")
        lb.addWidget(self.lbl_info, 1)
        bouton("ZOOM −", _T('Réduire'), lambda: vue.zoomer(-1))
        self.btn_zoom = bouton("100 %", _T('Revenir à 100 %'), lambda: vue.zoomer(valeur=1.0))
        bouton("ZOOM +", _T('Agrandir'), lambda: vue.zoomer(1))
        bouton(_T('DÉFAUT'), _T('Affichage par défaut : zoom 100 %, colonnes masquées réaffichées,\nlargeurs recalculées'
), self._defaut)
        bouton(_T('FERMER'), _T("Fermer l'agenda (tout est déjà enregistré)"), fenetre.close)

        vue.currentCellChanged.connect(lambda *_: self.maj())
        vue.itemSelectionChanged.connect(self.maj)
        self.maj()

    def _cadre_presse_papiers(self):
        """Cadre COPIER / COUPER / COLLER / TOUT / MODIFIER / SUPPRIMER de TABLEUR."""
        cadre = QFrame()
        cadre.setObjectName("cadrePressePapiers")
        cadre.setStyleSheet("QFrame#cadrePressePapiers { border: 1px solid white; background-color: #A52A2A; }")
        cadre.setFixedHeight(22)
        lay = QHBoxLayout(cadre)
        lay.setContentsMargins(3, 2, 3, 2)
        lay.setSpacing(4)
        style = ("QPushButton, QPushButton:pressed { background-color: #A52A2A; color: white; border: none;"
                 " font-family: Verdana; font-size: 11px; font-weight: bold; padding: 1px 6px; }"
                 "QPushButton:hover { background-color: #DAA520; color: black; }")
        t = self.t
        for libelle, bulle, action in ((_T('COPIER'), _T('Copier (Ctrl+C)'), t.copier),
                                       (_T('COUPER'), _T('Couper (Ctrl+X)'), t.couper),
                                       (_T('COLLER'), _T('Coller (Ctrl+V)'), t.coller),
                                       (_T('TOUT'), _T('Tout sélectionner (Ctrl+A)'), t.selectAll),
                                       (_T('MODIFIER'), _T('Corriger le contenu de la case (F2)'), self._modifier),
                                       (_T('SUPPRIMER'), _T('Effacer le contenu des cases sélectionnées (Suppr)'),
                                        t.effacer_selection)):
            b = QPushButton(libelle)
            b.setStyleSheet(style)
            b.setFixedHeight(16)
            b.setToolTip(bulle)
            b.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            b.clicked.connect(lambda _=False, a=action: a())
            lay.addWidget(b)
        return cadre

    # ── [AGENDA-FICHIERS] 10/12 : NOUVEAU, OUVRIR, ENREG. SOUS, IMPRIMER, DÉFAUT ──
    def _nouvelle_annee(self):
        annees = sorted({int(l["date"][:4]) for l in self.f.base.lignes})
        an = (annees[-1] + 1) if annees else date.today().year
        if QMessageBox.question(self.f, _T('NOUVEAU'), _TF("Créer l'année {0} dans l'agenda ?\n\nUne ligne par jour, avec les couleurs de {1}.", (an), (an - 1)
)) \
                != QMessageBox.StandardButton.Yes:
            return
        self.f.base.creer_annee(an)
        self.f.aller_au_mois(an, 1)
        self.lbl_info.setText(_TF('Année {0} créée', (an)))

    # ── [AGENDA-DOSSIER] 09/12 : agendas internes (AGENDAS) et externes ──
    def _dossier(self):
        return dossier_agendas(self.f.dossier_app)

    @staticmethod
    def _nom_propre(nom):
        return re.sub(r'[<>:"/\\|?*]', "", nom).strip().rstrip(".")

    def _demander_nom(self, titre, defaut):
        """Nom d'un agenda du dossier AGENDAS ; None si abandon."""
        from PySide6.QtWidgets import QInputDialog
        nom, ok = QInputDialog.getText(self.f, titre, _T("Nom de l'agenda :"), text=defaut)
        nom = self._nom_propre(nom) if ok else ""
        if not nom:
            return None
        chemin = os.path.join(self._dossier(), nom + ".json")
        if os.path.exists(chemin):
            if os.path.normcase(chemin) == os.path.normcase(os.path.abspath(self.f.base.chemin)):
                QMessageBox.warning(self.f, titre, _T("C'est l'agenda ouvert : choisissez un autre nom."))
                return None
            if QMessageBox.question(self.f, titre, _TF("L'agenda « {0} » existe déjà dans AGENDAS.\n\nLe remplacer ? (une copie est gardée dans SAUVEGARDES)", (nom)
)) \
                    != QMessageBox.StandardButton.Yes:
                return None
            ancien = BaseAgenda(self.f.dossier_app, chemin)
            ancien.enregistrer(sauvegarde_forcee=True)       # copie de sécurité avant de remplacer
        return chemin

    def _nouvel_agenda(self):
        chemin = self._demander_nom(_T('NOUVEL AGENDA'), "")
        if not chemin:
            return
        nouveau = BaseAgenda(self.f.dossier_app, chemin + ".neuf")   # vide (fichier inexistant)
        nouveau.chemin = chemin
        nouveau.creer_annee(date.today().year)
        self.f.changer_agenda(chemin)
        self.lbl_info.setText(_TF('Agenda « {0} » créé ({1})', (nouveau.nom), (date.today().year)))

    def _ouvrir_dans_tableur(self, chemin):
        import subprocess
        exe = r"C:\TABLEUR\dist\TABLEUR.exe"
        try:
            if os.path.exists(exe):
                subprocess.Popen([exe, chemin])
            else:
                os.startfile(chemin)
        except Exception as e:
            self.lbl_info.setText(_TF('Ouverture impossible : {0}', (e)))

    def _menu_ouvrir(self):
        """OUVRIR ▲ comme TABLEUR : derniers agendas, sauvegardes datées, PARCOURIR…
        (au plus près du bouton, en bas)."""
        menu = self.construire_menu_ouvrir()
        menu.exec(self.btn_ouvrir.mapToGlobal(QPoint(0, -menu.sizeHint().height())))

    def construire_menu_ouvrir(self):
        f, b = self.f, self.f.base
        menu = QMenu(self.btn_ouvrir)
        menu.setStyleSheet(STYLE_MENU_TABLEUR + " QMenu::item:disabled { color: #777777; }")
        recents = [c for c in f.recents if os.path.isfile(c)]
        f.recents = recents
        cle = os.path.normcase(os.path.abspath(b.chemin))
        for c in recents:
            dossier, nom = os.path.split(c)
            act = menu.addAction(f"{os.path.splitext(nom)[0]}    —    {dossier}", lambda c=c: f.changer_agenda(c))
            if os.path.normcase(os.path.abspath(c)) == cle:
                act.setText(act.text() + _T('    (ouvert)'))
                act.setEnabled(False)
        if recents:
            menu.addSeparator()
        copies = b.lister_sauvegardes()[:NB_SAUVEGARDES_MENU]
        sous = menu.addMenu(_TF('SAUVEGARDES DE {0}', (b.nom)))
        sous.setStyleSheet(menu.styleSheet())
        for copie in copies:
            sous.addAction(_TF('Revenir à la sauvegarde du {0}', (libelle_sauvegarde(copie))),
                           lambda c=copie: self._revenir_a(c))
        if not copies:
            sous.addAction(_T("(aucune sauvegarde pour l'instant)")).setEnabled(False)
        sous.addSeparator()
        sous.addAction(_T('Ouvrir le dossier des sauvegardes'), lambda: os.startfile(b.dossier_sauvegardes()))
        menu.addSeparator()
        menu.addAction(_T('PARCOURIR…'), self._ouvrir)
        return menu

    def _revenir_a(self, copie):
        """Remet l'agenda dans l'état d'une sauvegarde ; l'état actuel est copié
        avant : on peut revenir en arrière de ce retour en arrière."""
        b = self.f.base
        if QMessageBox.question(self.f, "SAUVEGARDES",
                                _TF("Remettre l'agenda « {0} » tel qu'il était le {1} ?\n\nL'état actuel est gardé lui aussi dans les sauvegardes.", (b.nom), (libelle_sauvegarde(copie))
)) \
                != QMessageBox.StandardButton.Yes:
            return
        try:
            with open(copie, "r", encoding="utf-8") as fh:
                donnees = json.load(fh)
            if not isinstance(donnees.get("lignes"), list):
                raise ValueError(_T("ce n'est pas un agenda"))
        except Exception as e:
            QMessageBox.warning(self.f, "SAUVEGARDES", _TF('Sauvegarde illisible : {0}', (e)))
            return
        b.copier_sauvegarde()                    # l'état actuel, avant de le remplacer
        b.donnees = donnees
        b.pile, b.pile_retablir = [], []
        b._reindexer()
        b.enregistrer()
        self.f.v_tableur.appliquer_colonnes()
        self.f.rafraichir(d_iso=self.f.cur.isoformat())
        self.lbl_info.setText(_TF('Agenda remis à la sauvegarde du {0}', (libelle_sauvegarde(copie))))

    def _ouvrir(self):
        from PySide6.QtWidgets import QFileDialog
        chemin, _ = QFileDialog.getOpenFileName(
            self.f, _T('OUVRIR un agenda'), self._dossier(),
            _T("Agendas (*.json *.xlsx *.xlsm);;Agenda de COURRIER (*.json);;Tableur au modèle d'AGENDA.xlsx (*.xlsx *.xlsm);;Tous les tableaux (*.xlsx *.xlsm *.xls *.csv)"
))
        if not chemin:
            return
        ext = os.path.splitext(chemin)[1].lower()
        if ext == ".json":
            try:
                with open(chemin, "r", encoding="utf-8") as f:
                    d = json.load(f)
                ok = isinstance(d, dict) and isinstance(d.get("lignes"), list)
            except Exception:
                ok = False
            if not ok:
                QMessageBox.warning(self.f, _T('OUVRIR'), _T("Ce fichier .json n'est pas un agenda de COURRIER."))
                return
            self.f.changer_agenda(chemin)
            self.lbl_info.setText(_TF('Agenda « {0} » ouvert', (self.f.base.nom)))
            return
        if ext in (".xlsx", ".xlsm"):
            try:
                donnees, rapport = importer_xlsx(chemin)
            except Exception as e:
                QMessageBox.warning(self.f, _T('OUVRIR'), _TF('Lecture impossible : {0}\n\n(Le fichier est peut-être ouvert ?)', (e)))
                return
            if donnees["lignes"]:
                cible = self._demander_nom(_T('OUVRIR — conversion en agenda'),
                                           self._nom_propre(os.path.splitext(os.path.basename(chemin))[0]))
                if not cible:
                    return
                b = BaseAgenda(self.f.dossier_app, cible + ".neuf")
                b.chemin = cible
                b.donnees = donnees
                b.enregistrer(sauvegarde_forcee=True)
                self.f.changer_agenda(cible)
                QMessageBox.information(self.f, _T('OUVRIR'), _TF("« {0} » est devenu l'agenda « {1} » (dossier AGENDAS).\nLe .xlsx n'a pas été modifié.\n\n", (os.path.basename(chemin)), (b.nom)
)
                                        + "\n".join(rapport[:12]))
                return
        # pas un agenda : il n'a pas de jours en lignes
        if QMessageBox.question(self.f, _T('OUVRIR'), _TF("« {0} » n'est pas un agenda (aucune feuille « 2026 », « 2027 »… avec un jour par ligne).\n\nL'ouvrir dans TABLEUR ?", (os.path.basename(chemin))

)) == QMessageBox.StandardButton.Yes:
            self._ouvrir_dans_tableur(chemin)

    def _enregistrer_sous(self):
        from PySide6.QtWidgets import QFileDialog
        b = self.f.base
        f_json, f_xlsx = _T('Agenda de COURRIER, tout est gardé (*.json)'), _T("Tableur au modèle d'AGENDA.xlsx (*.xlsx)")
        chemin, filtre = QFileDialog.getSaveFileName(
            self.f, _T('ENREG. SOUS'), os.path.join(self._dossier(), b.nom + ".json"), f"{f_json};;{f_xlsx}")
        if not chemin:
            return
        ext = os.path.splitext(chemin)[1].lower()
        if ext not in (".json", ".xlsx"):
            ext = ".xlsx" if filtre == f_xlsx else ".json"
            chemin += ext
        if ext == ".xlsx":
            if os.path.normcase(os.path.abspath(chemin)) == os.path.normcase(os.path.abspath(XLSX_DEFAUT)):
                QMessageBox.warning(self.f, _T('ENREG. SOUS'), _T("AGENDA.xlsx n'est jamais remplacé : choisissez un autre nom."))
                return
            try:
                exporter_xlsx(b, chemin)
            except Exception as e:
                QMessageBox.warning(self.f, _T('ENREG. SOUS'), _TF('Enregistrement impossible : {0}\n\n(Le fichier est peut-être ouvert ?)', (e)
))
                return
            self.lbl_info.setText(_TF('Enregistré en .xlsx : {0}', (os.path.basename(chemin))))
            return
        if os.path.normcase(os.path.abspath(chemin)) == os.path.normcase(os.path.abspath(b.chemin)):
            self._enregistrer()
            return
        b.enregistrer_sous(chemin)
        if b.erreur:
            QMessageBox.warning(self.f, _T('ENREG. SOUS'), b.erreur)
            return
        self.f.noter_recent(chemin)
        self.f._maj_titre()
        self.lbl_info.setText(_TF("Enregistré : {0} (c'est maintenant l'agenda ouvert)", (os.path.basename(chemin))))

    def _imprimer(self, annee):
        msg = imprimer_tableur(self.t, annee, self.f)
        if msg:
            self.lbl_info.setText(msg)

    def _defaut(self):
        t = self.t
        if t.base.donnees.get("colonnes_cachees"):
            t.reafficher_colonnes()
        t.zoomer(valeur=1.0)
        t.ajuster_colonnes()
        self.lbl_info.setText(_T('Affichage par défaut'))

    def _message(self, msg):
        if msg:
            self.lbl_info.setText(msg)

    def _operation(self, op):
        msg = self.t.operation(op)
        if msg:
            self.lbl_info.setText(msg)

    def _egal(self):
        """« = » : le bouton reste en or jusqu'au clic sur la case à recopier."""
        if self.egal_cibles:
            self._egal_annuler()
            return
        self.egal_cibles = [(it.row(), it.column()) for it in self.t.selectedItems()] or \
            [(self.t.currentRow(), self.t.currentColumn())]
        self.btn_egal.setStyleSheet("QPushButton { font-size: 13px; padding: 1px 10px;"
                                    " background-color: #DAA520; color: black; }")
        self.lbl_info.setText(_T('Cliquez sur la case à recopier (« = » pour annuler)'))
        self.t.setFocus()

    def _egal_annuler(self):
        self.egal_cibles = None
        self.btn_egal.setStyleSheet("QPushButton { font-size: 13px; padding: 1px 10px; }")

    def _egal_clic(self, row, col):
        if not self.egal_cibles:
            return
        cibles = self.egal_cibles
        self._egal_annuler()
        self.t.egal_depuis(cibles, row, col)
        self.lbl_info.setText("")

    def _modifier(self):
        it = self.t.currentItem()
        if it is not None and it.flags() & Qt.ItemFlag.ItemIsEditable:
            self.t.setFocus()
            self.t.editItem(it)

    def _enregistrer(self):
        self.t.base.enregistrer()
        if self.t.base.erreur:
            QMessageBox.warning(self.f, _T('ENREGISTRER'), self.t.base.erreur)
            return
        self.f.lbl_bas.setText(_TF('Agenda « {0} » enregistré', (self.t.base.nom)))
        self.lbl_info.setText(_TF('Agenda « {0} » enregistré', (self.t.base.nom)))

    def _taille(self):
        try:
            taille = float(self.choix_taille.currentText().replace(",", "."))
        except ValueError:
            return
        if 4 <= taille <= 200:
            self.t.changer_taille(int(taille) if taille.is_integer() else taille)
        self.t.setFocus()           # les flèches reviennent au tableur (pas à la liste des tailles)

    def _valider_formule(self):
        it = self.t.currentItem()
        if it is not None and it.flags() & Qt.ItemFlag.ItemIsEditable:
            it.setText(self.formule.text())      # passe par la saisie normale (_case_changee)
            self.t.setFocus()

    def rechercher(self, suivant=False):
        from PySide6.QtWidgets import QInputDialog
        if not suivant or not getattr(self, "_cherche", ""):
            texte, ok = QInputDialog.getText(self.f, _T('RECHERCHE'), _T("Texte à chercher dans l'année :"),
                                             text=getattr(self, "_cherche", ""))
            if not ok or not texte.strip():
                return
            self._cherche = texte.strip()
        import unicodedata

        def sans_accents(s):        # [RECHERCHE-SANS-ACCENTS] châteauneuf = chateauneuf
            s = unicodedata.normalize("NFD", s.casefold())
            return "".join(ch for ch in s if not unicodedata.combining(ch)).replace("œ", "oe").replace("æ", "ae")

        cle = sans_accents(self._cherche)
        t = self.t
        depart = (t.currentRow(), t.currentColumn())
        cases = [(r, c) for r in range(t.rowCount()) for c in range(t.columnCount())
                 if t._ligne_de(r) is not None and t.item(r, c) and cle in sans_accents(t.item(r, c).text())]
        if not cases:
            self.lbl_info.setText(_TF('« {0} » est introuvable.', (self._cherche)))
            return
        suite = [x for x in cases if x > depart] or cases
        r, c = suite[0]
        t.setCurrentCell(r, c)
        t.scrollToItem(t.item(r, c), QAbstractItemView.ScrollHint.PositionAtCenter)
        self.lbl_info.setText(_TF('{0} résultat{1} — F3 : suivant', (len(cases)), ('s' if len(cases) > 1 else '')))

    def maj(self):
        """Boutons allumés, police, taille et barre de formule selon la case choisie."""
        t = self.t
        cd, l, col = t.case_courante()
        al = cd.get("al") or ("center" if col and col in "CDGJKLMNO" else "left")
        for b, v in ((self.btn_gauche, "left"), (self.btn_centre, "center"), (self.btn_droite, "right")):
            b.setChecked(l is not None and al == v)
        for b, cle in ((self.btn_gras, "b"), (self.btn_italique, "i"), (self.btn_souligne, "s"),
                       (self.btn_barre, "x")):
            b.setChecked(bool(cd.get(cle)))
        for w, val in ((self.choix_police, None), (self.choix_taille, None)):
            w.blockSignals(True)
        self.choix_police.setCurrentFont(QFont(cd.get("police") or "Verdana"))
        self.choix_taille.setCurrentText(str(cd.get("taille") or 8))
        for w in (self.choix_police, self.choix_taille):
            w.blockSignals(False)
        if l is not None and col:
            d = date.fromisoformat(l["date"])
            # 09/12 (demandé) : heure et lieu précisés, matin ou après-midi
            nom = {"A": _T('mois', 'month'), "B": _T('jour', 'day'), "C": _T('n°', 'no.'), "D": _T('heure matin', 'morning time'), "E": _T('matin'),
                   "F": _T('lieu matin', 'morning place'), "G": _T('heure après-midi', 'afternoon time'), "H": _T('après-midi', 'afternoon'),
                   "I": _T('lieu après-midi', 'afternoon place')}.get(col) or t.entete(col) or col
            if col in t.base.donnees.get("titres_colonnes", {}):     # titre renommé : le sien
                nom = t.entete(col) or col
            self.lbl_nom.setText(f"{nom} · {d.day:02d}/{d.month:02d}")
            it = t.currentItem()
            self.formule.setText(it.text() if it else "")
            self.formule.setEnabled(col in t.editables)
        else:
            self.lbl_nom.setText("")
            self.formule.setText("")
        self.lbl_info.setText(t.resume_selection())
        self.btn_zoom.setText(f"{round(t.zoom * 100)} %")


class LabelJumeau(QLabel):
    """Titre du mois : chaque texte est recopié dans son jumeau (barre du haut)."""

    def __init__(self, jumeau):
        super().__init__()
        self.jumeau = jumeau

    def setText(self, texte):
        super().setText(texte)
        self.jumeau.setText(texte)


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
        notes_ag.convertir_courses(dossier_app)
        super().__init__(dossier_app, style_bouton, style_jaune, avec_cases=True)
        signaux_categories().courses.connect(self._note_changee)

    def _note_changee(self):
        """Liste changée dans la note elle-même : différé, la section n'est pas refaite en plein clic."""
        QTimer.singleShot(0, self, self.maj)

    def maj(self):
        import notes_ag
        self._coches = notes_ag.produits_dans_liste(self.dossier_app)
        super().maj()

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
    d = {k: v for k, v in f.base.donnees.items() if k not in ("lignes", "annees", "largeurs")}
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
        """Catégories et produits sont déjà écrits à chaque changement ; reste le son."""
        self._ecrire_son()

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
        self._ecrire_son()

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
            etat += [notes_ag.lire_courses(self.dossier_app)["produits"],
                     notes_ag.produits_dans_liste(self.dossier_app),
                     [n.get("id") for n in notes_ag.lire_notes(self.dossier_app)]]      # tri α
        return etat

    def done(self, r):
        self._ecrire_son()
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
                           (_T('SEMAINES'), "semaines"), (_T('MOIS'), "mois")):
            self.choix_ouverture.addItem(texte, cle)
        self.choix_ouverture.setToolTip(_T("Vue affichée à chaque ouverture de l'agenda\nDernière vue utilisée : celle qui était affichée à la fermeture"
))
        self.choix_ouverture.setStyleSheet(STYLE_CHAMP_TABLEUR)
        self.choix_ouverture.setMinimumWidth(200)
        self.choix_ouverture.setMinimumHeight(self.choix_ouverture.sizeHint().height())
        self.choix_ouverture.wheelEvent = lambda e: e.ignore()   # la roulette fait défiler la fenêtre
        self.choix_ouverture.activated.connect(
            lambda _i: self.f.regler_ouverture(self.choix_ouverture.currentData()))
        lo.addWidget(self.choix_ouverture)
        lo.addStretch(1)
        lay.addLayout(lo)
        # ── [AGENDA-AFFICHAGE-JOURNEE] 12/12 (demandé) : heures des vues JOUR et SEMAINE ──
        lay.addSpacing(6)
        lay.addWidget(_barre_section(_T('AFFICHAGE DE LA JOURNÉE')))
        self.cb_toute_journee = QCheckBox(_T('Toute la journée (de 0 h à 24 h)'))
        self.cb_toute_journee.setToolTip(_T('Coché : les vues JOUR et SEMAINE montrent les 24 heures\nDécoché : seulement du début à la fin de journée choisis ci-dessous'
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
            cb.setToolTip(_T('Heure du haut de la grille') if cle == "debut" else _T('Heure du bas de la grille'))
            # 12/12 : liste déroulante illisible (blanc sur blanc, fond noir) avec le
            # style de la fenêtre : celui des listes du tableur, comme ailleurs
            cb.setStyleSheet(STYLE_CHAMP_TABLEUR)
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

    def _conges_saisis(self):
        """[AGENDA-CONGES-ANNUELS] nombre (virgule acceptée) ou vide ; un texte
        qui n'est pas un nombre est refusé et l'ancien chiffre revient."""
        t = self.ed_conges.text().strip().replace(",", ".")
        if t:
            try:
                v = float(t)
                if v < 0:
                    raise ValueError
            except ValueError:
                self.ed_conges.setText(fmt_nombre(self.f.base.conges_annuels()) or "")
                return
            v = int(v) if v.is_integer() else v
        else:
            v = None
        if v != self.f.base.conges_annuels():
            self.f.regler_conges(v)

    def _libelle_repos_saisi(self):
        """[AGENDA-LIBELLE-REPOS] enregistré seulement s'il a changé."""
        t = self.ed_libelle_repos.text().strip()
        if t != self.f.base.libelle_repos():
            self.f.regler_minical(libelle=t)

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
        choix.setStyleSheet(STYLE_CHAMP_TABLEUR)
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
            v = l["c"].get(c, {}).get("v")
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                s[c] += v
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
        lay.addLayout(lk)
        self.maj()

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
        cb.setStyleSheet(STYLE_CHAMP_TABLEUR)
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


# [VERSION-SANS-TABLEUR] 18/12 : aide de la barre du bas, selon que le TABLEUR est là ou non
AIDE_BAS_TABLEUR = (_T('Double-clic ou frappe = écrire · clic droit = ajouter une ligne, couleur, supprimer · Suppr = effacer · Ctrl+Z = annuler · enregistré tout seul'
))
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
            cartes.append((0 if rep_m else 1, self._carte_repos(rep_m, rep_a)))
        for l in lignes:
            carte = self._carte(l, l is sel, repos=rep_m or rep_a)
            if carte is not None:
                cle = 0 if any(_txt(l["c"], k) for k in "DEF") else 1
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
        # tableur) : bouton NOUVEL ÉVÈNEMENT, bouton TABLEUR du haut (même jour,
        # même ligne), clic droit du tableur et Répétition les remplacent.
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
        caches = set(self.f.base.donnees.get("colonnes_cachees", []))
        cols = [c for c, _n in COMPTEURS if c not in caches]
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
            nom = titre_colonne(self.f.base.donnees, col)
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
            idx.termine.connect(self._index_a_jour)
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

    def _index_a_jour(self, *_a):
        courrier = getattr(self.f, "_parent_courrier", None)
        garde = getattr(self, "_mails_gardes", None)
        fiche = getattr(self, "_fiche_affichee", None)
        if courrier is None or not garde or not fiche or not self.isVisible():
            return
        d = garde[0]
        try:
            nouveaux = self._marquer_lus(courrier.mails_du_jour(d), courrier)
        except Exception as e:
            print(f"[AGENDA-EMAILS-MAJ-AUTO] {e}")
            return
        if self._cles_mails(nouveaux) == self._cles_mails(garde[1]):
            return
        self._mails_gardes = (d, nouveaux)
        self._reafficher_emails()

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

    def _carte_repos(self, matin, apres):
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
        demis = ((True, _T('journée')),) if (matin and apres) else ((matin, _T('matin')), (apres, _T('après-midi')))
        for oui, nom in demis:
            if oui:
                v.addWidget(QLabel(f"<span style='color:white'>{nom}</span> "
                                   f"<span style='background:{bg};color:{fg}'>&nbsp;{ech_html(str(lib))}&nbsp;</span>"))
        return carte

    def _carte(self, l, choisie, repos=False):
        c = l["c"]
        couleur = next((c.get(k, {}).get("bg") for k in "EHDG" if c.get(k, {}).get("v")), None) \
            or c.get("E", {}).get("bg") or "#555555"
        carte = _Carte(lambda double=False, l=l: (self.f.aller_au_tableur(l["date"], l["id"]) if double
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
        def _demi(ch, ct, cl):
            return (_txt(c, ch), _txt(c, ct), _txt(c, cl),
                    c.get(ct, {}).get("bg"), c.get(ct, {}).get("fg"),
                    c.get(cl, {}).get("bg"), c.get(cl, {}).get("fg"))
        meme = _demi("D", "E", "F") == _demi("G", "H", "I") and any(_demi("D", "E", "F")[:3])
        demis = ((("D", "E", "F", _T('journée')),) if meme
                 else (("D", "E", "F", _T('matin')), ("G", "H", "I", _T('après-midi'))))
        for ch, ct, cl, nom in demis:
            h, t, lieu = _txt(c, ch), _txt(c, ct), _txt(c, cl)
            cloche = (cloche_du_son(l["ev"]["M" if ch == "D" else "A"].get("son"))
                      if rappel_a_venir(self.f.base, l, "M" if ch == "D" else "A") else "")   # [AGENDA-CLOCHE]
            if not (h or t or lieu):
                continue
            rien = False
            bg = c.get(ct, {}).get("bg") or c.get(cl, {}).get("bg") or "#555555"
            fg = (c.get(ct, {}).get("fg") or c.get(cl, {}).get("fg")
                  or ("#000000" if c.get(ct, {}).get("bg") or c.get(cl, {}).get("bg")
                      else couleur_texte_auto(bg)))     # [AGENDA-COULEUR-TEXTE]
            # [AGENDA-FICHE-SANS-DEMI] 13/12 (demandé) : avec un horaire, les heures
            # suffisent (plus de « matin » / « après-midi » devant) ; sans horaire, inchangé
            q = QLabel(("" if h else f"<span style='color:white'>{nom}</span> ")
                       + f"<span style='background:{bg};color:{fg}'>&nbsp;{cloche}{ech_html(h + ' ') if h else ''}{ech_html(str(t))}&nbsp;</span>"
                       + (f" · {ech_html(str(lieu))}" if lieu else ""))
            q.setWordWrap(True)
            v.addWidget(q)
        # [AGENDA-FICHE-TITRES-DATES] plus de compteurs dans la carte ; ligne
        # avec des compteurs seulement : pas de carte (None)
        cpt = any(isinstance(c.get(k, {}).get("v"), (int, float)) and c[k]["v"] for k, n in COMPTEURS)
        # [MODE-AGENDA] 17/12 (demandé) : agenda seul (TABLEUR caché), une ligne vide
        # n'a pas de carte : « Rien de prévu » s'affiche à la place
        # 17/12 (demandé, 2e) : plus jamais de carte « ligne du jour, rien d'écrit »,
        # même avec le TABLEUR affiché
        if rien and (cpt or l.get("jour") or TABLEUR_MASQUE):   # [AGENDA-FICHE-REPOS]
            carte.deleteLater()
            return None
        if rien:
            q = QLabel(_T("ligne du jour, rien d'écrit") if l.get("jour") else _T('ligne vide (couleurs seulement)'))
            q.setStyleSheet("color:white;")  # [AGENDA-FICHE-TOUT-BLANC]
            v.addWidget(q)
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
        caches = set(fenetre.base.donnees.get("colonnes_cachees", []))
        gc = QGridLayout()
        gc.setHorizontalSpacing(6)
        gc.setVerticalSpacing(5)
        k = 0
        for col, _ in COMPTEURS:
            if col in caches or COMPTEURS_MASQUES:      # [MODE-AGENDA]
                continue
            ed = QLineEdit()
            ed.setFixedWidth(70)
            ed.setToolTip(_T('Nombre pour ce compteur (ex. 1 = journée, 0,5 = demi-journée) ; vide = rien'))
            self.ed_calculs[col] = ed
            gc.addWidget(QLabel(titre_colonne(fenetre.base.donnees, col) + " :"), k // 3, (k % 3) * 2,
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
            self.ed_titre.setText(e_n["nom"] if e_n else titre_colonne(fenetre.base.donnees, compteur))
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

    def _valider(self):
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
        self.resultat = {"chemin": self.cb_agenda.currentData(), "titre": titre, "lieu": lieu,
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
        # [AGENDA-TAILLE-EVENEMENT] taille changée à la main = nouvelle taille par défaut
        if self._taille_choisie:
            self.f.taille_evenement = self.cb_taille.currentData()
        ecrire_son_agenda(self.f.dossier_app, {"actif": False,       # [AGENDA-SON] dernier fichier
                                               "chemin": self.ed_son.text().strip()})
        self.accept()


# ── [AGENDA-COMPTEURS-SANS-TABLEUR] 17/12/2026 (demandé) : les compteurs sans la
# vue TABLEUR. Les nombres restent rangés dans les colonnes de compteurs des
# lignes (rien ne change pour le tableur, l'export .xlsx ni le téléphone) :
#  - fiche du jour : clic sur un compteur = sa valeur pour ce jour, écrite sur la
#    ligne du jour (celle qui porte la date) ; les évènements gardent la leur ;
#  - carte du haut : clic = liste des jours comptés dans l'année, par mois.

# ── [MODE-AGENDA] 17/12/2026 (demandé) : le bouton MODE de COURRIER peut cacher
# la vue TABLEUR (SIMPLE la cache) et les onglets TÂCHES / NOTES. Caché = seul
# l'affichage change : un double-clic sur un jour ouvre alors la vue JOUR.
TABLEUR_MASQUE = False
COMPTEURS_MASQUES = False     # 17/12 (demandé) : case COMPTEURS du MODE


def _bulle_jour(annee=False):
    if TABLEUR_MASQUE:
        return _T('Clic : fiche du jour · double-clic : vue JOUR') + (_T(' de ce jour.') if annee else "")
    return _T('Clic : fiche du jour · double-clic : TABLEUR') + (_T(' sur ce jour.') if annee else "")


def _ligne_principale(base, d_iso):
    """La ligne qui porte la date du jour (la première sinon)."""
    lignes = base.lignes_jour(d_iso)
    for l in lignes:
        if l.get("jour"):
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
    for _ch, ct, cl in (DEMIS_COLS[x] for x in demis):
        t = _txt(l["c"], ct) or _txt(l["c"], cl)
        if t and t not in morceaux:
            morceaux.append(t)
    return " · ".join(morceaux)


def _valeur_num(l, col):
    v = l["c"].get(col, {}).get("v")
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


class FenetreValeurCompteur(QDialog):
    """Valeur d'un compteur pour un jour (fiche du jour)."""

    def __init__(self, fenetre, d_iso, col):
        super().__init__(fenetre)
        self.f, self.col = fenetre, col
        self.valeur = None
        d = date.fromisoformat(d_iso)
        nom = titre_colonne(fenetre.base.donnees, col)
        self.setWindowTitle(_TF('{0} : {1} {2} {3}', (nom), (d.day), (MOIS[d.month - 1].lower()), (d.year)))
        self.setWindowModality(Qt.WindowModality.WindowModal)
        self.setStyleSheet(FenetreEvenement.STYLE)
        self.setMinimumWidth(380)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 12, 14, 12)
        lay.setSpacing(8)
        princ = _ligne_principale(fenetre.base, d_iso)
        autres = [l for l in fenetre.base.lignes_jour(d_iso)
                  if l is not princ and _valeur_num(l, col)]
        lay.addWidget(QLabel(_TF('{0} du {1} {2} {3} {4} :', (nom), (JOURS[d.weekday()].lower()), (d.day), (MOIS[d.month - 1].lower()), (d.year)
)))
        self.ed = QLineEdit(fmt_nombre(_valeur_num(princ, col)) if princ else "")
        self.ed.setToolTip(_T('Un nombre (ex. 1, 0,5, 3,25) ; vide = rien'))
        self.ed.setMinimumHeight(self.ed.sizeHint().height())
        self.ed.selectAll()
        lay.addWidget(self.ed)
        if autres:
            det = "\n".join(f"  • {_resume_ligne(l, col) or _T('ligne sans titre')} : {fmt_nombre(_valeur_num(l, col))}"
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
        nom = titre_colonne(base.donnees, col)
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
            v = _valeur_num(l, col)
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
        # [AGENDA-DOSSIER] dossier AGENDAS ; on rouvre le dernier agenda utilisé
        preparer_dossier_agendas(dossier_app)
        dernier, self.recents = None, []
        self.taille_evenement = TAILLE_EVENEMENT_DEFAUT     # [AGENDA-TAILLE-EVENEMENT]
        try:
            with open(os.path.join(dossier_app, FICHIER_FENETRE), "r", encoding="utf-8") as f:
                reglages = json.load(f)
            dernier = reglages.get("fichier")
            self.recents = [c for c in reglages.get("recents", []) if isinstance(c, str)]
            t = reglages.get("taille_evenement")
            if isinstance(t, int) and 6 <= t <= 40:
                self.taille_evenement = t
        except Exception:
            pass
        self.base = BaseAgenda(dossier_app, dernier if dernier and os.path.exists(dernier) else None)
        appliquer_compteurs(self.base.donnees)       # [AGENDA-COMPTEURS-REGLABLES]
        self.noter_recent(self.base.chemin)
        self._maj_titre()
        self.vue = "tableur"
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
        # [AGENDA-BOUTONS-GAUCHE] 09/12 : AGENDA (vue classique), TABLEUR, COMPTEURS (bandeau)
        self.derniere_classique = "mois"
        self.compteurs_visibles = True
        self.nb_semaines = 4          # [AGENDA-SEMAINES]
        self.btn_agenda = self._bouton(_T('AGENDA'), self.style_bouton,
                                       lambda: self._changer_vue(self.derniere_classique))
        self.btn_agenda.setToolTip(_T('Vue agenda classique (la dernière utilisée : jour, semaine, mois ou année)'))
        lh.addWidget(self.btn_agenda)
        self.btns_vue = {}
        for cle, nom in (("tableur", _T('TABLEUR')), ("jour", _T('JOUR')), ("semaine", _T('SEMAINE')), ("semaines", _T('SEMAINES')),
                         ("mois", _T('MOIS')), ("annee", _T('ANNÉE'))):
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
        lh.addWidget(self.btns_vue["tableur"])
        self.btn_compteurs = self._bouton(_T('COMPTEURS'), self.style_bouton, self._basculer_compteurs)
        self.btn_compteurs.setToolTip(_T('Afficher ou cacher la ligne des compteurs'))
        lh.addWidget(self.btn_compteurs)
        # [AGENDA-NOUVEL-EVENEMENT] le jour choisi (ou affiché) par défaut
        # 17/12 (demandé) : « Nouvel évènement », comme sur le téléphone (avant : NOUVEAU)
        b = self._bouton(_T('Nouvel évènement'), self.style_jaune, lambda: self.nouvel_evenement())    # 12/12 (demandé)
        b.setToolTip(_T('Rendez-vous, évènement, vacances… visible dans toutes les vues'))
        lh.addWidget(b)
        lh.addStretch(1)
        for cle in ("jour", "semaine", "semaines", "mois", "annee"):
            lh.addWidget(self.btns_vue[cle])
        # 09/12 (demandé) : en plein écran, la barre du mois disparaît et le mois
        # monte ici, au centre, à la place de SEMAINE / MOIS / ANNÉE
        self.lbl_mois_haut = QLabel()
        self.lbl_mois_haut.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_mois_haut.setStyleSheet("color:#FFFFFF;font-family:Verdana;font-weight:bold;"
                                         "font-size:18px;letter-spacing:2px;border:none;padding:0 10px;")
        self.lbl_mois_haut.hide()
        # ◀ ▶ : année précédente / suivante (même mois), plein écran seulement
        self.btn_an_prec = self._bouton("◀", self.style_bouton, lambda: self.changer_annee(-1))
        self.btn_an_prec.setToolTip(_T('Année précédente (même mois)'))
        self.btn_an_suiv = self._bouton("▶", self.style_bouton, lambda: self.changer_annee(1))
        self.btn_an_suiv.setToolTip(_T('Année suivante (même mois)'))
        for b in (self.btn_an_prec, self.btn_an_suiv):
            b.hide()
        lh.addWidget(self.btn_an_prec)
        lh.addWidget(self.lbl_mois_haut)
        lh.addWidget(self.btn_an_suiv)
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
        # [AGENDA-PLEIN-ECRAN] masque les colonnes de gauche et de droite. TABLEUR en
        # plein écran : la barre du titre disparaît, le bouton (pour revenir) est ici.
        self.plein = False
        self.btn_plein_haut = self._bouton_plein()
        sp = self.btn_plein_haut.sizePolicy()
        sp.setRetainSizeWhenHidden(False)        # caché hors plein écran : pas de trou
        self.btn_plein_haut.setSizePolicy(sp)
        lh.addWidget(self.btn_plein_haut)
        lay.addWidget(haut)

        self.bande = QFrame()
        self.bande.setStyleSheet("QFrame{background:#222;border-bottom:1px solid #3a3a3a;}")
        externe = QHBoxLayout(self.bande)
        externe.setContentsMargins(10, 6, 10, 6)
        externe.setSpacing(8)
        # 09/12 : TABLEUR revenu en haut à gauche (le bandeau peut être caché)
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
        # de COURRIER (STYLE_BOUTON, 22 px). Vues agenda : à gauche, au-dessus de
        # « journée » ; TABLEUR : à droite, au-dessus d'APRÈS MIDI. Les deux gardent
        # leur place cachés, pour que le titre reste centré.
        self.btn_plein_g = self._bouton_plein()
        self.btn_plein_d = self._bouton_plein()
        lm.addWidget(self.btn_plein_g)
        self.lbl_periode = LabelJumeau(self.lbl_mois_haut)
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
        self.lbl_periode.setMinimumWidth(max(fm_t.horizontalAdvance(f"{m.upper()} 2088") + 2 * (len(m) + 5)
                                             for m in MOIS) + 40)
        lm.addStretch(1)
        lm.addWidget(self.btn_per_prec)
        lm.addSpacing(14)
        lm.addWidget(self.lbl_periode)
        lm.addSpacing(14)
        lm.addWidget(self.btn_per_suiv)
        lm.addStretch(1)
        # 10/12 : nuanciers retirés d'ici ; ils sont dans les barres de TABLEUR (plein écran)
        lm.addWidget(self.btn_plein_d)
        # la fiche de droite fait 340 px (la colonne de gauche 290) : le bouton de
        # droite tombe au bord du tableur ; 6 px d'air, compensés à gauche.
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
        self.v_tableur = VueTableur(self.base)
        self.v_tableur.modifie.connect(self._donnees_modifiees)
        self.v_tableur.annee_voisine.connect(lambda sens: self.changer_annee(sens, 1 if sens > 0 else 12, roulette=True))
        self.v_tableur.ligne_choisie.connect(lambda d, lid: self.selectionner(d, lid))
        self.v_tableur.mois_visible.connect(self._mois_defile)
        # Barres de TABLEUR autour du tableur, visibles en plein écran seulement
        self.barres = BarresTableur(self, self.v_tableur)
        self.conteneur_tableur = QWidget()
        lt = QVBoxLayout(self.conteneur_tableur)
        lt.setContentsMargins(0, 0, 0, 0)
        lt.setSpacing(0)
        lt.addWidget(self.barres.haut)
        lt.addWidget(self.v_tableur, 1)
        lt.addWidget(self.barres.bas)
        for touches, action in (("Ctrl+C", self.v_tableur.copier), ("Ctrl+X", self.v_tableur.couper),
                                ("Ctrl+V", self.v_tableur.coller), ("Ctrl+Y", self.retablir),
                                ("Ctrl+G", lambda: self.v_tableur.basculer_style("b")),
                                ("Ctrl+I", lambda: self.v_tableur.basculer_style("i")),
                                ("Ctrl+U", lambda: self.v_tableur.basculer_style("s")),
                                ("Ctrl+K", self.v_tableur.lien),
                                ("F3", lambda: self.barres.rechercher(suivant=True))):
            QShortcut(QKeySequence(touches), self.v_tableur, action,
                      context=Qt.ShortcutContext.WidgetShortcut)
        self.v_semaine = VueSemaine(self.base)
        self.scroll_semaine = QScrollArea()
        self.scroll_semaine.setWidgetResizable(True)
        self.scroll_semaine.setWidget(self.v_semaine)
        self.scroll_semaine.setStyleSheet("QScrollArea{border:none;background:#1e1e1e;}")
        # [AGENDA-JOUR] vue d'un jour sur 24 h
        self.v_jour = VueJour(self.base)
        self.scroll_jour = QScrollArea()
        self.scroll_jour.setWidgetResizable(True)
        self.scroll_jour.setWidget(self.v_jour)
        self.scroll_jour.setStyleSheet("QScrollArea{border:none;background:#1e1e1e;}")
        self.v_jour.barre = self.scroll_jour.verticalScrollBar()
        self.v_mois = VueMois(self.base)
        self.v_annee = VueAnnee(self.base)
        self.v_semaines = VueSemaines(self.base)
        self.v_semaine.barre = self.scroll_semaine.verticalScrollBar()
        for v in (self.v_jour, self.v_semaine, self.v_semaines, self.v_mois, self.v_annee):
            v.decaler.connect(self._decaler)          # [AGENDA-ROULETTE-VUES]
            v.aller.connect(self.aller_au_tableur)
            v.choisi.connect(lambda d, lid: self.selectionner(d, lid))
            v.supprimer.connect(self.supprimer_evenement)   # [AGENDA-SUPPR-EVENEMENT]
            v.supprimer_serie.connect(self.supprimer_serie)  # [AGENDA-SUPPR-SERIE]
            v.modifier.connect(self.modifier_evenement)     # [AGENDA-MODIFIER-EVENEMENT]
            v.nouveau.connect(lambda d, mn: self.nouvel_evenement(d, heure=mn))   # [AGENDA-NOUVEAU-CRENEAU]
            v.nouveau_compteur.connect(lambda d, mn, c: self.nouvel_evenement(d, heure=mn, compteur=c))
        for w in (self.conteneur_tableur, self.scroll_jour, self.scroll_semaine, self.v_semaines, self.v_mois, self.v_annee):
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
        aide = QLabel(AIDE_BAS_TABLEUR)
        aide.setStyleSheet("color:#F3D6D6;")
        self.lbl_aide_bas = aide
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
        # [AGENDA-FLECHES-CLAVIER] 10/12 (demandé) : ← → = jour, semaine, mois ou
        # année d'avant / d'après, comme ◀ ▶ ; un raccourci de fenêtre, pour marcher
        # même quand un bouton a le clavier. Les zones de saisie gardent leurs flèches
        # (elles prennent la touche avant le raccourci) ; dans TABLEUR, les raccourcis
        # sont éteints (rafraichir) : les flèches déplacent la case comme avant.
        self.raccourcis_fleches = []
        for touche, sens in ((Qt.Key.Key_Left, -1), (Qt.Key.Key_Right, 1)):
            self.raccourcis_fleches.append(
                QShortcut(QKeySequence(touche), self, lambda s=sens: self._fleche_clavier(s)))
        self._minuterie = QTimer(self)
        self._minuterie.timeout.connect(self._tic)
        self._minuterie.start(60 * 1000)
        self._restaurer_geometrie()
        self.appliquer_mode(rafraichir=False)        # [MODE-AGENDA]
        self.rafraichir(d_iso=self.cur.isoformat())
        if not self.base.lignes:
            if VERSION_UTILISATEURS:
                # [VERSION-SANS-TABLEUR] agenda vierge : l'année en cours, sans question
                self.base.creer_annee(date.today().year)
                self.base.enregistrer()
                self.rafraichir(d_iso=self.cur.isoformat())
            else:
                QTimer.singleShot(200, self._premier_import)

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

    TOUCHES_DEFILEMENT = (Qt.Key.Key_Up, Qt.Key.Key_Down, Qt.Key.Key_PageUp, Qt.Key.Key_PageDown)

    def keyPressEvent(self, e):
        if e.key() == Qt.Key.Key_Escape:
            return   # Échap ne ferme pas l'agenda (il annule seulement une saisie en cours)
        # 09/12 : ↑ ↓ Page↑ Page↓ font défiler le tableur même s'il n'a pas le clavier
        # [AGENDA-TOUCHE-BOUCLE] 11/12 : si le tableur refuse la touche (bord
        # atteint…), elle remontait ici et repartait vers lui sans fin → plantage
        # (stack overflow). Un seul renvoi, et la touche est consommée.
        if (self.vue == "tableur" and e.key() in self.TOUCHES_DEFILEMENT
                and not getattr(self, "_renvoi_touche", False)):
            self._renvoi_touche = True
            try:
                self.v_tableur.setFocus()
                QApplication.sendEvent(self.v_tableur, e)
            finally:
                self._renvoi_touche = False
            e.accept()
            return
        if getattr(self, "_renvoi_touche", False):
            e.accept()
            return
        super().keyPressEvent(e)

    def _fleche_clavier(self, sens):
        """[AGENDA-FLECHES-CLAVIER] ← → : période d'avant / d'après hors TABLEUR."""
        if self.vue != "tableur":
            self._decaler(sens)

    def _maj_titre(self):
        """Nom de l'agenda ouvert dans la barre de titre ; « externe » s'il est hors d'AGENDAS."""
        b = self.base
        ou = "" if b.interne() else _TF('  (externe : {0})', (os.path.dirname(os.path.abspath(b.chemin))))
        self.setWindowTitle(_TF('AGENDA — {0}{1}', (b.nom), (ou)))

    def changer_agenda(self, chemin):
        """Ouvre un autre agenda .json dans la même fenêtre."""
        if getattr(self.base, "ecrit", False):
            self.base.copier_sauvegarde()      # l'agenda quitté : copie de son état final
        self.base.ouvrir(chemin)
        appliquer_compteurs(self.base.donnees)       # [AGENDA-COMPTEURS-REGLABLES]
        self.noter_recent(chemin)
        self._maj_titre()
        self.v_tableur.appliquer_colonnes()
        self.v_tableur.an = None
        if self.fen_categories is not None:
            self.fen_categories._etat_ouverture = None   # autre agenda : rien à annoncer
            self.fen_categories.close()
        if self.fen_compteurs is not None and self.fen_compteurs.isVisible():
            self.fen_compteurs.noter_etat_reglages()
        self._maj_bouton_categories()
        self.rafraichir(d_iso=self.cur.isoformat())

    # ── [AGENDA-SYNCHRO-OUVERT] 17/12/2026 (demandé) : synchro avec le téléphone fenêtre ouverte,
    # comme MACROS (18/11). Avant, elle était refusée : la fenêtre garde l'agenda en mémoire et sa
    # sauvegarde suivante aurait écrasé ce qui venait du téléphone. Maintenant COURRIER appelle
    # enregistrer_pour_synchro (case en cours validée) avant la fusion, relire_apres_synchro après.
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
        t = self.v_tableur
        if t.state() == QAbstractItemView.State.EditingState:
            ed = QApplication.focusWidget()
            if ed is not None and t.isAncestorOf(ed):
                try:
                    t.commitData(ed)          # la case en cours de saisie est validée et enregistrée
                    t.closeEditor(ed, QAbstractItemDelegate.EndEditHint.NoHint)
                except Exception as e:
                    print(f"[AGENDA-SYNCHRO-OUVERT] case en cours non validée : {e}")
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
        t = self.v_tableur
        if t.state() == QAbstractItemView.State.EditingState:
            ed = QApplication.focusWidget()
            if ed is not None and t.isAncestorOf(ed):
                t.closeEditor(ed, QAbstractItemDelegate.EndEditHint.RevertModelCache)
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
        avant = list(t.cols)
        t.appliquer_colonnes()
        if self.vue == "tableur" and t._lignes:
            if t.cols != avant:
                t.afficher(t.an, t.mois)
            t.recharger()                     # même défilement, même sélection
            self._compteurs()
            self.fiche.afficher(self.sel_date, self.sel_id)
            self.barres.maj()
        else:
            self.rafraichir()
        self.lbl_bas.setText(_T('Synchro avec le téléphone : agenda mis à jour'))

    def _fichier_fenetre(self):
        return os.path.join(self.dossier_app, FICHIER_FENETRE)

    def _restaurer_geometrie(self):
        self.ouverture = ""              # [AGENDA-OUVERTURE] "" = dernière vue utilisée
        try:
            with open(self._fichier_fenetre(), "r", encoding="utf-8") as f:
                g = json.load(f)
            if g.get("ouverture") in self.VUES_OUVERTURE:
                self.ouverture = g["ouverture"]
            self.resize(int(g["l"]), int(g["h"]))
            self.move(int(g["x"]), int(g["y"]))
            if g.get("max"):
                QTimer.singleShot(0, self.showMaximized)
            self.vue = g.get("vue", "tableur")
            self.derniere_classique = g.get("classique", "mois")
            self.compteurs_visibles = g.get("compteurs", True)
            self.nb_semaines = max(2, min(8, int(g.get("nb_semaines", 4))))
        except Exception:
            self.resize(1500, 900)
        if self.ouverture:
            self.vue = self.derniere_classique = self.ouverture

    # [AGENDA-OUVERTURE] 19/12/2026 (demandé) : vue affichée à l'ouverture, choisie dans
    # RÉGLAGES. Gardée avec la taille de la fenêtre (pas dans l'agenda : pas de Ctrl+Z ; synchro : reglages_pour_tel)
    VUES_OUVERTURE = ("jour", "semaine", "semaines", "mois")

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
                           "classique": self.derniere_classique,
                           "compteurs": self.compteurs_visibles,
                           "nb_semaines": self.nb_semaines,
                           "ouverture": self.ouverture,          # [AGENDA-OUVERTURE]
                           "fichier": self.base.chemin,
                           "recents": self.recents[:NB_RECENTS],
                           "taille_evenement": self.taille_evenement}, f)
        except Exception:
            pass

    def noter_recent(self, chemin):
        """Derniers agendas ouverts (le plus récent en tête), pour OUVRIR ▲."""
        cle = os.path.normcase(os.path.abspath(chemin))
        self.recents = [chemin] + [c for c in self.recents if os.path.normcase(os.path.abspath(c)) != cle]
        del self.recents[NB_RECENTS:]

    # ── navigation ──
    def _changer_vue(self, cle):
        """Même jour et même ligne choisis d'une vue à l'autre."""
        self.vue = cle
        if cle != "tableur":
            self.derniere_classique = cle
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
        self.vue = self.derniere_classique = "semaines"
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
        """AGENDA allumé pour semaine/mois/année, COMPTEURS allumé quand le bandeau est visible."""
        self.bande.setVisible(self.compteurs_visibles and not COMPTEURS_MASQUES)   # [MODE-AGENDA]
        self.btn_compteurs.setStyleSheet(self.style_or if self.compteurs_visibles else self.style_bouton)
        self.btn_agenda.setStyleSheet(self.style_or if self.vue != "tableur" else self.style_bouton)

    def _basculer_plein(self):
        self.plein = not self.plein
        self._appliquer_plein()

    def _appliquer_plein(self):
        """Plein écran : colonnes de gauche et de droite cachées, dans toutes les vues
        (12/12, avant : TABLEUR seul). Les barres de TABLEUR, seulement dans TABLEUR."""
        tableur = self.vue == "tableur"
        self.gauche.setVisible(not self.plein)
        self.fiche.setVisible(not self.plein)
        # [AGENDA-PLEIN-ECRAN] 12/12 (demandé) : toujours rouge, même actif
        for b in (self.btn_plein_g, self.btn_plein_d, self.btn_plein_haut):
            b.setText(_T('  Quitter plein écran  ') if self.plein else _T('  Plein écran  '))
            b.setStyleSheet(self.style_bouton)
            b.setToolTip(_T('Quitter le plein écran (les colonnes de gauche et de droite reviennent)')
                         if self.plein else
                         _T('Plein écran : cache le calendrier de gauche et la fiche de droite'))
        # 12/12 (demandé) : à droite d'AUJOURD'HUI dans toutes les vues, TABLEUR compris.
        # Celui de droite reste toujours caché : il ne sert qu'à garder le titre centré.
        self.btn_plein_g.setVisible(True)
        self.btn_plein_d.setVisible(False)
        plein = self.plein and tableur
        self.btn_plein_haut.setVisible(plein)
        # plein écran = les barres de TABLEUR (double barre en haut, barre simple
        # en bas) ; la barre rouge du bas de l'agenda s'efface
        self.barres.haut.setVisible(plein)
        self.barres.bas.setVisible(plein)
        self.barre_rouge.setVisible(not plein)
        # 09/12 (demandé) : en plein écran, ni AUJOURD'HUI ni SEMAINE / MOIS / ANNÉE ;
        # AUJOURD'HUI garde sa place pour que le titre du mois reste centré
        for b in (self.btn_aujourdhui, self.btn_aujourdhui_d):
            sp = b.sizePolicy()
            sp.setRetainSizeWhenHidden(True)
            b.setSizePolicy(sp)
            b.setVisible(not plein)
        for cle in ("jour", "semaine", "semaines", "mois", "annee"):
            self.btns_vue[cle].setVisible(not plein)
        self.barre_mois.setVisible(not plein)        # ligne devenue vide : supprimée
        self.lbl_mois_haut.setVisible(plein)         # le mois monte dans la barre du haut
        self.btn_an_prec.setVisible(plein)
        self.btn_an_suiv.setVisible(plein)
        if plein:
            self.barres.maj()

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
        """Roulette dans le tableur : titre, compteurs et mini-calendrier suivent
        le mois au milieu de l'écran, sans recharger le tableur."""
        if self.vue != "tableur" or (an, mois) == (self.cur.year, self.cur.month):
            return
        self.cur = date(an, mois, min(self.cur.day, calendar.monthrange(an, mois)[1]))
        self.lbl_periode.setText(f"{MOIS[mois - 1]} {an}")
        self._compteurs()
        sel = date.fromisoformat(self.sel_date) if self.sel_date else None
        self.gauche.cal.afficher(self.cur, sel)
        self._maj_bouton_aujourdhui()

    def annee_existe(self, an):
        prefixe = f"{an}-"
        return any(l["date"].startswith(prefixe) for l in self.base.lignes)

    def changer_annee(self, sens, mois=None, roulette=False):
        """◀ ▶ du titre, ou roulette au bout de l'année : l'année d'à côté."""
        an = self.cur.year + sens
        if not self.annee_existe(an):
            msg = (_TF("Pas d'année {0} dans cet agenda", (an))
                   + (_T(' : NOUVEAU ▾ → Année suivante pour la créer') if sens > 0 else ""))
            self.barres.lbl_info.setText(msg)
            self.lbl_bas.setText(msg)
            return
        self.aller_au_mois(an, mois or self.cur.month)
        if roulette and sens < 0:            # on remonte : arrivée en bas de décembre
            vsb = self.v_tableur.verticalScrollBar()
            vsb.setValue(vsb.maximum())
        self.barres.lbl_info.setText("")

    def aller_au_mois(self, an, mois):
        """Flèches (ou menu des mois) du mini-calendrier : l'agenda suit,
        en gardant le même numéro de jour quand il existe dans ce mois."""
        if (an, mois) == (self.cur.year, self.cur.month):
            return
        jour = min(self.cur.day, calendar.monthrange(an, mois)[1])
        self.cur = date(an, mois, jour)
        self.rafraichir()

    def aller_au_tableur(self, d_iso, ligne_id=None):
        self.cur = date.fromisoformat(d_iso)
        # [MODE-AGENDA] tableur caché par le MODE de COURRIER : la vue JOUR à la place
        self.vue = "jour" if TABLEUR_MASQUE else "tableur"
        if self.vue == "jour":
            self.derniere_classique = "jour"
        self.rafraichir(ligne_id=ligne_id, d_iso=d_iso)

    def appliquer_mode(self, rafraichir=True):
        """[MODE-AGENDA] 17/12/2026 (demandé) : TABLEUR, TÂCHES et NOTES cachés
        ou affichés selon le bouton MODE de COURRIER."""
        global TABLEUR_MASQUE, COMPTEURS_MASQUES
        courrier = getattr(self, "_parent_courrier", None)
        try:
            caches = set(courrier.elements_caches_mode()) if hasattr(courrier, "elements_caches_mode") else set()
        except Exception:
            caches = set()
        TABLEUR_MASQUE = "tableur" in caches
        self.btns_vue["tableur"].setVisible(not TABLEUR_MASQUE)
        if hasattr(self, "lbl_aide_bas"):
            self.lbl_aide_bas.setText(AIDE_BAS_AGENDA if TABLEUR_MASQUE else AIDE_BAS_TABLEUR)
        # 17/12 (demandé) : agenda seul → export caché chez l'auteur ; [VERSION-SANS-TABLEUR]
        # 18/12 (demandé) : version des utilisateurs (pas de tableur du tout) → l'export reste
        self.btn_export.setVisible(not TABLEUR_MASQUE or "sans_tableur" in caches)
        # compteurs cachés : bouton COMPTEURS, cartes du haut, rubrique de la fiche
        # du jour et champs de la fenêtre Évènement (les nombres restent enregistrés)
        COMPTEURS_MASQUES = "compteurs" in caches
        self.btn_compteurs.setVisible(not COMPTEURS_MASQUES)
        self._maj_boutons_gauche()
        self.gauche.onglets_caches = caches & {"taches", "notes"}
        if TABLEUR_MASQUE and self.vue == "tableur":
            self.vue = self.derniere_classique if self.derniere_classique != "tableur" else "mois"
        if rafraichir:
            self.rafraichir(ligne_id=self.sel_id, d_iso=self.sel_date)

    @_maj_d_un_coup()
    def rafraichir(self, ligne_id=None, d_iso=None):
        if d_iso:
            self.sel_date, self.sel_id = d_iso, ligne_id
        for v in (self.v_jour, self.v_semaine, self.v_semaines, self.v_mois, self.v_annee):
            v.sel_date, v.sel_id = self.sel_date, self.sel_id
        for r in getattr(self, "raccourcis_fleches", ()):   # [AGENDA-FLECHES-CLAVIER]
            r.setEnabled(self.vue != "tableur")
        for cle, b in self.btns_vue.items():
            b.setStyleSheet(self.style_or if cle == self.vue else self.style_bouton)
        c = self.cur
        if self.vue == "tableur":
            self.lbl_periode.setText(f"{MOIS[c.month - 1]} {c.year}")
            self.v_tableur.afficher(c.year, c.month, ligne_id=ligne_id, d_iso=d_iso)
            self.pile.setCurrentWidget(self.conteneur_tableur)
            self.v_tableur.setFocus()
        elif self.vue == "jour":                  # [AGENDA-JOUR]
            self.lbl_periode.setText(f"{JOURS[c.weekday()].upper()} {c.day} {MOIS[c.month - 1]} {c.year}")
            self.v_jour.afficher(c)
            self.pile.setCurrentWidget(self.scroll_jour)
            # tout tient d'habitude ; sinon (petit écran) on arrive sur 7 h
            QTimer.singleShot(0, lambda: self.scroll_jour.verticalScrollBar().setValue(
                int(VueJour.TETE + self.v_jour.hauteur_tj
                    + max(0, 7 - self.v_jour.H0) * self.v_jour._px() - 10)))
        elif self.vue == "semaine":
            lundi = c - timedelta(days=c.weekday())
            dim = lundi + timedelta(6)
            self.lbl_periode.setText(f"{lundi.day} – {dim.day} {MOIS[dim.month - 1]} {dim.year}")
            self.v_semaine.afficher(lundi)
            self.pile.setCurrentWidget(self.scroll_semaine)
            QTimer.singleShot(0, lambda: self.scroll_semaine.verticalScrollBar().setValue(
                int(VueSemaine.TETE + self.v_semaine.hauteur_tj
                    + max(0, 7 - self.v_semaine.H0) * self.v_semaine._px() - 10)))   # [AGENDA-SEMAINE-24H] petit écran : 7 h
        elif self.vue == "semaines":
            # [AGENDA-SEMAINES] on garde le même début tant que le jour choisi
            # reste dans les semaines affichées (pas de saut à chaque clic)
            n = self.nb_semaines
            lundi = c - timedelta(days=c.weekday())
            deb = getattr(self.v_semaines, "debut", None)
            if deb and getattr(self.v_semaines, "nb", 0) == n and deb <= c < deb + timedelta(7 * n):
                lundi = deb
            fin = lundi + timedelta(7 * n - 1)
            an_deb = f" {lundi.year}" if lundi.year != fin.year else ""
            self.lbl_periode.setText(f"{lundi.day} {MOIS[lundi.month - 1]}{an_deb} – "
                                     f"{fin.day} {MOIS[fin.month - 1]} {fin.year}")
            self.btns_vue["semaines"].setText(_TF('{0} SEMAINES', (n)))
            self.v_semaines.afficher(lundi, n)
            self.pile.setCurrentWidget(self.v_semaines)
        elif self.vue == "mois":
            self.lbl_periode.setText(f"{MOIS[c.month - 1]} {c.year}")
            self.v_mois.afficher(c.year, c.month)
            self.pile.setCurrentWidget(self.v_mois)
        else:
            self.lbl_periode.setText(str(c.year))
            self.v_annee.afficher(c.year)
            self.pile.setCurrentWidget(self.v_annee)
        # [AGENDA-FLECHES-TITRE]
        nom = {"jour": _T('Jour'), "semaine": _T('Semaine'), "semaines": _T('Semaine'), "mois": _T('Mois'),
               "annee": _T('Année')}.get(self.vue)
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
        elif self.vue == "mois":          # 09/12 (demandé) : le mois aussi
            self.gauche.cal.periode = (date(c.year, c.month, 1), calendar.monthrange(c.year, c.month)[1])
        else:
            self.gauche.cal.periode = None
        self.gauche.maj()
        self.fiche.afficher(self.sel_date, self.sel_id)
        self._maj_bouton_categories()

    def _donnees_modifiees(self):
        d, lid = self.v_tableur.selection()
        if d:
            self.sel_date, self.sel_id = d, lid
        self._compteurs()
        self.fiche.afficher(self.sel_date, self.sel_id)

    # ── sélection (clic dans une vue, une carte, le mini-calendrier) ──
    def selectionner(self, d_iso, lid=None, naviguer=False):
        self.sel_date, self.sel_id = d_iso, lid
        self.cur = date.fromisoformat(d_iso)
        if naviguer:
            self.rafraichir(ligne_id=lid, d_iso=d_iso)
            return
        if self.vue == "tableur" and lid is not None:
            d_tab, lid_tab = self.v_tableur.selection()
            if lid_tab != lid:
                self.v_tableur.afficher(self.cur.year, self.cur.month, ligne_id=lid)
        for v in (self.v_jour, self.v_semaine, self.v_semaines, self.v_mois, self.v_annee):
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
        k = next((e for e in liste if e["col"] == "K"), None)      # l'ancien réglage suit (export .xlsx)
        d.setdefault("conges", {})["annuel"] = k.get("total") if k else None
        appliquer_compteurs(d)
        self.v_tableur.appliquer_colonnes()
        if self.vue == "tableur" and self.v_tableur.an:
            self.v_tableur.afficher(self.v_tableur.an, self.v_tableur.mois)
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
        d = self.base.donnees
        if col in COLONNES:
            titres = d.setdefault("titres_colonnes", {})
            if nom == ENTETES[COLONNES.index(col)]:
                titres.pop(col, None)
            else:
                titres[col] = nom
        else:
            for c in d.get("colonnes_sup", []):
                if c["id"] == col:
                    c["titre"] = nom
        liste = compteurs_de(d)
        for x in liste:
            if x["col"] == col:
                x["nom"] = nom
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
        d = self.base.donnees
        liste = compteurs_de(d)
        sup = d.setdefault("colonnes_sup", [])
        n = 1
        while any(c["id"] == f"S{n}" for c in sup):
            n += 1
        cid = f"S{n}"
        sup.append({"id": cid, "titre": nom, "compteur": True})
        ordre = list(self.v_tableur.cols)           # après le dernier compteur
        pos = max((i for i, c in enumerate(ordre) if c in COLS_COMPTEURS), default=len(ordre) - 1) + 1
        ordre.insert(pos, cid)
        d["ordre_colonnes"] = ordre
        pris = {e["bg"].upper() for e in liste}
        bg = next((c for c in COULEURS_NOUVEAUX if c not in pris), COULEURS_NOUVEAUX[0])
        liste.append({"col": cid, "nom": nom, "bg": bg, "fg": texte_sur(bg)})
        self._enregistrer_compteurs(liste)

    def supprimer_compteur(self, col):
        e = next((x for x in compteurs_de(self.base.donnees) if x["col"] == col), None)
        if e is None:
            return
        if QMessageBox.question(self._fen_cpt(), _T('COMPTEURS'),
                                _TF("Supprimer le compteur « {0} » ?\n\nSa colonne et tous ses nombres, sur toutes les années, sont effacés (Ctrl+Z dans l'agenda pour les retrouver).", (e['nom'])
)) \
                != QMessageBox.StandardButton.Yes:
            return
        self.base.memoriser(self.cur.year, self.cur.month, tout=True)
        d = self.base.donnees
        liste = compteurs_de(d)
        retirer_colonne_compteur(d, self.base.lignes, col)
        self._enregistrer_compteurs([x for x in liste if x["col"] != col])

    def regler_conges(self, annuel):                   # [AGENDA-CONGES-ANNUELS]
        self.base.memoriser(self.cur.year, self.cur.month)
        self.base.regler_conges(annuel)
        self._apres_categories()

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
                    _TF("{0} case{1} de l'agenda {2} la couleur de cette catégorie.\n\nLes recolorer aussi avec la nouvelle couleur ?\n(Non : seule la catégorie change de couleur)", (n), ('s' if n > 1 else ''), (_T('ont') if n > 1 else 'a')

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
        """[AGENDA-REGLAGES-COMPTEURS] ▲ ▼ : ordre des cartes (pas celui des colonnes du tableur)."""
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
            if l_anc is not None and not any(_txt(l_anc["c"], col) for col in "EFHI"):
                _ecrire_calculs(l_anc, dict.fromkeys(ev["calculs"]))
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
        places = placer_evenement(base, ev, jours)
        # [AGENDA-CALCULS-EVENEMENT] les calculs suivent l'évènement
        if (ligne_ancienne is not None and ligne_ancienne["id"] not in {lid for _, lid in places}
                and not any(_txt(ligne_ancienne["c"], col) for col in "EFHI")):
            _ecrire_calculs(ligne_ancienne, dict.fromkeys(ev["calculs"]))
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
        if (ligne_ancienne is not None and not ligne_ancienne.get("jour")
                and ligne_ancienne["id"] not in {lid for _, lid in places}
                and not any(_txt(ligne_ancienne["c"], col) for col in "EFHI")):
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
        _, ct, cl = DEMIS_COLS[demi]
        ev = dict(ev, titre=_txt(l["c"], ct), lieu=_txt(l["c"], cl),
                  fg_case=l["c"].get(ct, {}).get("fg") or l["c"].get(cl, {}).get("fg"),
                  desc=(l.get("ev") or {}).get(demi, {}).get("desc", ""),
                  desc_plage=bool((l.get("ev") or {}).get(demi, {}).get("desc_plage")),
                  taille=(l.get("ev") or {}).get(demi, {}).get("taille"),
                  calculs={col: _nombre_demi(l, demi, col) or None for col, _ in COMPTEURS})
        self.nouvel_evenement(ev["date"], ancien=ev)

    def supprimer_evenement(self, ev):
        """[AGENDA-SUPPR-EVENEMENT] 10/12 : croix ou clic droit dans SEMAINE,
        JOUR, SEMAINES, MOIS. 10/12 (demandé) : le tableur suit — la moitié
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
        ligne_vide = not any(_txt(l["c"], col) for col in "EFHI")     # une heure seule ne compte pas
        if ligne_vide:
            _ecrire_calculs(l, {col: None for col, _ in COMPTEURS})
            if not l.get("jour"):
                self.base.supprimer(l)
        self.base.enregistrer()
        self.rafraichir(ligne_id=l["id"] if l.get("jour") or not ligne_vide else None, d_iso=l["date"])
        nom = ev["titre"] or ev["lieu"]
        self.lbl_bas.setText(_TF('Évènement « {0} » supprimé (Ctrl+Z pour annuler)', (nom)))

    def supprimer_serie(self, ev):
        """[AGENDA-SUPPR-SERIE] 10/12 (demandé) : clic droit « Supprimer toute la
        série » ; toutes les dates de l'évènement répété (même numéro de série)
        sont vidées comme par la croix, après confirmation. Un seul Ctrl+Z."""
        serie = ev.get("serie")
        if not serie:
            return
        cases = [(l, demi) for l in list(self.base.lignes)
                 for demi, infos in (l.get("ev") or {}).items()
                 if isinstance(infos, dict) and infos.get("serie") == serie]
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
            if not any(_txt(l["c"], col) for col in "EFHI"):
                _ecrire_calculs(l, {col: None for col, _ in COMPTEURS})
                if not l.get("jour"):
                    self.base.supprimer(l)
        self.base.enregistrer()
        self.rafraichir(ligne_id=None, d_iso=ev.get("date"))
        self.lbl_bas.setText(_TF('Série « {0} » supprimée : {1} date(s) (Ctrl+Z pour annuler)', (nom), (len(dates))))

    def annuler(self):
        if self.v_tableur.state() == QAbstractItemView.State.EditingState:
            return
        prefixe = self.base.annuler()
        if prefixe is None:
            self.lbl_bas.setText(_T('Rien à annuler'))
            return
        self._apres_annulation(prefixe)
        self.lbl_bas.setText(_T('Dernière modification annulée'))

    def retablir(self):
        """RÉTABLIR (Ctrl+Y) : refait ce que Ctrl+Z a défait."""
        if self.v_tableur.state() == QAbstractItemView.State.EditingState:
            return
        prefixe = self.base.retablir()
        if prefixe is None:
            self.lbl_bas.setText(_T('Rien à rétablir'))
            return
        self._apres_annulation(prefixe)
        self.lbl_bas.setText(_T('Modification rétablie'))

    def _apres_annulation(self, prefixe):
        appliquer_compteurs(self.base.donnees)       # [AGENDA-COMPTEURS-REGLABLES]
        if self.fen_categories is not None and self.fen_categories.isVisible():
            QTimer.singleShot(0, self.fen_categories.maj)      # [AGENDA-REPOS] cases à jour
        if prefixe.startswith("__"):          # annulation de toutes les lignes (colonne)
            an, mois = self.cur.year, self.cur.month
        else:
            an, mois = int(prefixe[:4]), int(prefixe[5:7])
        avant = list(self.v_tableur.cols)
        self.v_tableur.appliquer_colonnes()
        if self.vue == "tableur" and self.v_tableur._lignes:
            # même année dans le tableur : on reste où l'on était
            if self.v_tableur.cols != avant:
                self.v_tableur.afficher(self.v_tableur.an, self.v_tableur.mois)
            self.v_tableur.recharger()
            self._compteurs()
            self.fiche.afficher(self.sel_date, self.sel_id)
            self.barres.maj()
            return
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
        if _valeur_num(l, col) == dlg.valeur:
            return
        d = date.fromisoformat(d_iso)
        self.base.memoriser(d.year, d.month)
        cd = l["c"].setdefault(col, {})
        if dlg.valeur is None:
            cd.pop("v", None)
        else:
            cd["v"] = dlg.valeur
            cd.setdefault("b", 1)          # comme une saisie dans le tableur
        self.base.enregistrer()
        self.rafraichir(ligne_id=self.sel_id, d_iso=d_iso)
        nom = titre_colonne(self.base.donnees, col)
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
        # passage à minuit, agenda ouvert : on redessine pour que l'or passe au nouveau jour,
        # sauf pendant une saisie dans le tableur (ce sera fait à la minute suivante)
        if getattr(self, "_jour_dessine", auj) != auj:
            if self.v_tableur.state() != QAbstractItemView.State.EditingState:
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

    # ── import ──
    def _premier_import(self):
        if not os.path.exists(XLSX_DEFAUT):
            QMessageBox.information(self, _T('AGENDA'), _TF('Agenda vide, et {0} introuvable.', (XLSX_DEFAUT)))
            return
        r = QMessageBox.question(self, _T('AGENDA'),
                                 _TF("L'agenda est vide. Importer {0} ?\n\nLe fichier .xlsx n'est pas modifié.", (XLSX_DEFAUT)
))
        if r == QMessageBox.StandardButton.Yes:
            self._importer()

    def _exporter_xlsx(self):
        """[AGENDA-EXPORTER-XLSX] 14/12 : copie de l'agenda en .xlsx ; AGENDA.xlsx
        n'est jamais remplacé, l'agenda ouvert reste le .json."""
        from PySide6.QtWidgets import QFileDialog
        chemin, _ = QFileDialog.getSaveFileName(
            self, _T('EXPORTER EN .XLSX'),
            os.path.join(dossier_agendas(self.dossier_app), self.base.nom + ".xlsx"),
            _T('Classeur Excel (*.xlsx)'))
        if not chemin:
            return
        if not chemin.lower().endswith(".xlsx"):
            chemin += ".xlsx"
        if os.path.normcase(os.path.abspath(chemin)) == os.path.normcase(os.path.abspath(XLSX_DEFAUT)):
            QMessageBox.warning(self, _T('EXPORTER EN .XLSX'),
                                _T("AGENDA.xlsx n'est jamais remplacé : choisissez un autre nom."))
            return
        try:
            exporter_xlsx(self.base, chemin)
        except Exception as e:
            QMessageBox.warning(self, _T('EXPORTER EN .XLSX'), _TF('Export impossible : {0}\n\n(Le fichier est peut-être ouvert ?)', (e)
))
            return
        texte = _TF('Exporté en .xlsx : {0}', (os.path.basename(chemin)))
        self.lbl_bas.setText(texte)
        self.barres.lbl_info.setText(texte)

    def _reimporter(self):
        r = QMessageBox.question(
            self, _T('AGENDA'),
            _TF("Réimporter {0} ?\n\nTout ce qui a été saisi dans COURRIER depuis l'import sera remplacé par le contenu du .xlsx.\nLes réglages (catégories, titres de colonnes, jours de repos, mises en forme) sont gardés.\nUne copie de l'agenda actuel est gardée dans AGENDAS/SAUVEGARDES.", (XLSX_DEFAUT)


),
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, QMessageBox.StandardButton.No)
        if r == QMessageBox.StandardButton.Yes:
            self._importer()

    def _importer(self):
        try:
            donnees, rapport = importer_xlsx(XLSX_DEFAUT)
        except Exception as e:
            QMessageBox.warning(self, _T('AGENDA'), _TF('Import impossible : {0}\n\n(Le fichier est peut-être ouvert dans TABLEUR ?)', (e)
))
            return
        donnees["largeurs"] = self.base.donnees.get("largeurs") or donnees["largeurs"]
        # [AGENDA-REIMPORT-REGLAGES] 10/12 : catégories (noms, couleurs), titres de
        # colonnes, jours de repos, cases passées et caches gardés aussi
        for k in ("formats", "colonnes_sup", "ordre_colonnes", "colonnes_cachees",
                  "palette", "titres_colonnes", "repos", "passes", "caches",
                  "conges", "journee", "fiche", "compteurs", "unites_compteurs", "periodes_compteurs", "jour_actuel",
                  "ligne_journee"):
            if self.base.donnees.get(k):          # réglages faits dans l'agenda : gardés
                donnees[k] = self.base.donnees[k]
        self.base.remplacer(donnees)
        appliquer_compteurs(self.base.donnees)       # [AGENDA-COMPTEURS-REGLABLES]
        self.v_tableur.appliquer_colonnes()
        self.rafraichir(d_iso=self.cur.isoformat())
        QMessageBox.information(self, _T('AGENDA'), _T('Import terminé.\n\n') + "\n".join(rapport[:12]))


# ═════════════════════════ [AGENDA-SYNCHRO] 15/12/2026 (demandé) ═════════════════════════
# Synchro avec l'AGENDA du téléphone (COURRIER ADRIEN ANDROID). Le téléphone a une liste
# d'évènements (règle de répétition comprise) ; ici, les évènements sont écrits dans les lignes
# du tableur. On traduit les deux sens :
#  - tableur → évènements : chaque demi-journée écrite est un évènement ; celles d'une même
#    « serie » sur des jours qui se suivent n'en font qu'un (du … au) ; celles posées par la synchro
#    portent « tid » (l'id du téléphone) et refont l'évènement d'origine, répétition comprise ;
#  - évènements → tableur : placer_evenement, comme la fenêtre « Nouvel évènement » ; un évènement
#    qui garde les mêmes jours est réécrit à sa place (les colonnes de calcul de la ligne restent).
# Fusion à trois : le téléphone, le tableur et la « base » (agenda_synchro.json : l'état commun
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
        texte = {x: _a_du_texte(l, x) for x in "MA"}
        if not comptees or all(texte.values()):
            continue
        fond = {x: _fond_demi(l, x) for x in "MA"}
        heure = {x: lire_heures(_txt(l["c"], DEMIS_COLS[x][0]))[0] is not None for x in "MA"}
        if any(texte.values()):              # à côté d'un évènement écrit : seulement la couleur d'un compteur du jour
            a_nommer = [x for x in "MA" if not texte[x] and fond[x] in comptees and fond["M"] != fond["A"]]
        else:
            a_nommer = [x for x in "MA" if fond[x] in noms and fond[x] != repos]
            if len(a_nommer) == 2 and fond["M"] == fond["A"] and heure["M"] != heure["A"]:
                a_nommer = ["M" if heure["M"] else "A"]       # une seule heure pour la journée : un seul évènement
        if a_nommer:
            res.append((l, copy.deepcopy(l)))
            for x in a_nommer:
                l["c"].setdefault(DEMIS_COLS[x][1], {})["v"] = noms[fond[x]]
    return res


def _retirer_noms(nommees):
    """Avant d'enregistrer : les jours nommés que la synchro n'a pas touchés redeviennent comme avant (nombres à part)."""
    def sans_nombres(l):
        return {k: ({c: ({a: b for a, b in cd.items() if a not in ("v", "b")} if c in COLS_COMPTEURS else cd)
                     for c, cd in v.items()} if k == "c" else v) for k, v in l.items()}
    for l, avant in nommees:
        apres = copy.deepcopy(l)
        for x in "MA":
            col = DEMIS_COLS[x][1]
            if "v" not in avant["c"].get(col, {}) and "v" in apres["c"].get(col, {}):
                if col in avant["c"]:
                    del apres["c"][col]["v"]
                else:
                    del apres["c"][col]
        if sans_nombres(apres) == sans_nombres(avant):
            l["c"] = apres["c"]


def _unites(base):
    """Toutes les demi-journées écrites du tableur (évènements des vues), dans l'ordre des dates."""
    res = []
    for d_iso in sorted(base.par_date):
        res += evenements_jour(base, d_iso, filtrer=False)
    return res


def _cle_unite(u):
    """Ce qui se compare entre le tableur et le rendu d'un évènement."""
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


def evenements_du_tableur(base, base_synchro, quand):
    """Évènements (format du téléphone) lus dans le tableur : {id: évènement}, et {id: demi-journées}.
    quand : date de modification à donner à ce qui a changé depuis la dernière synchro."""
    groupes, natifs = {}, {}
    for u in _unites(base):
        if u.get("tid"):
            groupes.setdefault(u["tid"], []).append(u)
        elif u.get("serie"):
            natifs.setdefault("s" + str(u["serie"]), []).append(u)
        else:
            groupes["w%s-%s" % (u["ligne"], u["demi"])] = [u]
    # une même série du tableur : un évènement par suite de jours qui se suivent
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
            # modifié dans le tableur : les champs de sa première case ; répété : les cases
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
    """Fusion à trois {id: évènement}. Rend (résultat, à écrire dans le tableur {id: évènement ou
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
                partis += 1                    # effacé dans le tableur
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
        if (ligne is not None and not ligne.get("jour") and not ligne.get("ev")
                and not any("v" in cd for cd in ligne["c"].values())):
            base.supprimer(ligne)


# [AGENDA-FICHE-TEL] 19/12/2026 (demandé) : la fiche du téléphone a les mêmes champs que la fenêtre
# « NOUVEAU ». Pour chaque évènement, la réponse porte « aspect » {fg ("" = automatique), gras, taille,
# evenement, desc_plage} et « calculs » {colonne: nombre} ; le téléphone renvoie « aspect_tel »
# (seulement ce qu'il a choisi) et « calculs_tel » (seulement s'il a changé ces nombres).
def _aspect_unite(base, u):
    """Présentation d'une demi-journée, comme la fenêtre la montre."""
    ligne = base.ligne(u["ligne"]) or {"c": {}}
    _ch, ct, cl = DEMIS_COLS["M" if u["demi"] == "J" else u["demi"]]
    fg = (ligne["c"].get(ct, {}).get("fg") or ligne["c"].get(cl, {}).get("fg") or "").upper()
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
        for x in (("M", "A") if u["demi"] == "J" else (u["demi"],)):
            for col in DEMIS_COLS[x]:
                cd = ligne["c"].setdefault(col, {})
                if "fg" in a:
                    if a["fg"] or couleur_texte_auto(u["bg"]) == "#FFFFFF":
                        cd["fg"] = a["fg"] or "#FFFFFF"
                    else:
                        cd.pop("fg", None)
                if a.get("gras"):
                    cd["b"] = 1
                elif "gras" in a:
                    cd.pop("b", None)
            infos = ligne.setdefault("ev", {}).setdefault(x, {})
            if "taille" in a:
                infos["taille"] = a["taille"]
            for k in ("evenement", "desc_plage"):
                if a.get(k) and (k != "desc_plage" or infos.get("desc")):
                    infos[k] = True
                elif k in a:
                    infos.pop(k, None)
            if not infos:
                del ligne["ev"][x]
            if not ligne["ev"]:
                del ligne["ev"]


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
        autres = [(l, x) for l in sorted(base.lignes_jour(u["date"]), key=lambda l: not l.get("jour"))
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


def _ecrire_au_tableur(base, i, ev, unites, aspect=None):
    """Écrit (ou efface, ev None) l'évènement i dans le tableur. unites : ses demi-journées actuelles.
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
    # [AGENDA-RAPPEL-CHAQUE-JOUR] le téléphone ne connaît pas ce choix : celui du tableur est gardé
    if any(u.get("rappel_jours") is not None for u in unites):
        w["rappel_jours"] = True
    w["son"] = next((u["son"] for u in unites if u.get("son")), "")     # [AGENDA-SON-PAR-RAPPEL] idem
    jours = jours_telephone(ev)
    anciennes = sorted((u["date"], u["demi"]) for u in unites)
    if unites and anciennes == sorted((d.isoformat(), demi) for d, demi, _h in jours):
        # mêmes jours : réécrit à sa place (calculs de la ligne gardés ; heure tapée gardée si même valeur)
        par_case = {(u["date"], u["demi"]): u for u in unites}
        infos = {"serie": i} if len(jours) > 1 else {}
        for k in ("desc", "rappel", "tid", "son"):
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
            for x in (("M", "A") if demi == "J" else (demi,)):
                _ecrire_demi(ligne, x, heure, w, infos)
        return
    _vider_unites(base, unites)
    if jours:
        placer_evenement(base, w, jours)


# [AGENDA-COMPTEURS-SYNCHRO] 16/12/2026 (demandé) : les compteurs sur le téléphone. Il reçoit leur liste et leurs
# valeurs jour par jour, et renvoie les nombres changés là-bas : {date: {col: {"v", "avant", "modifie"}}}
# (« avant » = la valeur d'ici qu'il connaissait). « empreinte » : dit s'il a déjà les compteurs actuels.
def compteurs_pour_tel(agenda):
    """{"liste", "jours": {date: {col: somme}}, "empreinte"} de cet agenda."""
    liste = [dict(col=e["col"], nom=e["nom"], titre=titre_colonne(agenda.donnees, e["col"]) or e["nom"], bg=e["bg"],
                  fg=e["fg"], carte=e.get("carte", True),
                  # [AGENDA-REGLAGES-COMPTEURS] 17/12 : le téléphone ne connaît que le plafond par an ;
                  # un plafond par mois ou par semaine ne lui est pas envoyé (il le prendrait pour un an)
                  total=e.get("total") if (e.get("periode") or "an") == "an" else None,
                  periode=e.get("periode") or "an", unite=e.get("unite") or "",
                  # [AGENDA-REGLAGES-COMPTEURS-TEL] 19/12/2026 : plafond de la période, et compteur ajouté
                  # (supprimable) ; « total » reste pour un téléphone plus ancien
                  plafond=e.get("total"), sup=e["col"] not in COLS_ORIGINE)
             for e in compteurs_de(agenda.donnees)]
    jours = {}
    for l in agenda.lignes:
        for e in liste:
            v = l["c"].get(e["col"], {}).get("v")
            if isinstance(v, (int, float)) and not isinstance(v, bool) and v:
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


def _renommer_colonne_compteur(d, col, nom):
    if col in COLONNES:
        titres = d.setdefault("titres_colonnes", {})
        if nom == ENTETES[COLONNES.index(col)]:
            titres.pop(col, None)
        else:
            titres[col] = nom
    for c in d.get("colonnes_sup", []):
        if c["id"] == col:
            c["titre"] = nom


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
            deja = next((c["id"] for c in d.get("colonnes_sup", []) if c.get("tel") == col), None)
            if deja:
                nouveaux[col] = deja
                continue
            try:
                r = {k: _reglage_tel(k, _reglage_de(t, k)) for k in ("nom", "bg", "periode", "unite", "carte", "plafond")}
            except ValueError:
                continue
            sup = d.setdefault("colonnes_sup", [])
            k = 1
            while any(c["id"] == f"S{k}" for c in sup):
                k += 1
            cid = f"S{k}"
            # rangé après le dernier compteur, comme ajouter_compteur
            connus = [c["id"] for c in sup]
            ordre = [c for c in d.get("ordre_colonnes", []) if c in COLONNES or c in connus]
            ordre += [c for c in COLONNES + connus if c not in ordre]
            pos = max((i for i, c in enumerate(ordre) if c in ici), default=len(ordre) - 1) + 1
            d["ordre_colonnes"] = ordre[:pos] + [cid] + ordre[pos:]
            sup.append({"id": cid, "titre": r["nom"], "compteur": True, "tel": col})
            e = {"col": cid, "nom": r["nom"], "bg": r["bg"], "fg": texte_sur(r["bg"]), "periode": r["periode"],
                 "unite": r["unite"], "carte": r["carte"]}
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
                _renommer_colonne_compteur(d, col, v)
            n += 1
    cols_tel = [t["col"] for t in tel]
    for col, avant in base.items():
        # supprimé sur le téléphone : toujours le même (pas un autre qui a repris sa place) ; une demande sans
        # « liste » ne supprime rien ([AGENDA-SUPPRIMER-TOUS-COMPTEURS] ceux d'origine aussi)
        if not isinstance(reglages.get("liste"), list) or col in cols_tel or col not in ici \
                or ici[col]["nom"] != avant.get("nom"):
            continue
        retirer_colonne_compteur(d, agenda.lignes, col)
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
        k = next((e for e in liste if e["col"] == "K"), None)      # comme _enregistrer_compteurs
        d.setdefault("conges", {})["annuel"] = k.get("total") if k else None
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
    def nombre(l):
        n = l["c"].get(col, {}).get("v")
        return n if isinstance(n, (int, float)) and not isinstance(n, bool) else None
    lignes = agenda.lignes_jour(d_iso)
    ligne = (next((l for l in lignes if nombre(l)), None) or next((l for l in lignes if l.get("jour")), None) or lignes[0])
    v = round(v - sum(nombre(l) or 0 for l in lignes if l is not ligne), 4)
    cd = ligne["c"].setdefault(col, {})
    if v:
        cd["v"] = int(v) if float(v).is_integer() else v
        cd.setdefault("b", 1)
    else:
        cd.pop("v", None)


# [AGENDA-SYNCHRO-REGLAGES] 20/12/2026 (demandé) : les réglages de l'agenda dans les deux sens (repos, jour actuel,
# ligne JOURNÉE, ouverture, heures affichées, il y a un an, catégories cachées et leur ordre). Le téléphone envoie
# {réglage: valeur} et « modifie » ; la base (agenda_synchro.json, « reglages ») dit qui a changé quoi.
REGLAGES_TEL_DEFAUT = {"repos_demis": [], "repos_couleur": "#C0C0C0", "repos_libelle": "", "repos_case_entiere": False,
                       "repos_numeros": False, "repos_couleur_numeros": "#CC2222", "ouverture": "", "toute": True,
                       "debut": 7 * 60, "fin": 21 * 60, "un_an": True, "caches": []}
REGLAGES_TEL_DEFAUT.update({f"{x}_{k}": v for x in ("jour_actuel", "ligne_journee")
                            for k, v in (("cadre", 4), ("couleur", None), ("fond", True), ("couleur_fond", None))})


def _lire_fenetre_agenda(dossier_app):
    try:
        with open(os.path.join(dossier_app, FICHIER_FENETRE), "r", encoding="utf-8") as f:
            g = json.load(f)
        return g if isinstance(g, dict) else {}
    except (OSError, ValueError):
        return {}


def reglages_pour_tel(base, dossier_app):
    """{réglage: valeur} de cet agenda, au format du téléphone. Couleur None = celle d'origine."""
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
    vue = _lire_fenetre_agenda(dossier_app).get("ouverture") or ""
    if vue in ("", "jour", "semaine", "mois"):               # SEMAINES n'existe pas sur le téléphone : chacun la sienne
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
        return v in ("", "jour", "semaine", "mois")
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
    pc, groupes = evenements_du_tableur(agenda, base_evs, quand)
    tel_evs = {e["id"]: e for e in (tel.get("evenements") or []) if isinstance(e, dict) and e.get("id") and e.get("du")}
    # [AGENDA-FICHE-TEL] retirés des évènements : ce ne sont pas des champs de la fusion
    aspects, calculs_tel = {}, {}
    for i, e in tel_evs.items():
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
                if isinstance(c, dict) and c.get("bg")}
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
    # [AGENDA-SYNCHRO-REGLAGES] téléphone plus ancien : pas de « reglages », rien à faire
    regl_tel = tel.get("reglages") if isinstance(tel.get("reglages"), dict) else None
    regl, regl_changes = etat.get("reglages"), {}
    if regl_tel is not None:
        regl, regl_changes = fusionner_reglages(reglages_pour_tel(agenda, dossier_app), regl_tel,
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
            for x in (("M", "A") if u["demi"] == "J" else (u["demi"],)):
                (((agenda.ligne(u["ligne"]) or {}).get("ev") or {}).get(x) or {}).pop("son", None)
        if a_ecrire or cats_change or sons_coupes or cpt_ecrire or cpt_regles or aspects or calculs or regl_changes:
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
                _ecrire_au_tableur(agenda, i, ev, groupes.get(i, []), aspects.get(i))
            for i, a in aspects.items():                   # [AGENDA-FICHE-TEL]
                if i not in a_ecrire:
                    _ecrire_aspect(agenda, groupes.get(i, []), a)
            if calculs:
                places = evenements_du_tableur(agenda, res, quand)[1]
                for i, c in calculs.items():
                    _placer_calculs(agenda, cols, places.get(i, []), c)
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
            # relu : la base est ce que le tableur dit maintenant (même traduction qu'à la prochaine synchro)
            agenda = BaseAgenda(dossier_app)
            _nommer_jours_comptes(agenda)
            relu, groupes = evenements_du_tableur(agenda, res, quand)
            res = {i: relu.get(i, ev) for i, ev in res.items() if i in relu}
        if regl_tel is not None:
            regl = reglages_pour_tel(agenda, dossier_app)
        tmp = chemin_base + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump({"evenements": res, "categories": {bg: nom for bg, nom in cats},
                       **({"reglages": regl} if regl else {})}, f, ensure_ascii=False)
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
