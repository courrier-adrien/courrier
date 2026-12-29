# -*- coding: utf-8 -*-
"""[AGENDA-NOTES] 13/12/2026 (demandé) : module NOTES de l'AGENDA de COURRIER.

Bloc-notes libre : une note = un titre + un texte, avec ou sans rappel.
Rangées de la plus récemment modifiée à la plus ancienne.
Données : DOSSIER_APP/notes.json (liste de {id, titre, texte, cree, modifie, ordre, categorie}),
écrit d'un coup (fichier temporaire puis remplacement) pour ne jamais
laisser un fichier à moitié écrit.

Comme agenda_complet.py, ce fichier n'est pas embarqué par la build.
"""
from langue import _T, _TF, _TE, _TV, _TN, _TM, langue as _LANGUE  # [LANGUE] traduire.py

import json
import os
import re
import uuid
from datetime import datetime

from PySide6.QtCore import Qt, QDate, QPointF, QRect, QRectF, QSize, QTimer
from PySide6.QtGui import QColor, QFont, QFontMetrics, QIcon, QPainter, QPen
from PySide6.QtWidgets import (QDialog, QVBoxLayout, QHBoxLayout, QLabel,
                               QLineEdit, QPlainTextEdit, QPushButton, QFrame, QWidget,
                               QAbstractButton, QScrollArea, QSizePolicy,
                               QListWidget, QListWidgetItem, QMessageBox, QStyle,
                               QStyledItemDelegate, QStyleOptionViewItem,
                               QCheckBox, QComboBox, QDateEdit, QFileDialog)

FICHIER_NOTES = "notes.json"
ROLE_COULEUR = Qt.ItemDataRole.UserRole + 2      # couleur de catégorie ; + 1 = couleur du texte


def _chemin(dossier_app):
    return os.path.join(dossier_app, FICHIER_NOTES)


def lire_notes(dossier_app):
    """Toutes les notes, dans l'ordre choisi par l'utilisateur.

    [AGENDA-NOTES-TRI] 14/12 (demandé) : ordre manuel (champ « ordre ») réglé
    par A→Z, ▲ ▼ et le glisser-déposer. Notes sans ordre (anciennes) : la plus
    récemment modifiée en tête, comme avant."""
    try:
        with open(_chemin(dossier_app), "r", encoding="utf-8") as f:
            brut = json.load(f)
    except Exception:
        return []
    notes = [n for n in brut if isinstance(n, dict) and n.get("id")] if isinstance(brut, list) else []
    notes.sort(key=lambda n: n.get("modifie", ""), reverse=True)
    return sorted(notes, key=lambda n: n.get("ordre", float("inf")))


# [NOTES-SYNCHRO] 14/12/2026 : pour la synchro avec COURRIER ADRIEN ANDROID (courrier.py,
# fusionner_notes), notes_synchro.json garde les notes supprimées (id → date) et la date du
# dernier rangement (nouvelle note, A → Z, ▲ ▼, glisser-déposer). Une simple modification de
# texte ne compte pas comme rangement.
FICHIER_NOTES_SYNCHRO = "notes_synchro.json"


def _noter_synchro(dossier_app, supprime=None, rangement=False):
    chemin = os.path.join(dossier_app, FICHIER_NOTES_SYNCHRO)
    try:
        with open(chemin, "r", encoding="utf-8") as f:
            meta = json.load(f)
        if not isinstance(meta, dict):
            meta = {}
    except Exception:
        meta = {}
    maintenant = datetime.now().isoformat(timespec="seconds")
    if supprime:
        sup = meta.get("supprimes") if isinstance(meta.get("supprimes"), dict) else {}
        sup[supprime] = maintenant
        meta["supprimes"] = sup
    if rangement:
        meta["ordre_modifie"] = maintenant
    try:
        tmp = chemin + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(meta, f, ensure_ascii=False, indent=1)
        os.replace(tmp, chemin)
    except Exception as e:
        print(f"Erreur notes_synchro.json : {e}")


def _renumeroter(dossier_app, notes, rangement=True):
    """Enregistre la liste dans cet ordre (ordre = 0, 1, 2…)."""
    for i, n in enumerate(notes):
        n["ordre"] = i
    _ecrire(dossier_app, notes)
    if rangement:
        _noter_synchro(dossier_app, rangement=True)


def _cle_alpha(note):
    import unicodedata
    t = unicodedata.normalize("NFD", titre_affiche(note).casefold())
    return "".join(c for c in t if not unicodedata.combining(c))


def trier_alpha(dossier_app):
    """[AGENDA-NOTES-TRI] range toutes les notes de A à Z (sans tenir compte
    des accents ni des majuscules) ; l'ordre obtenu devient l'ordre manuel."""
    _renumeroter(dossier_app, sorted(lire_notes(dossier_app), key=_cle_alpha))


def deplacer_note(dossier_app, nid, sens):
    """▲ (sens -1) / ▼ (sens +1) : échange la note avec sa voisine."""
    notes = lire_notes(dossier_app)
    i = next((k for k, n in enumerate(notes) if n.get("id") == nid), None)
    if i is None or not 0 <= i + sens < len(notes):
        return False
    notes[i], notes[i + sens] = notes[i + sens], notes[i]
    _renumeroter(dossier_app, notes)
    return True


def placer_note(dossier_app, nid, cible, dessous=False):
    """Glisser-déposer : met la note nid juste au-dessus (ou au-dessous) de cible."""
    if nid == cible:
        return False
    notes = lire_notes(dossier_app)
    note = next((n for n in notes if n.get("id") == nid), None)
    if note is None:
        return False
    notes.remove(note)
    j = next((k for k, n in enumerate(notes) if n.get("id") == cible), None)
    if j is None:
        return False
    notes.insert(j + 1 if dessous else j, note)
    _renumeroter(dossier_app, notes)
    return True


def _ecrire(dossier_app, notes):
    chemin = _chemin(dossier_app)
    tmp = chemin + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(notes, f, ensure_ascii=False, indent=1)
    os.replace(tmp, chemin)


def titre_affiche(note):
    """Le titre, ou à défaut la première ligne non vide du texte."""
    t = (note.get("titre") or "").strip()
    if t:
        return t
    for ligne in (note.get("texte") or "").splitlines():
        if ligne.strip():
            return ligne.strip()
    return _T('(note vide)')


# ── [AGENDA-NOTES-RAPPELS] 15/12/2026 (demandé : « rien n'empêche une note d'avoir un
# rappel ») : mêmes champs que les tâches (date_heure, periodicite, declenche, vu), absents
# d'une note sans rappel. « modifie » n'est pas touché : la synchro suit les rappels à part
# ([NOTES-RAPPELS-SYNCHRO], fusionner_notes de courrier.py). ──
PERIODICITES = [(_T('Aucune (une seule fois)'), "aucune"), (_T('Tous les jours'), "jour"),
                (_T('Toutes les semaines'), "semaine"), (_T('Tous les mois'), "mois"), (_T('Tous les ans'), "an")]
CHAMPS_RAPPEL = ("date_heure", "periodicite", "declenche", "vu")
INCHANGE = object()


def rappel_de(note):
    """(date_heure, périodicité) de la note, ou None."""
    if not note.get("date_heure"):
        return None
    return note["date_heure"], note.get("periodicite") or "aucune"


def texte_rappel(note):
    """« 20/12/2026 à 09.30 · tous les mois », ou « » si la note n'a pas de rappel."""
    r = rappel_de(note)
    if r is None:
        return ""
    try:
        quand = datetime.fromisoformat(r[0]).strftime(_T('%d/%m/%Y à %H.%M'))
    except ValueError:
        return ""
    libelle = {cle: texte for texte, cle in PERIODICITES}.get(r[1], "").lower()
    return quand if r[1] == "aucune" else f"{quand} · {libelle}"


def _poser_rappel(note, rappel):
    for k in CHAMPS_RAPPEL:
        note.pop(k, None)
    if rappel:
        note.update(date_heure=rappel[0], periodicite=rappel[1], declenche=False, vu=False)


def rappels_echus(dossier_app, maintenant, prochaine_occurrence):
    """Appelé toutes les 30 s par COURRIER. Marque les rappels arrivés à l'heure, réarme les
    récurrents, et rend la liste à montrer ([] = rien de nouveau) : ceux qui viennent
    d'arriver et ceux du jour fermés sans OK. Même règle que les tâches."""
    notes = lire_notes(dossier_app)
    a_montrer, nouveau = [], False
    for n in notes:
        r = rappel_de(n)
        if r is None:
            continue
        try:
            dt = datetime.fromisoformat(r[0])
        except ValueError:
            continue
        if dt > maintenant:
            continue
        arrive = not n.get("declenche")
        if arrive or (dt.date() == maintenant.date() and not n.get("vu")):
            texte = (n.get("texte") or "").strip()
            libelle = titre_affiche(n)
            if (n.get("titre") or "").strip() and texte:
                libelle += "\n" + (texte if len(texte) <= 300 else texte[:300] + "…")
            # && : un & seul serait pris pour un raccourci clavier par la case à cocher
            a_montrer.append({"id": n["id"], "date_heure": r[0], "texte": libelle.replace("&", "&&"),
                              "son": n.get("son") if arrive else ""})     # [AGENDA-SON-PAR-RAPPEL]
        if arrive:
            nouveau = True
            n["declenche"], n["vu"] = True, False
            if r[1] in ("jour", "semaine", "mois", "an"):
                # COURRIER fermé plusieurs jours : un seul rappel, puis la prochaine date à venir
                while dt <= maintenant:
                    dt = prochaine_occurrence(dt, r[1])
                n.update(date_heure=dt.isoformat(timespec="minutes"), declenche=False)
    if not nouveau:
        return []
    _ecrire(dossier_app, notes)
    return sorted(a_montrer, key=lambda x: x["date_heure"])


def traiter_rappels(dossier_app, vus=(), reportes=(), date_report=None):
    """Boutons OK et Reporter de la fenêtre de rappel."""
    notes = lire_notes(dossier_app)
    for n in notes:
        if rappel_de(n) is None:
            continue
        if n["id"] in reportes:
            n.update(date_heure=date_report.isoformat(timespec="minutes"), declenche=False, vu=False)
        elif n["id"] in vus and n.get("declenche"):     # récurrent déjà réarmé : rien à marquer
            n["vu"] = True
    _ecrire(dossier_app, notes)


def lire_son(dossier_app):
    """[AGENDA-SON-PAR-RAPPEL] 16/12/2026 (demandé) : chaque note a son propre son (« son » =
    chemin du .wav, absent ou vide = aucun). Ici : seulement « chemin », le dernier choisi,
    proposé la fois suivante."""
    for fichier in ("son_notes.json", "son_agenda.json"):
        try:
            with open(os.path.join(dossier_app, fichier), "r", encoding="utf-8") as f:
                d = json.load(f)
            if isinstance(d, dict):
                return {"actif": bool(d.get("actif")), "chemin": d.get("chemin") or ""}
        except Exception:
            continue
    return {"actif": False, "chemin": ""}


def ecrire_son(dossier_app, config):
    if config == lire_son(dossier_app):
        return
    try:
        with open(os.path.join(dossier_app, "son_notes.json"), "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=2)
    except OSError as e:
        print(f"Erreur son_notes.json : {e}")


def jouer_son(*_):
    """Ancien son commun : appelé seulement par un COURRIER pas encore relancé."""


def definir_son_note(dossier_app, nid, son):
    """« modifie » n'est pas touché (le téléphone ne connaît pas le son). Vrai si changé."""
    notes = lire_notes(dossier_app)
    for n in notes:
        if n.get("id") == nid and (n.get("son") or "") != son:
            n["son"] = son
            _ecrire(dossier_app, notes)
            return True
    return False


def enregistrer_note(dossier_app, titre, texte, nid=None, categorie=None, rappel=INCHANGE, son=INCHANGE):
    """Crée la note (nid None) ou met à jour celle qui porte cet id. Rend l'id.
    Catégorie seule changée : « modifie » n'est pas touché (voir definir_categorie_note).
    rappel : (date_heure, périodicité), None = aucun, INCHANGE = laissé tel quel."""
    notes = lire_notes(dossier_app)
    maintenant = datetime.now().isoformat(timespec="seconds")
    nouvelle = False
    for n in notes:
        if nid is not None and n.get("id") == nid:
            if (n.get("titre") or "", (n.get("texte") or "").rstrip()) != (titre, texte):
                n.update(titre=titre, texte=texte, modifie=maintenant)
            n["categorie"] = categorie
            if rappel is not INCHANGE:
                _poser_rappel(n, rappel)
            break
    else:
        nid = uuid.uuid4().hex
        nouvelle = True
        # nouvelle note en tête de liste
        notes.insert(0, {"id": nid, "titre": titre, "texte": texte,
                         "cree": maintenant, "modifie": maintenant,
                         "categorie": categorie})
        if rappel is not INCHANGE:
            _poser_rappel(notes[0], rappel)
    if son is not INCHANGE:
        next(n for n in notes if n.get("id") == nid)["son"] = son
    _renumeroter(dossier_app, notes, rangement=nouvelle)
    return nid


def definir_categorie_note(dossier_app, nid, categorie):
    """[AGENDA-NOTES-CATEGORIES] 15/12/2026 : catégorie choisie au clic droit. « modifie »
    n'est pas touché : le téléphone ne connaît pas la catégorie, sa version ne doit pas
    être écrasée."""
    notes = lire_notes(dossier_app)
    for n in notes:
        if n.get("id") == nid:
            n["categorie"] = categorie
            _ecrire(dossier_app, notes)
            return


def supprimer_note(dossier_app, nid):
    notes = lire_notes(dossier_app)
    reste = [n for n in notes if n.get("id") != nid]
    if len(reste) != len(notes):
        _ecrire(dossier_app, reste)
        _noter_synchro(dossier_app, supprime=nid)   # [NOTES-SYNCHRO] supprimée aussi sur le téléphone


def note_par_id(dossier_app, nid):
    for n in lire_notes(dossier_app):
        if n.get("id") == nid:
            return n
    return None


# ── [ACHATS-COURSES] 19/12/2026 (demandé) : liste de courses. Les produits (nom, couleur) sont
# dans courses.json et se règlent dans RÉGLAGES NOTES. [LISTE-COURSES] 19/12 (demandé) : la case
# des réglages met le produit dans la liste ou l'en retire. La liste est une note spéciale :
# ouverte, elle montre des lignes à cocher (_ListeCourses) au lieu du texte, du rappel et de la
# catégorie. « ☑ PAIN » = ligne dans la couleur du produit, « ☐ PAIN » = fond noir, texte blanc.
# Tout vit dans le texte de la note : la synchro avec le téléphone le transporte sans rien
# changer. Les autres lignes de la note sont laissées telles quelles. ──
FICHIER_COURSES = "courses.json"
TITRE_COURSES = _T('ACHATS COURSES')
LIGNE_PRODUIT = re.compile(r"^\s*([☐☑])\ufe0f?\s*(.*?)\s*$")


def lire_courses(dossier_app):
    """{"note": id de la note ou None, "produits": [{"id", "nom", "bg"}]}."""
    try:
        with open(os.path.join(dossier_app, FICHIER_COURSES), "r", encoding="utf-8") as f:
            d = json.load(f)
    except (OSError, ValueError):
        d = {}
    d = d if isinstance(d, dict) else {}
    produits = d.get("produits") if isinstance(d.get("produits"), list) else []
    return {"note": d.get("note"),
            "produits": [p for p in produits if isinstance(p, dict) and p.get("id") and p.get("nom")
                         and QColor(p.get("bg") or "").isValid()]}


def produits_du_texte(texte, produits):
    """Identifiants des produits qui ont leur ligne dans ce texte."""
    noms = {m.group(2).casefold() for m in map(LIGNE_PRODUIT.match, (texte or "").splitlines()) if m}
    return {p["id"] for p in produits if p["nom"].casefold() in noms}


def produits_dans_liste(dossier_app):
    """Identifiants des produits qui ont leur ligne dans la note ACHATS COURSES."""
    courses = lire_courses(dossier_app)
    note = note_par_id(dossier_app, courses["note"]) if courses["note"] else None
    return produits_du_texte((note or {}).get("texte"), courses["produits"])


def convertir_courses(dossier_app):
    """[LISTE-COURSES] une fois : avant la version 3, la case des réglages voulait dire autre chose ;
    tous les produits sont remis dans la liste."""
    try:
        with open(os.path.join(dossier_app, FICHIER_COURSES), "r", encoding="utf-8") as f:
            d = json.load(f)
        if isinstance(d, dict) and (d.get("version") or 1) < 3:
            produits = lire_courses(dossier_app)["produits"]
            ecrire_courses(dossier_app, produits, {p["id"] for p in produits})
    except (OSError, ValueError):
        pass


def texte_courses(texte, anciens, produits, dans_liste):
    """Texte de la note, lignes des produits de la liste refaites à leur place, dans l'ordre des
    produits ; leur case ne change pas (☐ pour un produit qui arrive) ; les lignes tapées à la
    main ne bougent pas."""
    ids = {p["nom"].casefold(): p["id"] for p in list(produits) + list(anciens)}
    connus = set(ids)
    cases = {}
    for ligne in (texte or "").splitlines():
        m = LIGNE_PRODUIT.match(ligne)
        if m and m.group(2).casefold() in connus:
            cases.setdefault(ids[m.group(2).casefold()], m.group(1))
    suite = [f"{cases.get(p['id'], '☐')} {p['nom']}" for p in produits if p["id"] in dans_liste]
    lignes, fin = [], None
    for ligne in (texte or "").splitlines():
        m = LIGNE_PRODUIT.match(ligne)
        if m and m.group(2).casefold() in connus:
            if suite:
                lignes.append(suite.pop(0))
            fin = len(lignes)            # les nouveaux produits suivent le dernier
        else:
            lignes.append(ligne)
    fin = len(lignes) if fin is None else fin
    return "\n".join(lignes[:fin] + suite + lignes[fin:])


def ecrire_courses(dossier_app, produits, dans_liste):
    """Enregistre les produits et met la note à jour (créée si elle n'existe pas ou plus) :
    une ligne par produit de dans_liste (identifiants)."""
    avant = lire_courses(dossier_app)
    notes = lire_notes(dossier_app)
    note = next((n for n in notes if avant["note"] and n["id"] == avant["note"]), None)
    if note is None:
        nid = enregistrer_note(dossier_app, TITRE_COURSES, texte_courses("", [], produits, dans_liste)) if produits else None
    else:
        nid = note["id"]
        texte = texte_courses(note.get("texte"), avant["produits"], produits, dans_liste)
        if texte != (note.get("texte") or ""):
            note.update(texte=texte, modifie=datetime.now().isoformat(timespec="seconds"))
            _ecrire(dossier_app, notes)
    ecrire_fichier_courses(dossier_app, nid, produits)


def titre_courses(dossier_app):
    """[TITRE-COURSES] Titre de la note ACHATS COURSES ; None si elle n'existe pas."""
    nid = lire_courses(dossier_app)["note"]
    note = note_par_id(dossier_app, nid) if nid else None
    return None if note is None else (note.get("titre") or "")


def renommer_courses(dossier_app, titre):
    """[TITRE-COURSES] 29/12/2026 (demandé) : titre changé dans RÉGLAGES NOTES (vide : celui de
    départ). « modifie » bouge : il passe au téléphone. Vrai si le titre a changé."""
    titre = " ".join(titre.split()) or TITRE_COURSES
    nid = lire_courses(dossier_app)["note"]
    notes = lire_notes(dossier_app)
    note = next((n for n in notes if nid and n.get("id") == nid), None)
    if note is None or (note.get("titre") or "") == titre:
        return False
    note.update(titre=titre, modifie=datetime.now().isoformat(timespec="seconds"))
    _ecrire(dossier_app, notes)
    return True


def placer_course(dossier_app, pid, ou):
    """[COURSES-FLECHES] 29/12/2026 (demandé) : ▲ ▼ ▲▲ ▼▼ sous la liste, comme sur le téléphone.
    ou = "haut", "bas", "tout_haut" ou "tout_bas", parmi les produits de la liste. Vrai s'il a bougé."""
    produits = lire_courses(dossier_app)["produits"]
    dans_liste = produits_dans_liste(dossier_app)
    vus = [p["id"] for p in produits if p["id"] in dans_liste]
    if pid not in vus:
        return False
    i = vus.index(pid)
    cible = {"haut": i - 1, "bas": i + 1, "tout_haut": 0, "tout_bas": len(vus) - 1}[ou]
    if cible == i or not 0 <= cible < len(vus):
        return False
    vus.insert(cible, vus.pop(i))
    # les produits hors de la liste gardent leur place dans les réglages
    par_id, suite = {p["id"]: p for p in produits}, iter(vus)
    ecrire_courses(dossier_app, [par_id[next(suite)] if p["id"] in dans_liste else p for p in produits], dans_liste)
    return True


def ecrire_fichier_courses(dossier_app, nid, produits):
    """courses.json seul, sans toucher à la note (synchro avec le téléphone : courrier.py)."""
    chemin = os.path.join(dossier_app, FICHIER_COURSES)
    with open(chemin + ".tmp", "w", encoding="utf-8") as f:
        json.dump({"version": 3, "note": nid, "produits": produits}, f, ensure_ascii=False, indent=1)
    os.replace(chemin + ".tmp", chemin)


class _LigneCourse(QAbstractButton):
    """[LISTE-COURSES] une ligne à cocher, cliquable sur toute sa largeur : cochée = couleur du
    produit, sinon fond noir et texte blanc. [COURSES-FLECHES] le rond de droite choisit le
    produit à déplacer (cadre blé), sans toucher à la case, comme sur le téléphone."""
    ZONE_ROND = 40

    def __init__(self, nom, bg, cochee, couleur_texte, au_choix):
        super().__init__()
        self._au_choix, self.choisie = au_choix, False
        self.setToolTip(_T('Clic = cocher ou décocher\nRond à droite = choisir le produit, puis ▲ ▼ ▲▲ ▼▼'))
        self.setText(nom)
        self._bg, self._couleur_texte = bg, couleur_texte
        self.setCheckable(True)
        self.setChecked(cochee)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        police = QFont("Verdana")
        police.setPixelSize(14)
        police.setBold(True)
        self.setFont(police)
        # la feuille de style de la fenêtre imposerait sinon sa police de 11
        self.setStyleSheet("font-family:Verdana;font-size:14px;font-weight:bold;")

    def choisir(self, oui):
        self.choisie = oui
        self.update()

    def mousePressEvent(self, e):
        if e.position().x() >= self.width() - self.ZONE_ROND:
            if e.button() == Qt.MouseButton.LeftButton:
                self._au_choix()
            return
        super().mousePressEvent(e)

    def fond(self):
        return self._bg if self.isChecked() else "#000000"

    def sizeHint(self):
        return QSize(120, 34)

    def paintEvent(self, _e):
        p = QPainter(self)
        p.fillRect(self.rect(), QColor(self.fond()))
        encre = QColor(self._couleur_texte(self.fond()))
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        y = (self.height() - 18) / 2
        p.setPen(QPen(encre, 2))
        p.drawRect(QRectF(10, y, 18, 18))
        if self.isChecked():
            p.setPen(QPen(encre, 3))
            p.drawPolyline([QPointF(14, y + 9), QPointF(18, y + 13), QPointF(25, y + 5)])
        rond = QRectF(self.width() - 29, (self.height() - 16) / 2, 16, 16)
        p.setPen(QPen(encre, 2))
        p.drawEllipse(rond)
        if self.choisie:
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(encre)
            p.drawEllipse(rond.adjusted(4, 4, -4, -4))
            p.setBrush(Qt.BrushStyle.NoBrush)
        zone = self.rect().adjusted(40, 0, -self.ZONE_ROND, 0)
        p.setPen(encre)
        p.drawText(zone, Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
                   QFontMetrics(self.font()).elidedText(self.text(), Qt.TextElideMode.ElideRight, zone.width()))
        if self.choisie:                               # blé épais = produit à déplacer
            p.setRenderHint(QPainter.RenderHint.Antialiasing, False)
            p.fillRect(0, 0, self.width(), 3, QColor("#F5DEB3"))
            p.fillRect(0, self.height() - 3, self.width(), 3, QColor("#F5DEB3"))
            p.fillRect(0, 0, 3, self.height(), QColor("#F5DEB3"))
            p.fillRect(self.width() - 3, 0, 3, self.height(), QColor("#F5DEB3"))
        elif self.hasFocus() or self.underMouse():     # blé = ligne visée
            p.setRenderHint(QPainter.RenderHint.Antialiasing, False)
            p.setPen(QPen(QColor("#F5DEB3"), 1))
            p.drawRect(self.rect().adjusted(0, 0, -1, -1))
        p.end()


class _ListeCourses(QScrollArea):
    """[LISTE-COURSES] les lignes de la note ACHATS COURSES : produits à cocher et, en simple
    texte, ce qui aurait été ajouté à la main (sur le téléphone)."""

    def __init__(self, couleur_texte, au_clic):
        super().__init__()
        self._couleur_texte, self._au_clic = couleur_texte, au_clic
        self._montre = None
        self.choisi = None               # [COURSES-FLECHES] nom (casefold) du produit à déplacer
        self.lignes = {}                 # numéro de ligne du texte -> _LigneCourse
        self.setWidgetResizable(True)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setStyleSheet("QScrollArea{border:1px solid #5a5a5a;}")

    def montrer(self, texte, produits):
        couleurs = {p["nom"].casefold(): p["bg"] for p in produits}
        contenu = []                     # (numéro, nom, couleur ou None, cochée)
        for n, ligne in enumerate(texte.splitlines()):
            m = LIGNE_PRODUIT.match(ligne)
            bg = couleurs.get(m.group(2).casefold()) if m else None
            if bg:
                contenu.append((n, m.group(2), bg, m.group(1) == "☑"))
            elif ligne.strip():
                contenu.append((n, ligne.strip(), None, False))
        if self._montre is not None and [x[:3] for x in contenu] == [x[:3] for x in self._montre]:
            for n, _nom, bg, cochee in contenu:      # mêmes lignes : seules les cases changent
                if bg:
                    self.lignes[n].setChecked(cochee)
        elif contenu != self._montre:
            self._refaire(contenu)
        self._montre = contenu

    def choisir(self, nom):
        """[COURSES-FLECHES] produit à déplacer ; un second clic sur son rond l'abandonne."""
        self.choisi = None if nom.casefold() == self.choisi else nom.casefold()
        for w in self.lignes.values():
            w.choisir(w.text().casefold() == self.choisi)

    def montrer_choisi(self):
        for w in self.lignes.values():
            if w.choisie:
                self.widget().layout().activate()
                self.widget().adjustSize()
                self.ensureWidgetVisible(w, 0, 40)

    def _refaire(self, contenu):
        place = self.verticalScrollBar().value()
        fond = QWidget()
        lay = QVBoxLayout(fond)
        lay.setContentsMargins(4, 4, 4, 4)
        lay.setSpacing(3)
        self.lignes = {}
        for n, nom, bg, cochee in contenu:
            if bg:
                w = self.lignes[n] = _LigneCourse(
                    nom, bg, cochee, self._couleur_texte, lambda nom=nom: self.choisir(nom))
                w.choisir(nom.casefold() == self.choisi)
                w.clicked.connect(lambda on, n=n: self._au_clic(n, on))
            else:
                w = QLabel(nom)
                w.setTextFormat(Qt.TextFormat.PlainText)
                w.setWordWrap(True)
                w.setStyleSheet("font-size:12px;padding:6px 8px;")
            lay.addWidget(w)
        if not contenu:
            w = QLabel(_T('La liste est vide : cochez des produits avec le bouton COURSES : produits et couleurs.'))
            w.setWordWrap(True)
            w.setStyleSheet("color:#888;padding:8px;")
            lay.addWidget(w)
        lay.addStretch(1)
        ancien = self.takeWidget()
        self.setWidget(fond)
        if ancien is not None:
            ancien.deleteLater()         # la ligne cliquée peut être en train de répondre
        self.verticalScrollBar().setValue(place)


class _DelegueNotes(QStyledItemDelegate):
    """Lignes de la liste : fond de la couleur de la catégorie ; ligne choisie : fond
    rouge habituel, la couleur reste à gauche (comme la fenêtre TÂCHES)."""
    MARGE = 6

    def sizeHint(self, option, index):
        return QSize(50, QFontMetrics(index.data(Qt.ItemDataRole.FontRole) or option.font).height()
                     + 2 * self.MARGE + 1)

    def paint(self, painter, option, index):
        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        police, texte = QFont(opt.font), opt.text
        opt.text = ""
        opt.widget.style().drawControl(QStyle.ControlElement.CE_ItemViewItem, opt, painter, opt.widget)
        r = option.rect
        painter.save()
        painter.setPen(QColor("white"))
        cat = index.data(ROLE_COULEUR)
        if cat:
            if option.state & QStyle.StateFlag.State_Selected:
                painter.fillRect(QRect(r.left(), r.top(), 4, r.height() - 1), QColor(cat))
            else:
                painter.fillRect(r.adjusted(0, 0, 0, -1), QColor(cat))
                painter.setPen(QColor(index.data(ROLE_COULEUR + 1) or "black"))
        painter.setFont(police)
        zone = r.adjusted(self.MARGE, 0, -self.MARGE, -1)
        painter.drawText(zone, int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter),
                         QFontMetrics(police).elidedText(texte, Qt.TextElideMode.ElideRight, zone.width()))
        painter.restore()


# ── [PARTAGE-ELEMENT] 24/12/2026 (demandé) : partager une note, une tâche, un évènement ou un
# compteur par WhatsApp, et ajouter ce qu'on reçoit. Même fichier que COURRIER ADRIEN ANDROID
# (PartageElement.kt, POUR_COURRIER_W_PARTAGE_24-12.md ; évènements et compteurs : après la 1.67) :
# une copie, sans lien ensuite entre les deux exemplaires.
# Tout ce qui vient d'un fichier reçu est contrôlé, montré en texte brut, et rien n'est ajouté
# sans accord. Un code facultatif chiffre le contenu. ──
NOM_PARTAGE = "PARTAGE COURRIER ADRIEN"
TYPE_PARTAGE = "courrier-adrien-partage"
VERSION_PARTAGE = 1
TAILLE_PARTAGE_MAX = 256 * 1024
CODE_PARTAGE_MIN, CODE_PARTAGE_MAX = 8, 64
TOURS_PARTAGE = 600_000           # fixé par la version, jamais lu dans le fichier reçu
RECURRENCES_PARTAGE = ("jour", "semaine", "mois", "an")
JOURS_PARTAGE_MAX = 1500          # nombres d'un compteur partagé rempli
CASES_PARTAGE_MAX = 4000          # demi-journées écrites par un évènement reçu : au-delà, refusé


class PartageRefuse(ValueError):
    """Le message est montré tel quel à l'utilisateur."""


def _propre_partage(texte):
    """Sans caractères de contrôle, ni ceux qui inversent le sens de lecture pour tromper l'œil."""
    if not isinstance(texte, str):
        return ""
    texte = re.sub("[\\x00-\\x08\\x0b-\\x1f\\x7f\\u202a-\\u202e\\u2066-\\u2069]", "", texte.replace("\r\n", "\n"))
    return texte.encode("utf-8", "ignore").decode("utf-8")      # moitiés de caractères isolées


def _contenu_partage(c):
    """L'élément contrôlé : {"genre", "texte", …}, ou None si quelque chose ne va pas."""
    if not isinstance(c, dict):
        return None
    texte = _propre_partage(c.get("texte")).rstrip()
    if c.get("genre") == "note":
        titre = _propre_partage(c.get("titre")).replace("\n", " ").strip()
        return {"genre": "note", "titre": titre, "texte": texte} if titre or texte.strip() else None
    if c.get("genre") == "tache":
        brut, periodicite = c.get("date_heure"), c.get("periodicite", "aucune")
        if not isinstance(brut, str) \
                or not re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}(:[0-9]{2})?", brut):
            return None
        try:
            quand = datetime.fromisoformat(brut)
        except ValueError:
            return None
        if not texte.strip() or not 2000 <= quand.year <= 2100 \
                or periodicite not in ("aucune",) + RECURRENCES_PARTAGE:
            return None
        return {"genre": "tache", "texte": texte.strip(), "date_heure": quand.isoformat(timespec="minutes"),
                "periodicite": periodicite, "sans_rappel": c.get("sans_rappel") is True}
    if c.get("genre") == "evenement":
        return _evenement_partage(c)
    if c.get("genre") == "compteur":
        return _compteur_partage(c)
    return None


def _ligne_partage(texte):
    return " ".join(_propre_partage(texte).split())


def _date_partage(v):
    if not isinstance(v, str) or not re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", v):
        return None
    try:
        d = datetime.strptime(v, "%Y-%m-%d").date()
    except ValueError:
        return None
    return d if 1900 <= d.year <= 2200 else None


def _heure_partage(v):
    """Minutes, ou None (vide). Lève ValueError si ce n'est pas une heure."""
    if v in ("", None):
        return None
    m = re.fullmatch(r"([0-9]{1,2}):([0-9]{2})", v.strip()) if isinstance(v, str) else None
    if not m or int(m.group(1)) > 23 or int(m.group(2)) > 59:
        raise ValueError(v)
    return int(m.group(1)) * 60 + int(m.group(2))


def _evenement_partage(c):
    """Mêmes champs que les évènements de la synchro du téléphone, sans catégorie ni son ni nombres."""
    from agenda_complet import REPETITIONS, jours_telephone
    titre, lieu = _ligne_partage(c.get("titre")), _ligne_partage(c.get("lieu"))
    du, au, journee, rep = _date_partage(c.get("du")), _date_partage(c.get("au")), c.get("journee") is True, c.get("rep", "")
    if du is None or au is None or not (titre or lieu) or not 0 <= (au - du).days <= 3653:
        return None
    try:
        deb, fin = (None, None) if journee else (_heure_partage(c.get("deb")), _heure_partage(c.get("fin")))
    except ValueError:
        return None
    if deb is None:
        fin = None                 # une fin sans début ne s'écrit pas dans l'agenda
    if du == au and fin is not None and fin <= deb:
        return None
    if not isinstance(rep, str) or rep not in [cle for cle, _nom in REPETITIONS]:
        return None
    jusqu, exceptions = _date_partage(c.get("jusqu")) if rep else None, []
    if rep:
        if jusqu is None or jusqu < du:
            return None
        if isinstance(c.get("exceptions"), list):
            exceptions = sorted({d.isoformat() for d in map(_date_partage, c["exceptions"]) if d})
    rappel = c.get("rappel", -1)
    rappel = max(-1, min(24 * 60, rappel)) if type(rappel) is int else -1
    ev = {"genre": "evenement", "titre": titre, "lieu": lieu, "desc": _propre_partage(c.get("desc")).strip(),
          "du": du.isoformat(), "au": au.isoformat(), "journee": journee,
          "deb": "" if deb is None else f"{deb // 60:02d}:{deb % 60:02d}",
          "fin": "" if fin is None else f"{fin // 60:02d}:{fin % 60:02d}",
          "rep": rep, "jusqu": jusqu.isoformat() if jusqu else "", "exceptions": exceptions, "rappel": rappel}
    # répété 1 000 fois sur 10 ans chacun : refusé avant de construire la liste
    pas = {"": 10 ** 6, "j": 1, "s": 7, "2s": 14, "m": 28, "a": 365}[rep]
    fois = min(1000, (jusqu - du).days // pas + 1) if rep else 1
    if fois * ((au - du).days + 1) > CASES_PARTAGE_MAX or not jours_telephone(ev):
        return None
    return ev


def _compteur_partage(c):
    """La définition et, si l'expéditeur l'a choisi, « jours » : les nombres d'une période, avec leur motif."""
    from agenda_complet import NOMS_PERIODE, COULEURS_NOUVEAUX, lire_periode, unite_valide
    nom, unite, periode, plafond = _ligne_partage(c.get("nom"))[:60].strip(), _ligne_partage(c.get("unite"))[:20].strip(), \
        c.get("periode"), c.get("plafond")
    if not nom or not isinstance(periode, str):
        return None
    if periode not in NOMS_PERIODE:
        p = lire_periode(periode)
        if p is None or _propre_partage(p[3]) != p[3]:
            return None
    if plafond is not None and (type(plafond) not in (int, float) or not 0 <= plafond <= 1e9):
        return None                # NaN et infini compris
    if isinstance(plafond, float) and plafond.is_integer():
        plafond = int(plafond)
    couleur = c.get("couleur")
    if not isinstance(couleur, str) or not re.fullmatch(r"#[0-9A-Fa-f]{6}", couleur):
        couleur = COULEURS_NOUVEAUX[0]
    res = {"genre": "compteur", "nom": nom, "couleur": couleur.upper(), "unite": unite if unite_valide(unite) else "",
           "periode": periode, "plafond": plafond}
    # [COMPTEUR-REMPLI] 24/12/2026 (demandé) : fiche de déplacement… {"date", "nombre", "motif"}
    jours, recus = [], c.get("jours")
    if recus is None:
        return res
    if not isinstance(recus, list) or len(recus) > JOURS_PARTAGE_MAX:
        return None
    for j in recus:
        d = _date_partage(j.get("date")) if isinstance(j, dict) else None
        v = j.get("nombre") if d else None
        if d is None or type(v) not in (int, float) or not -1e9 <= v <= 1e9:
            return None
        v = round(v, 4)
        if v:
            jours.append({"date": d.isoformat(), "nombre": int(v) if float(v).is_integer() else v,
                          "motif": _ligne_partage(j.get("motif"))[:200].strip()})
    if jours:
        res["jours"] = sorted(jours, key=lambda j: j["date"])       # tri stable : l'ordre d'un même jour reste
    return res


def liste_jours_partage(e):
    """« 12/12/2026   84   Client Martin, Lyon », une ligne par nombre."""
    from agenda_complet import fmt_nombre
    f = lambda iso: datetime.strptime(iso, "%Y-%m-%d").strftime("%d/%m/%Y")
    return "\n".join(f"{f(j['date'])}   {fmt_nombre(j['nombre'])}   {j['motif']}".rstrip() for j in e.get("jours") or [])


def lignes_partage(e):
    """Ce que contient un évènement ou un compteur, en clair : montré avant l'envoi et à la réception."""
    import agenda_complet as ag
    if e["genre"] == "compteur":
        periode = next((nom for cle, nom in ag.choix_periodes({}, e["periode"]) if cle == e["periode"]), "")
        unite = next((nom for cle, nom in ag.choix_unites({}, e["unite"]) if cle == e["unite"]), "")
        plafond = _T('sans plafond') if e["plafond"] is None else _TF('Plafond : {0}', (ag.fmt_nombre(e['plafond'])))
        lignes = [_TF('Unité : {0}', (unite)), _TF('Période : {0}', (periode)), plafond]
        if e.get("jours"):
            total = round(sum(j["nombre"] for j in e["jours"]), 4)
            lignes.append(_TF('Nombres : {0}, total {1}', (len(e['jours'])), (ag.fmt_nombre(total) or '0')))
        return lignes
    f = lambda iso: datetime.strptime(iso, "%Y-%m-%d").strftime("%d/%m/%Y")
    if e["du"] == e["au"]:
        quand = f(e["du"]) + (f"  {e['deb']}" if e["deb"] else "") + (f" - {e['fin']}" if e["fin"] else "")
    else:
        a, b = f"{f(e['du'])} {e['deb']}".strip(), f"{f(e['au'])} {e['fin']}".strip()
        quand = _TF('Du {0} au {1}', (a), (b))
    lignes = [quand]
    if e["journee"]:
        lignes.append(_T('Toute la journée'))
    if e["rep"]:
        fois = next(nom for cle, nom in ag.REPETITIONS if cle == e["rep"])
        lignes.append(_TF("🔁 {0}, jusqu'au {1}", (fois), (f(e['jusqu']))))
        if e["exceptions"]:
            lignes.append(_TF('Dates supprimées : {0}', (len(e['exceptions']))))
    if e["lieu"]:
        lignes.append(_TF('Lieu : {0}', (e['lieu'])))
    if e["rappel"] >= 0:
        delai = next((nom for m, nom in ag.DELAIS_RAPPEL if m == e["rappel"]), None) or _TF('{0} minutes avant', (e['rappel']))
        lignes.append(_TF('Rappel : {0}', (delai)))
    return lignes


def _cle_partage(code, sel):
    import hashlib
    return hashlib.pbkdf2_hmac("sha256", code.encode("utf-8"), sel, TOURS_PARTAGE, 32)


def ecrire_partage(element, code=""):
    """Octets du fichier à envoyer. Lent avec un code (calcul de la clé)."""
    import base64
    contenu = _contenu_partage(element)
    if contenu is None:
        raise PartageRefuse(_T("Il n'y a rien à partager."))
    d = {"type": TYPE_PARTAGE, "version": VERSION_PARTAGE}
    if code:
        from cryptography.hazmat.primitives.ciphers.aead import AESGCM
        sel, iv = os.urandom(16), os.urandom(12)
        donnees = AESGCM(_cle_partage(code, sel)).encrypt(
            iv, json.dumps(contenu, ensure_ascii=False).encode("utf-8"), None)
        d["chiffre"] = {"sel": base64.b64encode(sel).decode("ascii"), "iv": base64.b64encode(iv).decode("ascii"),
                        "donnees": base64.b64encode(donnees).decode("ascii")}
    else:
        d["contenu"] = contenu
    octets = json.dumps(d, ensure_ascii=False, indent=2).encode("utf-8")
    if len(octets) > TAILLE_PARTAGE_MAX:
        raise PartageRefuse(_T('Ce texte est trop long pour être partagé.'))
    return octets


def lire_partage(chemin):
    """(élément, None) si le fichier est en clair, (None, partie chiffrée) s'il faut un code."""
    try:
        with open(chemin, "rb") as f:
            octets = f.read(TAILLE_PARTAGE_MAX + 1)
    except OSError:
        raise PartageRefuse(_T('Ce fichier ne peut pas être lu.')) from None
    refus = _T("Ce fichier n'est pas un partage de COURRIER, ou il est abîmé.")
    if len(octets) > TAILLE_PARTAGE_MAX:
        raise PartageRefuse(refus)
    try:
        d = json.loads(octets.decode("utf-8-sig"))
    except (ValueError, RecursionError):
        raise PartageRefuse(refus) from None
    if not isinstance(d, dict) or d.get("type") != TYPE_PARTAGE:
        raise PartageRefuse(refus)
    if type(d.get("version")) is not int or d["version"] != VERSION_PARTAGE:
        raise PartageRefuse(_T("Ce partage vient d'une autre version : mettez COURRIER à jour."))
    if isinstance(d.get("chiffre"), dict):
        return None, d["chiffre"]
    element = _contenu_partage(d.get("contenu"))
    if element is None:
        raise PartageRefuse(refus)
    return element, None


def dechiffrer_partage(chiffre, code):
    """L'élément, ou None : mauvais code ou fichier abîmé (rien ne permet de distinguer les deux)."""
    import base64
    from cryptography.exceptions import InvalidTag
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    try:
        sel, iv, donnees = (base64.b64decode(chiffre[k], validate=True) for k in ("sel", "iv", "donnees"))
        if len(sel) != 16 or len(iv) != 12:
            return None
        clair = AESGCM(_cle_partage(code, sel)).decrypt(iv, donnees, None)
        return _contenu_partage(json.loads(clair.decode("utf-8")))
    except (KeyError, TypeError, ValueError, RecursionError, InvalidTag):
        return None


def mettre_a_jour_partage(element, prochaine_occurrence, maintenant=None):
    """Tâche déjà passée : la récurrente avance à sa prochaine date, l'unique est ajoutée sans rappel
    (sinon elle se signalerait à la minute même)."""
    if element["genre"] != "tache":
        return element
    maintenant = maintenant or datetime.now()
    quand = datetime.fromisoformat(element["date_heure"])
    if quand > maintenant:
        return element
    if element["periodicite"] == "aucune":
        return dict(element, sans_rappel=True)
    while quand <= maintenant:
        quand = prochaine_occurrence(quand, element["periodicite"])
    return dict(element, date_heure=quand.isoformat(timespec="minutes"))


def _dossier_partage():
    """Dossier du fichier à envoyer, seul dedans (le panneau de Windows reçoit tout le dossier)."""
    import tempfile
    dossier = os.path.join(tempfile.gettempdir(), "COURRIER_PARTAGE")
    os.makedirs(dossier, exist_ok=True)
    for nom in os.listdir(dossier):
        if nom.startswith(NOM_PARTAGE):
            os.remove(os.path.join(dossier, nom))
    return dossier


def dernier_partage_recu():
    """Le partage le plus récent du dossier Téléchargements, ou None."""
    from PySide6.QtCore import QStandardPaths
    dossier = QStandardPaths.writableLocation(QStandardPaths.StandardLocation.DownloadLocation)
    trouves = []
    try:
        for e in os.scandir(dossier):
            if e.is_file() and e.name.upper().startswith(NOM_PARTAGE) and e.name.lower().endswith(".json"):
                trouves.append((e.stat().st_mtime, e.path))
    except OSError:
        pass
    return max(trouves)[1] if trouves else None


class _FenetrePartage(QDialog):
    """Base des fenêtres de partage : mêmes couleurs que celle qui les ouvre."""

    def __init__(self, parent, titre, style_bouton):
        super().__init__(parent)
        self.setWindowTitle(titre)
        self.setMinimumWidth(500)
        self._style_bouton = style_bouton
        self.zone = QVBoxLayout(self)
        self.zone.setContentsMargins(18, 16, 18, 16)
        self.zone.setSpacing(10)

    def texte(self, contenu, style=""):
        """Toujours en texte brut : une balise reçue dans un partage s'affiche, elle n'agit pas."""
        lbl = QLabel()
        lbl.setTextFormat(Qt.TextFormat.PlainText)
        lbl.setWordWrap(True)
        lbl.setText(contenu)
        lbl.setStyleSheet(style)
        self.zone.addWidget(lbl)
        return lbl

    def resume(self, e):
        """Évènement ou compteur : titre, puis ses détails (voir lignes_partage)."""
        self.texte(e.get("titre") or e.get("lieu") or e.get("nom"), "font-size:13px;font-weight:bold;")
        if e["genre"] == "compteur":
            carre = QLabel()
            carre.setFixedSize(40, 20)
            carre.setStyleSheet(f"background:{e['couleur']};border:1px solid #888;")
            self.zone.addWidget(carre)
        self.texte("\n".join(lignes_partage(e)))

    def champ_code(self, invite):
        ed = QLineEdit()
        ed.setMaxLength(CODE_PARTAGE_MAX)
        ed.setPlaceholderText(invite)
        ed.setMinimumHeight(ed.sizeHint().height())       # [champs rognés]
        self.zone.addWidget(ed)
        return ed

    def ligne_boutons(self, *boutons):
        """boutons : (texte, action, style ou None)."""
        ligne = QHBoxLayout()
        for libelle, action, style in boutons:
            b = QPushButton(libelle)
            b.setStyleSheet(style or self._style_bouton)
            b.setAutoDefault(False)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(lambda _=False, a=action: a())
            ligne.addWidget(b)
        self.zone.addLayout(ligne)

    @staticmethod
    def patienter(travail):
        """Calcul de la clé : sablier pendant ce temps."""
        from PySide6.QtWidgets import QApplication
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            return travail()
        finally:
            QApplication.restoreOverrideCursor()


class FenetrePartager(_FenetrePartage):
    """Code facultatif, puis panneau Partager de Windows ou fichier copié (Ctrl+V dans WhatsApp).
    partager_fichier(fenêtre, chemin) lève OSError si Windows refuse ; None = pas de panneau."""

    def __init__(self, parent, element, style_bouton="", style_jaune="", partager_fichier=None):
        super().__init__(parent, {"note": _T('Partager la note'), "tache": _T('Partager la tâche'),
                                  "evenement": _T("Partager l'évènement"),
                                  "compteur": _T('Partager le compteur')}[element["genre"]], style_bouton)
        self._element, self._partager_fichier = element, partager_fichier
        if element["genre"] in ("evenement", "compteur"):
            self.resume(element)
        if element["genre"] == "compteur":
            self.texte(_T('Les nombres de cette période sont envoyés, avec la date et le motif de chacun.') if element.get("jours")
                       else _T('Seuls le nom et les réglages sont envoyés, sans les nombres.'), "color:#aaa;")
        self.texte(_T("La personne reçoit une copie, qu'elle peut ajouter dans son COURRIER (PC ou Android). Vos changements suivants ne lui seront pas transmis."
))
        self.ed_code = self.champ_code(_T('Code (facultatif)'))
        self.texte(_T('Avec un code (8 caractères au moins), le fichier est illisible sans lui. Donnez le code de vive voix ou par SMS, pas dans la même discussion.'
), "color:#aaa;")
        self.lbl_etat = self.texte("", "color:#e08080;")
        boutons = [(_T('  Copier le fichier  '), self._copier, None), (_T('  Fermer  '), self.reject, None)]
        if partager_fichier is not None:
            boutons.insert(0, (_T('  Partager…  '), self._partager, style_jaune))
        self.ligne_boutons(*boutons)

    def _dire(self, texte, couleur="#e08080"):
        self.lbl_etat.setStyleSheet(f"color:{couleur};")
        self.lbl_etat.setText(texte)

    def _preparer(self):
        """Écrit le fichier et rend son chemin, ou None (raison affichée)."""
        code = self.ed_code.text().strip()
        if code and len(code) < CODE_PARTAGE_MIN:
            self._dire(_T('Le code doit avoir au moins 8 caractères.'))
            self.ed_code.setFocus()
            return None
        try:
            octets = self.patienter(lambda: ecrire_partage(self._element, code))
            chemin = os.path.join(_dossier_partage(), NOM_PARTAGE + ".json")
            with open(chemin, "wb") as f:
                f.write(octets)
            return chemin
        except PartageRefuse as e:
            self._dire(str(e))
        except OSError as e:
            print(f"[PARTAGE-ELEMENT] fichier non écrit : {e}")
            self._dire(_T("Le fichier à partager n'a pas pu être préparé."))
        return None

    def _partager(self):
        chemin = self._preparer()
        if chemin is None:
            return
        try:
            self._partager_fichier(self, chemin)
            self._dire(_T('Choisissez WhatsApp, puis le contact, dans le panneau de Windows.'), "#80c080")
        except Exception as e:
            print(f"[PARTAGE-ELEMENT] refus de Windows : {e!r}")
            self._mettre_au_presse_papiers(chemin)
            self._dire(_T("Windows n'a pas ouvert son panneau de partage. Le fichier est copié : faites Ctrl+V dans la discussion WhatsApp."
))

    @staticmethod
    def _mettre_au_presse_papiers(chemin):
        from PySide6.QtCore import QMimeData, QUrl
        from PySide6.QtWidgets import QApplication
        donnees = QMimeData()
        donnees.setUrls([QUrl.fromLocalFile(chemin)])
        QApplication.clipboard().setMimeData(donnees)

    def _copier(self):
        chemin = self._preparer()
        if chemin is not None:
            self._mettre_au_presse_papiers(chemin)
            self._dire(_T('Fichier copié : faites Ctrl+V dans la discussion WhatsApp.'), "#80c080")


class FenetrePartageRecu(_FenetrePartage):
    """Contenu montré en entier, puis Ajouter ou Refuser. Après exec() accepté : self.element."""

    def __init__(self, parent, element, chiffre, prochaine_occurrence, style_bouton="", style_jaune=""):
        super().__init__(parent, _T('Partage reçu'), style_bouton)
        self.element, self._chiffre, self._prochaine = element, chiffre, prochaine_occurrence
        self._style_jaune = style_jaune
        if element is None:
            self._demander_code()
        else:
            self._montrer()

    def _demander_code(self):
        self.texte(_T("Ce partage est protégé. Tapez le code donné par la personne qui l'envoie."))
        self.ed_code = self.champ_code("Code")
        self.lbl_etat = self.texte("", "color:#e08080;")
        self.ed_code.returnPressed.connect(self._ouvrir)
        self.ligne_boutons((_T('  Ouvrir  '), self._ouvrir, self._style_jaune), (_T('  Annuler  '), self.reject, None))
        self.ed_code.setFocus()

    def _ouvrir(self):
        code = self.ed_code.text().strip()
        element = self.patienter(lambda: dechiffrer_partage(self._chiffre, code)) if code else None
        if element is None:
            self.lbl_etat.setText(_T('Mauvais code, ou fichier abîmé.'))
            self.ed_code.selectAll()
            self.ed_code.setFocus()
            return
        self.element = element
        self._vider(self.zone)
        self._montrer()
        self.adjustSize()

    def _vider(self, disposition):
        while disposition.count():
            it = disposition.takeAt(0)
            if it.widget() is not None:
                it.widget().hide()
                it.widget().deleteLater()
            elif it.layout() is not None:
                self._vider(it.layout())

    def _montrer(self):
        e = self.element = mettre_a_jour_partage(self.element, self._prochaine)
        note = e["genre"] == "note"
        self.texte({"note": _T('Note reçue'), "tache": _T('Tâche reçue'), "evenement": _T('Évènement reçu'),
                    "compteur": _T('Compteur reçu')}[e["genre"]], "color:#DAA520;font-size:14px;font-weight:bold;")
        if e["genre"] in ("evenement", "compteur"):
            self.resume(e)
        elif note:
            if e["titre"]:
                self.texte(e["titre"], "font-size:13px;font-weight:bold;")
        else:
            quand = datetime.fromisoformat(e["date_heure"]).strftime(_T('%d/%m/%Y à %H:%M'))
            repete = next((nom for nom, cle in PERIODICITES if cle == e["periodicite"] and cle != "aucune"), "")
            self.texte(quand + (f"  🔁 {repete}" if repete else ""), "font-weight:bold;")
            if e["sans_rappel"]:
                self.texte(_T('Sans rappel'), "color:#aaa;")
        contenu = e.get("texte") or e.get("desc") or liste_jours_partage(e)
        if contenu:
            apercu = QPlainTextEdit()
            apercu.setReadOnly(True)
            apercu.setPlainText(contenu)
            apercu.setMinimumHeight(140)
            self.zone.addWidget(apercu, 1)
        self.texte(_T("Rien n'est ajouté sans votre accord."), "color:#aaa;")
        self.ligne_boutons((_T('  Ajouter  '), self.accept, self._style_jaune), (_T('  Refuser  '), self.reject, None))


def recevoir_partage(parent, prochaine_occurrence, style_bouton="", style_jaune=""):
    """Bouton « Importer un partage » : choix du fichier, contrôle, accord. Rend l'élément à
    ajouter, ou None."""
    from PySide6.QtCore import QStandardPaths
    chemin = dernier_partage_recu()
    if chemin:
        question = _FenetrePartage(parent, _T('Importer un partage'), style_bouton)
        quand = datetime.fromtimestamp(os.path.getmtime(chemin)).strftime(_T('%d/%m/%Y à %H:%M'))
        question.texte(_T('Dernier partage trouvé dans Téléchargements :'))
        question.texte(f"{os.path.basename(chemin)}\n{quand}", "font-weight:bold;")
        question.ligne_boutons((_T('  Ouvrir ce partage  '), question.accept, style_jaune),
                               (_T('  Autre fichier…  '), lambda: question.done(2), None),
                               (_T('  Annuler  '), question.reject, None))
        choix = question.exec()
        question.deleteLater()
        if choix == 0:
            return None
        if choix == 2:
            chemin = None
    if not chemin:
        chemin, _ = QFileDialog.getOpenFileName(
            parent, _T('Importer un partage'),
            QStandardPaths.writableLocation(QStandardPaths.StandardLocation.DownloadLocation),
            _T('Partages COURRIER (*.json)'))
        if not chemin:
            return None
    try:
        element, chiffre = lire_partage(chemin)
    except PartageRefuse as e:
        QMessageBox.warning(parent, _T('Importer un partage'), str(e))
        return None
    fenetre = FenetrePartageRecu(parent, element, chiffre, prochaine_occurrence, style_bouton, style_jaune)
    accepte = fenetre.exec() == QDialog.DialogCode.Accepted
    element = fenetre.element
    fenetre.deleteLater()
    return element if accepte else None


def message_partage_ajoute(genre):
    """Dit où est rangé ce qui vient d'être ajouté."""
    return {"note": _T('Note ajoutée dans NOTES.'), "tache": _T('Tâche ajoutée dans TÂCHES.'),
            "evenement": _T("Évènement ajouté dans l'AGENDA."), "compteur": _T("Compteur ajouté dans l'AGENDA.")}[genre]


class FenetreNotes(QDialog):
    """[AGENDA-NOTES-CATEGORIES] 15/12/2026 (demandé) : fenêtre NOTES copiée sur la fenêtre
    TÂCHES de COURRIER : liste, formulaire dessous, section CATÉGORIES à droite.
    Indépendante : ne bloque ni l'agenda ni COURRIER. apres(id ou None) est appelé après
    chaque changement (l'agenda relit sa liste)."""

    def __init__(self, dossier_app, style_bouton="", style_jaune="", style_scrollbar="",
                 courrier=None, apres=None):
        super().__init__(None)          # comme TÂCHES : son bouton dans la barre des tâches
        import agenda_complet
        self._ag = agenda_complet
        self.dossier_app = dossier_app
        self._courrier = courrier
        self._styles_partage = (style_bouton, style_jaune)      # [PARTAGE-ELEMENT]
        self.apres = apres
        self._id_edition = None         # None = nouvelle note
        self._ecrit = False             # quelque chose a été enregistré depuis l'ouverture
        self._fermeture_prete = False
        self._liste_visible = True      # [MODIFICATION-SEULE] faux = note ouverte depuis l'AGENDA
        # formulaire tel que chargé (titre, texte, catégorie, rappel)
        self._origine = ("", "", None, None)
        # fonctions prêtées par COURRIER (calendrier, saisie de l'heure, son)
        self._outils = courrier.outils_notes() if hasattr(courrier, "outils_notes") else {}
        self.setWindowTitle("NOTES")
        # [ICONES-FENETRES] 17/12/2026 (demandé) : icône du raccourci Android
        _ico = os.path.join(dossier_app, "ICONES", "notes.ico")
        if os.path.exists(_ico):
            self.setWindowIcon(QIcon(_ico))
        self.setWindowFlags(Qt.WindowType.Window | Qt.WindowType.WindowTitleHint
                            | Qt.WindowType.WindowCloseButtonHint
                            | Qt.WindowType.WindowMinimizeButtonHint
                            | Qt.WindowType.WindowMaximizeButtonHint)
        self.setStyleSheet("""
            QDialog { background-color: #2a2a2a; }
            QWidget { background-color: #2a2a2a; color: white; font-family: Verdana; font-size: 11px; }
            QLineEdit, QPlainTextEdit, QDateEdit, QComboBox {
                background-color: #1e1e1e; color: white; border: 1px solid #5a5a5a; padding: 4px;
            }
            QLineEdit:disabled, QDateEdit:disabled, QComboBox:disabled { color: #666; border-color: #3a3a3a; }
            QComboBox QAbstractItemView {
                background-color: #1e1e1e; color: white; selection-background-color: #A52A2A;
            }
            QPlainTextEdit { font-size: 12px; }
            QListWidget {
                background-color: #1e1e1e; color: white; border: 1px solid #5a5a5a;
                outline: none; font-family: Verdana; font-size: 11px;
            }
            QListWidget::item { padding: 6px; border-bottom: 1px solid #2f2f2f; }
            QListWidget::item:selected { background-color: #A52A2A; color: white; }
        """ + style_bouton + style_scrollbar)

        cadre = QVBoxLayout(self)
        cadre.setContentsMargins(15, 15, 15, 15)
        cadre.setSpacing(10)
        racine = QHBoxLayout()
        racine.setSpacing(15)
        cadre.addLayout(racine, 1)
        layout = QVBoxLayout()
        layout.setSpacing(10)
        racine.addLayout(layout, 1)

        def _bouton(texte, slot, bulle=""):
            b = QPushButton(texte)
            b.setStyleSheet(style_bouton)
            b.setAutoDefault(False)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setToolTip(bulle)
            b.clicked.connect(lambda _=False: slot())
            return b

        self.liste = QListWidget()
        self.liste.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.liste.setItemDelegate(_DelegueNotes(self.liste))
        self.liste.itemClicked.connect(self._clic_liste)
        layout.addWidget(self.liste, 2)
        self.btn_supprimer = _bouton(_T('  Supprimer la note sélectionnée  '), self._supprimer_selection)
        layout.addWidget(self.btn_supprimer)
        trait = self.trait = QFrame()
        trait.setFrameShape(QFrame.Shape.HLine)
        trait.setStyleSheet("background-color: #5a5a5a;")
        layout.addWidget(trait)
        # [LISTE-COURSES] rappel, catégorie et titre : cachés pour la note ACHATS COURSES
        exterieur = layout
        self.zone_note = QWidget()
        layout = QVBoxLayout(self.zone_note)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(10)
        exterieur.addWidget(self.zone_note)

        # [NOTES-ORDRE-ANDROID] 20/12/2026 (demandé) : même ordre que la fiche du téléphone :
        # titre, catégorie, rappel, répétition, son, texte ; ENREGISTRER en haut à droite
        self.ed_titre = QLineEdit()
        self.ed_titre.setPlaceholderText(_T('Titre (facultatif : sinon, la première ligne du texte)'))
        self.ed_titre.setMinimumHeight(self.ed_titre.sizeHint().height())   # [champs rognés]
        layout.addWidget(self.ed_titre)
        # [REGLAGES-TACHES-NOTES] 18/12/2026 (demandé) : « Catégorie : [liste] ⚙ » ; les catégories
        # se règlent dans RÉGLAGES NOTES (plus de section CATÉGORIES à droite)
        self.section = agenda_complet.ChoixCategorieNotes(dossier_app, style_bouton, style_jaune, style_scrollbar)
        self.section.change.connect(self._categories_changees)
        layout.addWidget(self.section)

        # [AGENDA-NOTES-RAPPELS] comme TÂCHES
        # [CASE-RAPPEL] 20/12/2026 (demandé) : « Rappel » au lieu de « Aucun rappel » ;
        # pas cochée au départ, et ses réglages (date, répétition, son) sont alors cachés
        self.case_rappel = QCheckBox(_T('Rappel'))
        self.case_rappel.setToolTip(_T("Cocher pour être prévenu à la date et à l'heure choisies"))
        layout.addWidget(self.case_rappel)
        self.bloc_rappel = QWidget()
        zone = layout
        layout = QVBoxLayout(self.bloc_rappel)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(10)
        zone.addWidget(self.bloc_rappel)
        ligne_rappel = QHBoxLayout()
        ligne_rappel.addWidget(QLabel(_T('Date :')))
        self.champ_date = QDateEdit()
        self.champ_date.setCalendarPopup(True)
        self.champ_date.setDisplayFormat("dd/MM/yyyy")
        ligne_rappel.addWidget(self.champ_date)
        self.champ_heure = QLineEdit()
        self.champ_heure.setFixedWidth(70)
        self.champ_heure.setToolTip(_T('Tapez 0920 : les deux-points se posent tout seuls (9.20 ou 9:20 marchent aussi)'))
        ligne_rappel.addWidget(self.champ_heure)
        ligne_rappel.addStretch(1)
        layout.addLayout(ligne_rappel)
        ligne_repetition = QHBoxLayout()
        ligne_repetition.addWidget(QLabel(_T('Répétition :')))
        self.combo_periodicite = QComboBox()
        for libelle, cle in PERIODICITES:
            self.combo_periodicite.addItem(libelle, cle)
        ligne_repetition.addWidget(self.combo_periodicite)
        ligne_repetition.addStretch(1)
        layout.addLayout(ligne_repetition)
        # 16/12/2026 (demandé) : son remonté sous le rappel
        son = lire_son(dossier_app)
        ligne_son = QHBoxLayout()
        self.case_son = QCheckBox(_T('Son de rappel :'))
        self.case_son.setToolTip(_T('Son du rappel de cette note'))
        ligne_son.addWidget(self.case_son)
        self.champ_son = QLineEdit(son["chemin"])
        self.champ_son.setPlaceholderText(_T('Aucun fichier sélectionné'))
        ligne_son.addWidget(self.champ_son, 1)
        ligne_son.addWidget(_bouton(_T(' Fichier '), self._choisir_son))
        ligne_son.addWidget(_bouton(" ▶ ", self._ecouter_son, _T('Écouter')))
        layout.addLayout(ligne_son)
        self.case_son.clicked.connect(lambda _=False: self._son_change())     # [AGENDA-SON-PAR-RAPPEL]
        self.champ_son.editingFinished.connect(self._son_change)
        if "habiller_calendrier" in self._outils:
            self._outils["habiller_calendrier"](self.champ_date)
        if "saisie_heure_auto" in self._outils:
            self._outils["saisie_heure_auto"](self.champ_heure)
        self.case_rappel.toggled.connect(self.bloc_rappel.setVisible)

        self.ed_texte = QPlainTextEdit()
        self.ed_texte.setPlaceholderText(_T('Texte de la note…'))
        self.ed_texte.setTabChangesFocus(False)
        self.ed_titre.returnPressed.connect(self.ed_texte.setFocus)
        layout = exterieur
        layout.addWidget(self.ed_texte, 3)
        # [LISTE-COURSES] note spéciale : des lignes à cocher à la place du texte
        convertir_courses(dossier_app)
        self.zone_courses = QWidget()
        lay_c = QVBoxLayout(self.zone_courses)
        lay_c.setContentsMargins(0, 0, 0, 0)
        lay_c.setSpacing(8)
        haut_c = QHBoxLayout()
        titre_c = QLabel(_T('LISTE DES COURSES'))
        titre_c.setStyleSheet("color:#DAA520;font-size:14px;font-weight:bold;")
        haut_c.addWidget(titre_c, 1)
        haut_c.addWidget(_bouton(_T('  COURSES : produits et couleurs  '), lambda: agenda_complet.ouvrir_reglages(
            "notes", self, style_bouton, style_jaune, style_scrollbar), _T('Choisir les produits de la liste et leurs couleurs')))
        lay_c.addLayout(haut_c)
        self.courses = _ListeCourses(agenda_complet.couleur_texte_auto, self._cocher_course)
        lay_c.addWidget(self.courses, 1)
        # [COURSES-FLECHES] 29/12/2026 (demandé) : les mêmes flèches que sur le téléphone
        fleches = QHBoxLayout()
        for signe, ou, bulle in (("▲", "haut", _T('Monter le produit choisi')),
                                 ("▼", "bas", _T('Descendre le produit choisi')),
                                 ("▲▲", "tout_haut", _T('Mettre le produit choisi tout en haut')),
                                 ("▼▼", "tout_bas", _T('Mettre le produit choisi tout en bas'))):
            fleches.addWidget(_bouton(signe, lambda ou=ou: self._placer_course(ou), bulle))
        lay_c.addLayout(fleches)
        layout.addWidget(self.zone_courses, 5)
        self.ed_texte.textChanged.connect(self._maj_courses)

        # [PARTAGE-ELEMENT] ligne à part : la fenêtre ne s'élargit pas
        if "ajouter_partage" in self._outils:
            ligne_partage = QHBoxLayout()
            ligne_partage.addWidget(_bouton(_T('  Partager la note  '), self._partager_note,
                                            _T('Envoyer une copie de cette note, par WhatsApp par exemple')))
            ligne_partage.addWidget(_bouton(_T('  Importer un partage  '), self._importer_partage,
                                            _T("Ajouter ce qu'une autre personne vous a partagé")))
            layout.addLayout(ligne_partage)
        ligne = QHBoxLayout()
        ligne.addWidget(_bouton(_T('  Synchro COURRIER ANDROID  '), self._synchro_android))
        # [NOTES-ORDRE-ANDROID] remplace Ajouter / Modifier, en bas auparavant
        self.lbl_mode = QLabel(_T('Nouvelle note'))
        self.lbl_mode.setStyleSheet("font-size: 13px; font-weight: bold;")
        self.btn_valider = _bouton(_T('  Enregistrer  '), self._clic_enregistrer)
        self.btn_valider.setStyleSheet(style_jaune or style_bouton)
        haut = QHBoxLayout()
        haut.addWidget(self.lbl_mode, 1)
        haut.addWidget(self.btn_valider)
        cadre.insertLayout(0, haut)
        self.btn_annuler = _bouton(_T('  Annuler modification  '), self._annuler_edition,
                                   _T('Vide le formulaire sans rien enregistrer'))
        ligne.addWidget(self.btn_annuler)
        ligne.addWidget(_bouton(_T('  Fermer  '), self.close))
        layout.addLayout(ligne)
        self.lbl_statut = QLabel("")
        cadre.addWidget(self.lbl_statut)

        self.setMinimumSize(560, 600)
        ecran = self.screen().availableGeometry()
        self.resize(min(760, ecran.width() - 20), min(860, ecran.height() - 60))
        self._vider_rappel()
        self._charger_liste()
        self._maj_courses()
        self.ed_titre.setFocus()

    # ── liste ──
    def _charger_liste(self):
        self.liste.clear()
        cats = self._ag.lire_categories_notes(self.dossier_app)
        for n in lire_notes(self.dossier_app):
            rappel = texte_rappel(n)
            # [AGENDA-CLOCHE] 16/12/2026 (demandé) : 🔔 = rappel à venir, 🔔🔔 = avec son
            it = QListWidgetItem((self._ag.cloche_du_son(n.get("son")) if rappel and not n.get("declenche") else "")
                                 + titre_affiche(n) + (f"  —  {rappel}" if rappel else ""))
            it.setData(Qt.ItemDataRole.UserRole, n["id"])
            cat = self._ag.couleur_de_tache(n, cats)
            if cat:
                it.setData(ROLE_COULEUR, cat)
                it.setData(ROLE_COULEUR + 1, self._ag.couleur_texte_auto(cat))
            police = QFont("Verdana")
            police.setPixelSize(11)
            police.setBold(True)
            it.setFont(police)
            self.liste.addItem(it)
        self._montrer_selection()

    def _montrer_selection(self):
        self.liste.setCurrentItem(None)
        self.liste.clearSelection()
        for i in range(self.liste.count()):
            it = self.liste.item(i)
            if self._id_edition and it.data(Qt.ItemDataRole.UserRole) == self._id_edition:
                self.liste.setCurrentItem(it)
                self.liste.scrollToItem(it)

    def _categories_changees(self):
        self._ecrit = True
        # une catégorie retirée n'est pas une modification du formulaire
        if self._origine[2] not in [e["id"] for e in self._ag.lire_categories_notes(self.dossier_app)]:
            self._origine = self._origine[:2] + (None,) + self._origine[3:]
        self._charger_liste()
        self._prevenir()

    def relire(self):
        """Notes changées ailleurs (agenda, synchro) : liste relue ; le formulaire aussi,
        sauf s'il contient une saisie pas encore enregistrée."""
        if not self._non_enregistre():
            note = note_par_id(self.dossier_app, self._id_edition) if self._id_edition else None
            if note:
                self._charger(note)
            elif self._id_edition:
                self._annuler_edition()
        self._charger_liste()
        self._maj_courses()

    # ── [ACHATS-COURSES] ──
    def _maj_courses(self):
        """[LISTE-COURSES] la note ACHATS COURSES se montre en liste à cocher, les autres en texte."""
        courses = lire_courses(self.dossier_app)
        oui = bool(self._id_edition) and self._id_edition == courses["note"]
        # 19/12/2026 (demandé) : ni la liste des notes ni « Supprimer » au-dessus des courses
        for w in (self.lbl_mode, self.zone_note, self.ed_texte, self.btn_valider, self.btn_annuler):
            w.setVisible(not oui)
        for w in (self.liste, self.btn_supprimer, self.trait):
            w.setVisible(self._liste_visible and not oui)     # [MODIFICATION-SEULE]
        self.zone_courses.setVisible(oui)
        if oui:
            self.courses.montrer(self.ed_texte.toPlainText(), courses["produits"])

    def _cocher_course(self, numero, cochee):
        """Clic sur une ligne de la liste : case changée dans le texte, enregistrée aussitôt."""
        lignes = self.ed_texte.toPlainText().split("\n")
        m = LIGNE_PRODUIT.match(lignes[numero]) if numero < len(lignes) else None
        if m:
            lignes[numero] = f"{'☑' if cochee else '☐'} {m.group(2)}"
            self.ed_texte.setPlainText("\n".join(lignes))
            if not self.enregistrer_sur_place():
                self._statut(_T('Enregistrement impossible.'), "#e08080")

    def _placer_course(self, ou):
        """[COURSES-FLECHES] déplace le produit choisi (rond à droite de sa ligne)."""
        pid = next((p["id"] for p in lire_courses(self.dossier_app)["produits"]
                    if p["nom"].casefold() == self.courses.choisi), None)
        if pid is None or pid not in produits_dans_liste(self.dossier_app):
            self._statut(_T("Choisissez d'abord un produit : cliquez sur le rond, à droite de sa ligne."), "#F5DEB3")
            return
        if self.edite_les_courses() and not self.enregistrer_sur_place():
            self._statut(_T('Enregistrement impossible.'), "#e08080")
            return
        try:
            if not placer_course(self.dossier_app, pid, ou):
                return
        except OSError:
            self._statut(_T('Enregistrement impossible.'), "#e08080")
            return
        self._ecrit = True
        self.relire()
        self.courses.montrer_choisi()
        self._prevenir(self._id_edition)
        self._ag._emettre_categories("courses")      # RÉGLAGES NOTES ouverts : même ordre

    def edite_les_courses(self):
        """Vrai si la note ACHATS COURSES est dans le formulaire avec une saisie pas enregistrée."""
        return bool(self._id_edition) and self._non_enregistre() \
            and self._id_edition == lire_courses(self.dossier_app)["note"]

    def enregistrer_sur_place(self):
        """Enregistre la note du formulaire sans la quitter. Faux si c'est impossible."""
        titre, texte, cat, rappel = self._formulaire()
        if not self._id_edition or (not titre and not texte.strip()) or (rappel and not rappel[0]):
            return False
        try:
            enregistrer_note(self.dossier_app, titre, texte, self._id_edition, cat,
                             INCHANGE if rappel == self._origine[3] else rappel, self._son_choisi())
        except OSError:
            return False
        self._origine = (titre, texte, cat, rappel)
        self._ecrit = True
        self._charger_liste()
        self._prevenir(self._id_edition)
        self._ag._emettre_categories("courses")
        return True

    def _prevenir(self, nid=None):
        if self.apres is not None:
            try:
                self.apres(nid)
            except RuntimeError:        # agenda fermé entre-temps
                pass

    # ── formulaire ──
    def _formulaire(self):
        return (self.ed_titre.text().strip(), self.ed_texte.toPlainText().rstrip(),
                self.section.choisie(), self._rappel_choisi())

    # ── [AGENDA-NOTES-RAPPELS] ──
    def _poser_champs_rappel(self, dt, periodicite, avec):
        self.champ_date.setDate(QDate(dt.year, dt.month, dt.day))
        self.champ_heure.setText(f"{dt:%H:%M}")
        self.combo_periodicite.setCurrentIndex(max(self.combo_periodicite.findData(periodicite), 0))
        self.case_rappel.setChecked(avec)
        self.bloc_rappel.setVisible(avec)

    def _vider_rappel(self):
        self._poser_champs_rappel(datetime.now(), "aucune", False)

    def _rappel_choisi(self):
        """None = aucun rappel ; sinon (date_heure, périodicité), date_heure vide si
        l'heure tapée n'est pas valide."""
        if not self.case_rappel.isChecked():
            return None
        h, _, m = self.champ_heure.text().strip().replace(".", ":").rstrip(":").partition(":")
        d = self.champ_date.date()
        try:
            iso = datetime(d.year(), d.month(), d.day(), int(h), int(m or 0)).isoformat(timespec="minutes")
        except ValueError:
            iso = ""
        return iso, self.combo_periodicite.currentData()

    def _choisir_son(self):
        chemin, _ = QFileDialog.getOpenFileName(
            self, _T('Choisir un son'), os.path.dirname(self.champ_son.text()) or self.dossier_app,
            _T('Fichiers son (*.wav)'))
        if chemin:
            self.champ_son.setText(chemin)
            self._son_change()

    def _son_choisi(self):
        return self.champ_son.text().strip() if self.case_son.isChecked() else ""

    def _poser_son(self, son):
        self.case_son.setChecked(bool(son))
        if son:
            self.champ_son.setText(son)

    def _son_change(self):
        """[AGENDA-SON-PAR-RAPPEL] note déjà enregistrée : son gardé aussitôt, pour elle seule ;
        nouvelle note : avec le bouton Ajouter."""
        son = self._son_choisi()
        if self._id_edition and definir_son_note(self.dossier_app, self._id_edition, son):
            self._ecrit = True
            self._charger_liste()
            self._prevenir()
        if son and not os.path.isfile(son):
            self._statut(_T('Fichier son introuvable : choisissez-en un avec « Fichier ».'), "#e08080")

    def _ecouter_son(self):
        chemin = self.champ_son.text().strip()
        if os.path.exists(chemin) and "jouer_fichier_son" in self._outils:
            try:
                self._outils["jouer_fichier_son"](chemin)
            except Exception:
                pass

    def _non_enregistre(self):
        f = self._formulaire()
        if not self._id_edition and not f[0] and not f[1].strip():
            return False                # rien d'écrit (une catégorie seule ne compte pas)
        return f != self._origine

    def _peut_quitter(self):
        """[ENREGISTREMENT-AUTO] 16/12/2026 (demandé) : saisie en cours enregistrée sans rien
        demander. Faux = impossible (note vidée, heure illisible) : on reste dessus, la raison
        est écrite en bas ; « Annuler modification » l'abandonne."""
        return not self._non_enregistre() or self._valider()

    def _charger(self, note):
        self._id_edition = note["id"]
        self.ed_titre.setText(note.get("titre") or "")
        self.ed_texte.setPlainText(note.get("texte") or "")
        self.section.choisir(note.get("categorie"))
        self._vider_rappel()
        self._poser_son(note.get("son"))
        rappel = rappel_de(note)
        if rappel:
            try:
                self._poser_champs_rappel(datetime.fromisoformat(rappel[0]), rappel[1], True)
            except ValueError:
                pass
        self._origine = self._formulaire()
        self.lbl_mode.setText(_T('Modifier la note'))
        try:
            quand = datetime.fromisoformat(note.get("modifie", "")).strftime(_T('Modifiée le %d/%m/%Y à %H:%M'))
        except ValueError:
            quand = ""
        self._statut(quand, "#888")
        self._maj_courses()

    def ouvrir_note(self, nid=None, garder_liste=False):
        """Place la note dans le formulaire (None = nouvelle note)."""
        if nid != self._id_edition and not self._peut_quitter():
            return
        note = note_par_id(self.dossier_app, nid) if nid else None
        if not garder_liste:
            # [MODIFICATION-SEULE] 20/12/2026 (demandé) : note ouverte depuis l'AGENDA
            # (double-clic, =) = ni la liste ni « Supprimer », le formulaire seul
            self._liste_visible = note is None
            self._maj_courses()
        if note is None:
            if self._id_edition:
                self._annuler_edition()
            self.ed_titre.setFocus()
        elif nid != self._id_edition:
            self._charger(note)
            self.ed_texte.setFocus()
        self._montrer_selection()

    def _clic_liste(self, item):
        nid = item.data(Qt.ItemDataRole.UserRole)
        # différé : l'enregistrement proposé refait la liste (donc l'item cliqué)
        QTimer.singleShot(0, lambda: (self.ouvrir_note(nid, garder_liste=True), self._montrer_selection()))

    def _statut(self, texte, couleur="#80c080"):
        self.lbl_statut.setStyleSheet(f"color: {couleur};")
        self.lbl_statut.setText(texte)

    def _annuler_edition(self):
        self._id_edition = None
        self.ed_titre.clear()
        self.ed_texte.clear()
        self.section.choisir(None)
        self._vider_rappel()
        self._poser_son("")
        self._origine = ("", "", None, None)
        self.lbl_mode.setText(_T('Nouvelle note'))
        self._statut("")
        self._maj_courses()
        self._montrer_selection()

    def _clic_enregistrer(self):
        """Comme TÂCHES : note ouverte seule depuis l'AGENDA = enregistrée puis fermée ;
        avec la liste = enregistrée, formulaire prêt pour la suivante."""
        if not self._liste_visible and self._id_edition:
            self.close()                # → done() : enregistre, ou reste si c'est impossible
        else:
            self._valider()

    def _valider(self):
        titre, texte, cat, rappel = self._formulaire()
        if not titre and not texte.strip():
            self._statut(_T('Entrez un titre ou un texte pour la note.'), "#e08080")
            return False
        if rappel and not rappel[0]:
            self._statut(_T('Heure du rappel non valide.'), "#e08080")
            self.champ_heure.setFocus()
            return False
        modif = bool(self._id_edition)
        try:
            # rappel pas retouché : laissé tel quel (il a pu être signalé ou reporté depuis)
            nid = enregistrer_note(self.dossier_app, titre, texte, self._id_edition, cat,
                                   INCHANGE if rappel == self._origine[3] else rappel,
                                   self._son_choisi())
        except OSError as e:
            QMessageBox.warning(self, "NOTES", _TF('Enregistrement impossible :\n{0}', (e)))
            return False
        self._annuler_edition()
        self._charger_liste()
        self._statut(_T('Note modifiée.') if modif else _T('Note ajoutée.'))
        self._ecrit = True
        self._prevenir(nid)
        self._ag._emettre_categories("courses")     # [ACHATS-COURSES] cases relues dans RÉGLAGES NOTES
        return True

    def _supprimer_selection(self):
        item = self.liste.currentItem()
        if item is None:
            return
        if QMessageBox.question(self, _T('SUPPRIMER'), _TF('Supprimer cette note ?\n\n{0}', (item.text()))) \
                != QMessageBox.StandardButton.Yes:
            return
        supprimer_note(self.dossier_app, item.data(Qt.ItemDataRole.UserRole))
        self._ecrit = True
        self._annuler_edition()
        self._charger_liste()
        self._prevenir()

    # ── [PARTAGE-ELEMENT] ──
    def _partager_note(self):
        """Ce qui est à l'écran, enregistré ou non."""
        titre, texte = self._formulaire()[:2]
        if not titre and not texte.strip():
            self._statut(_T("Choisissez ou écrivez d'abord la note à partager."), "#e08080")
            return
        fenetre = FenetrePartager(self, {"genre": "note", "titre": titre, "texte": texte}, *self._styles_partage,
                                  partager_fichier=self._outils.get("partager_fichier"))
        fenetre.exec()
        fenetre.deleteLater()

    def _importer_partage(self):
        element = recevoir_partage(self, self._outils["prochaine_occurrence"], *self._styles_partage)
        if element is None:
            return
        try:
            self._outils["ajouter_partage"](element)
        except OSError as e:
            QMessageBox.warning(self, "NOTES", _TF('Enregistrement impossible :\n{0}', (e)))
            return
        self._ecrit = True
        self._statut(_T('Note ajoutée.') if element["genre"] == "note" else message_partage_ajoute(element["genre"]))

    def _synchro_android(self):
        if not hasattr(self._courrier, "_synchro_android") or not self._peut_quitter():
            return

        def _relire():
            try:
                self.relire()
                self._prevenir()
                self._ag._emettre_categories("courses")     # [COURSES-SYNCHRO] RÉGLAGES NOTES ouverts
            except RuntimeError:
                pass
        self._courrier._synchro_android(self, ["notes"], apres=_relire)

    def done(self, r):
        """[ENREGISTREMENT-AUTO] 16/12/2026 (demandé) : Fermer, croix et Échap passent ici :
        saisie en cours enregistrée, puis « ✓ Notes sauvegardées » comme l'AGENDA."""
        if not self._fermeture_prete:
            if not self._peut_quitter():
                return
            ecrire_son(self.dossier_app, {"actif": False, "chemin": self.champ_son.text().strip()})
            if self._ecrit:
                self._fermeture_prete = True
                self._ag.annoncer_sur(self, _T('✓   Notes sauvegardées'))
                QTimer.singleShot(self._ag.DUREE_MESSAGE_SAUVEGARDE_MS,
                                  lambda: self.done(r) if self.isVisible() else None)
                return
        super().done(r)
