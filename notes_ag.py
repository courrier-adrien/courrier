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
import uuid
from datetime import datetime

from PySide6.QtCore import Qt, QDate, QRect, QSize, QTimer
from PySide6.QtGui import QColor, QFont, QFontMetrics, QIcon
from PySide6.QtWidgets import (QDialog, QVBoxLayout, QHBoxLayout, QLabel,
                               QLineEdit, QPlainTextEdit, QPushButton, QFrame,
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
        self.apres = apres
        self._id_edition = None         # None = nouvelle note
        self._ecrit = False             # quelque chose a été enregistré depuis l'ouverture
        self._fermeture_prete = False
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
        layout.addWidget(_bouton(_T('  Supprimer la note sélectionnée  '), self._supprimer_selection))
        trait = QFrame()
        trait.setFrameShape(QFrame.Shape.HLine)
        trait.setStyleSheet("background-color: #5a5a5a;")
        layout.addWidget(trait)

        # [AGENDA-NOTES-RAPPELS] comme TÂCHES ; « Aucun rappel » est coché au départ
        self.case_sans_rappel = QCheckBox(_T('Aucun rappel'))
        self.case_sans_rappel.setToolTip(_T("Décocher pour être prévenu à la date et à l'heure choisies"))
        layout.addWidget(self.case_sans_rappel)
        ligne_rappel = QHBoxLayout()
        ligne_rappel.addWidget(QLabel(_T('Rappel :')))
        self.champ_date = QDateEdit()
        self.champ_date.setCalendarPopup(True)
        self.champ_date.setDisplayFormat("dd/MM/yyyy")
        ligne_rappel.addWidget(self.champ_date)
        self.champ_heure = QLineEdit()
        self.champ_heure.setFixedWidth(70)
        self.champ_heure.setToolTip(_T('Tapez 0920 : les deux-points se posent tout seuls (9.20 ou 9:20 marchent aussi)'))
        ligne_rappel.addWidget(self.champ_heure)
        ligne_rappel.addSpacing(12)
        ligne_rappel.addWidget(QLabel(_T('Périodicité :')))
        self.combo_periodicite = QComboBox()
        for libelle, cle in PERIODICITES:
            self.combo_periodicite.addItem(libelle, cle)
        ligne_rappel.addWidget(self.combo_periodicite)
        ligne_rappel.addStretch(1)
        layout.addLayout(ligne_rappel)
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
        self.case_sans_rappel.toggled.connect(self._griser_rappel)

        self.lbl_mode = QLabel(_T('Nouvelle note :'))
        layout.addWidget(self.lbl_mode)
        # [REGLAGES-TACHES-NOTES] 18/12/2026 (demandé) : « Catégorie : [liste] ⚙ » ; les catégories
        # se règlent dans RÉGLAGES NOTES (plus de section CATÉGORIES à droite)
        self.section = agenda_complet.ChoixCategorieNotes(dossier_app, style_bouton, style_jaune, style_scrollbar)
        self.section.change.connect(self._categories_changees)
        layout.addWidget(self.section)
        self.ed_titre = QLineEdit()
        self.ed_titre.setPlaceholderText(_T('Titre (facultatif : sinon, la première ligne du texte)'))
        self.ed_titre.setMinimumHeight(self.ed_titre.sizeHint().height())   # [champs rognés]
        layout.addWidget(self.ed_titre)
        self.ed_texte = QPlainTextEdit()
        self.ed_texte.setPlaceholderText(_T('Texte de la note…'))
        self.ed_texte.setTabChangesFocus(False)
        self.ed_titre.returnPressed.connect(self.ed_texte.setFocus)
        layout.addWidget(self.ed_texte, 3)

        ligne = QHBoxLayout()
        ligne.addWidget(_bouton(_T('  Synchro COURRIER ANDROID  '), self._synchro_android))
        self.btn_valider = _bouton(_T('  Ajouter  '), self._valider)
        ligne.addWidget(self.btn_valider)
        ligne.addWidget(_bouton(_T('  Annuler modification  '), self._annuler_edition,
                                _T('Vide le formulaire sans rien enregistrer')))
        layout.addLayout(ligne)

        bas = QHBoxLayout()
        self.lbl_statut = QLabel("")
        bas.addWidget(self.lbl_statut, 1)
        bas.addWidget(_bouton(_T('  Fermer  '), self.close))
        cadre.addLayout(bas)

        self.setMinimumSize(560, 600)
        ecran = self.screen().availableGeometry()
        self.resize(min(760, ecran.width() - 20), min(860, ecran.height() - 60))
        self._vider_rappel()
        self._charger_liste()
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
    def _griser_rappel(self, sans):
        for w in (self.champ_date, self.champ_heure, self.combo_periodicite):
            w.setEnabled(not sans)

    def _poser_champs_rappel(self, dt, periodicite, sans):
        self.champ_date.setDate(QDate(dt.year, dt.month, dt.day))
        self.champ_heure.setText(f"{dt:%H:%M}")
        self.combo_periodicite.setCurrentIndex(max(self.combo_periodicite.findData(periodicite), 0))
        self.case_sans_rappel.setChecked(sans)
        self._griser_rappel(sans)

    def _vider_rappel(self):
        self._poser_champs_rappel(datetime.now(), "aucune", True)

    def _rappel_choisi(self):
        """None = aucun rappel ; sinon (date_heure, périodicité), date_heure vide si
        l'heure tapée n'est pas valide."""
        if self.case_sans_rappel.isChecked():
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
                self._poser_champs_rappel(datetime.fromisoformat(rappel[0]), rappel[1], False)
            except ValueError:
                pass
        self._origine = self._formulaire()
        self.lbl_mode.setText(_T('Modifier la note sélectionnée :'))
        self.btn_valider.setText(_T('  Modifier  '))
        try:
            quand = datetime.fromisoformat(note.get("modifie", "")).strftime(_T('Modifiée le %d/%m/%Y à %H:%M'))
        except ValueError:
            quand = ""
        self._statut(quand, "#888")

    def ouvrir_note(self, nid=None):
        """Place la note dans le formulaire (None = nouvelle note)."""
        if nid != self._id_edition and not self._peut_quitter():
            return
        note = note_par_id(self.dossier_app, nid) if nid else None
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
        QTimer.singleShot(0, lambda: (self.ouvrir_note(nid), self._montrer_selection()))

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
        self.lbl_mode.setText(_T('Nouvelle note :'))
        self.btn_valider.setText(_T('  Ajouter  '))
        self._statut("")
        self._montrer_selection()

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

    def _synchro_android(self):
        if not hasattr(self._courrier, "_synchro_android") or not self._peut_quitter():
            return

        def _relire():
            try:
                self.relire()
                self._prevenir()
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
