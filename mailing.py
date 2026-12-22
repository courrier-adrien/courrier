"""
MAILING — Outil d'envoi de newsletter
Utilise la config SMTP de COURRIER (comptes.json)
"""
from langue import _T, _TF, _TE, _TV, _TN, _TM, langue as _LANGUE  # [LANGUE] traduire.py
import sys, os, json, csv, time, smtplib, ssl, threading
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.header import Header
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QLineEdit, QSpinBox, QFileDialog, QTextEdit,
    QComboBox, QProgressBar, QFrame, QMessageBox, QInputDialog, QScrollArea
)
from PySide6.QtCore import Qt, QThread, Signal, QTimer
from PySide6.QtGui import QFont, QColor, QPalette

DOSSIER_APP = os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "COURRIER")
FICHIER_COMPTES = os.path.join(DOSSIER_APP, "comptes.json")
FICHIER_PROGRESSION = os.path.join(DOSSIER_APP, "mailing_progression.json")
FICHIER_CARNET = os.path.join(DOSSIER_APP, "carnet_adresses.json")

STYLE = """
    QMainWindow, QWidget { background-color: #2a2a2a; color: white; font-family: Verdana; font-size: 11px; }
    QPushButton {
        background-color: #A52A2A; color: white; border: none;
        padding: 6px 14px; font-family: Verdana; font-size: 11px; font-weight: bold;
        border-bottom: 3px solid #6b1a1a; border-right: 2px solid #6b1a1a;
    }
    QPushButton:hover { background-color: #c03030; }
    QPushButton:pressed { padding-top: 8px; border-bottom: 1px solid #6b1a1a; }
    QPushButton:disabled { background-color: #555; color: #888; border-bottom: 1px solid #333; }
    QLineEdit, QSpinBox, QComboBox {
        background-color: #1e1e1e; color: white; border: 1px solid #5a5a5a;
        padding: 4px 6px; font-family: Verdana; font-size: 11px;
    }
    QTextEdit { background-color: #1a1a1a; color: #cccccc; border: 1px solid #444; font-size: 10px; }
    QProgressBar {
        background-color: #1a1a1a; border: 1px solid #555; text-align: center; color: white;
    }
    QProgressBar::chunk { background-color: #A52A2A; }
    QLabel { color: white; }
    QComboBox QAbstractItemView { background-color: #1e1e1e; color: white; selection-background-color: #A52A2A; }
"""

def _cle_secrets_linux():
    """[LINUX] 08/12/2026 : clé créée par COURRIER (voir _cle_secrets_linux
    dans courrier.py), lue seulement — jamais créée ici."""
    with open(os.path.join(DOSSIER_APP, "cle_secrets.json"), encoding="utf-8") as f:
        rangement = json.load(f).get("rangement")
    if rangement == "trousseau":
        import keyring
        cle = keyring.get_password("COURRIER ADRIEN", "cle-chiffrement-secrets")
        if not cle:
            raise OSError(_T('clé de chiffrement absente du trousseau du système'))
        return cle
    with open(os.path.join(DOSSIER_APP, ".cle_secrets"), encoding="ascii") as f:
        return f.read().strip()


def _dechiffrer_mdp(valeur):
    """Mot de passe chiffré par COURRIER (DPAPI Windows, voir
    chiffrer_secret dans courrier.py — même entropie obligatoire)."""
    import base64, ctypes
    if valeur.startswith("linux1:"):  # [LINUX] chiffré par COURRIER sous Linux
        if sys.platform == "win32":
            raise OSError(_T('mot de passe chiffré sous Linux : à ressaisir sous Windows'))
        from cryptography.fernet import Fernet
        return Fernet(_cle_secrets_linux()).decrypt(valeur[len("linux1:"):].encode("ascii")).decode("utf-8")
    if sys.platform != "win32":
        raise OSError(_T('mot de passe chiffré sous Windows : à ressaisir sous Linux'))

    class _BLOB(ctypes.Structure):
        _fields_ = [("cbData", ctypes.c_uint32), ("pbData", ctypes.POINTER(ctypes.c_char))]

    donnees = base64.b64decode(valeur[len("dpapi:"):])
    t1 = ctypes.create_string_buffer(donnees, len(donnees))
    t2 = ctypes.create_string_buffer(b"COURRIER-comptes-v1", 19)
    entree = _BLOB(len(donnees), ctypes.cast(t1, ctypes.POINTER(ctypes.c_char)))
    entropie = _BLOB(19, ctypes.cast(t2, ctypes.POINTER(ctypes.c_char)))
    sortie = _BLOB()
    if not ctypes.windll.crypt32.CryptUnprotectData(ctypes.byref(entree), None, ctypes.byref(entropie),
                                                    None, None, 0x1, ctypes.byref(sortie)):
        raise OSError(_T('DPAPI : déchiffrement impossible'))
    try:
        return ctypes.string_at(sortie.pbData, sortie.cbData).decode("utf-8")
    finally:
        ctypes.windll.kernel32.LocalFree(sortie.pbData)

def charger_comptes():
    try:
        with open(FICHIER_COMPTES, encoding="utf-8") as f:
            comptes = json.load(f)
    except Exception:
        return []
    for c in comptes:
        if isinstance(c, dict) and c.get("mdp_chiffre"):
            try:
                c["mdp"] = _dechiffrer_mdp(c["mdp_chiffre"])
            except Exception as e:
                print(f"Mot de passe illisible pour {c.get('adresse', '?')} : {e}")
                c["mdp"] = ""
        if isinstance(c, dict):
            c.setdefault("mdp", "")
    return comptes

def charger_carnet():
    """Carnet d'adresses de COURRIER : {"dossiers": [...], "contacts": [{"nom", "email", "dossier"}, ...]}"""
    try:
        with open(FICHIER_CARNET, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"dossiers": [], "contacts": []}

# Titres de colonne reconnus pour l'adresse (mêmes que l'import du carnet
# dans COURRIER), en minuscules
COLONNES_EMAIL = ("email", "e-mail", "adresse courriel", "courriel",
                  "adresse e-mail", "adresse email", "mail")


def lire_classeur(chemin):
    """Onglets d'un classeur Excel : [(titre, [ligne (tuple de valeurs), ...])].
    .xls (Excel 2003 et avant) par xlrd, sinon openpyxl (08/10/2026)."""
    if chemin.lower().endswith(".xls"):
        import xlrd
        classeur = xlrd.open_workbook(chemin)
        try:
            return [(f.name, [tuple(f.row_values(r)) for r in range(f.nrows)])
                    for f in classeur.sheets()]
        finally:
            classeur.release_resources()
    import openpyxl
    classeur = openpyxl.load_workbook(chemin, data_only=True, read_only=True)
    try:
        return [(f.title, list(f.iter_rows(values_only=True))) for f in classeur.worksheets]
    finally:
        classeur.close()


def _contexte_ssl():
    """Sécurité (22/12/2026, audit) : sans contexte, smtplib ne vérifie PAS le certificat
    du serveur, et le mot de passe pouvait partir vers un faux serveur. Mêmes certificats
    que COURRIER (_nouveau_contexte_ssl) : certifi + magasin Windows (antivirus)."""
    try:
        import certifi
        contexte = ssl.create_default_context(cafile=certifi.where())
    except Exception:
        contexte = ssl.create_default_context()
    try:
        contexte.load_default_certs()
    except Exception:
        pass
    return contexte


def connexion_smtp(compte):
    if not compte.get("ssl_direct", False):
        serveur = smtplib.SMTP("127.0.0.1", 1587)
    elif compte.get("smtp_starttls", False) or compte.get("smtp_port") == 587:
        # Port 587 = toujours STARTTLS, même pour un compte saisi à la main.
        host = compte.get("smtp_host", "")
        port = compte.get("smtp_port", 587)
        serveur = smtplib.SMTP(host, port)
        serveur.starttls(context=_contexte_ssl())
    else:
        host = compte.get("smtp_host", "")
        port = compte.get("smtp_port", 465)
        serveur = smtplib.SMTP_SSL(host, port, context=_contexte_ssl())
    serveur.login(compte["adresse"], compte["mdp"])
    return serveur


class ThreadEnvoi(QThread):
    signal_log       = Signal(str)
    signal_progress  = Signal(int, int)   # envoyé, total
    signal_fini      = Signal(str)        # message final
    signal_countdown = Signal(int)        # secondes restantes

    def __init__(self, compte, destinataires, sujet, corps_html,
                 intervalle, index_debut=0):
        super().__init__()
        self.compte       = compte
        self.destinataires = destinataires
        self.sujet        = sujet
        self.corps_html   = corps_html
        self.intervalle   = intervalle
        self.index_debut  = index_debut
        self._stop        = False
        self._pause       = False

    def stop(self):   self._stop  = True
    def pause(self):  self._pause = True
    def reprendre(self): self._pause = False

    def run(self):
        total   = len(self.destinataires)
        envoyes = self.index_debut

        for i, email in enumerate(self.destinataires[self.index_debut:], self.index_debut):
            # Gestion pause
            while self._pause and not self._stop:
                time.sleep(0.5)
            if self._stop:
                self._sauvegarder_progression(i)
                self.signal_fini.emit(_TF('Arrêté à {0}/{1}. Reprise possible.', (i), (total)))
                return

            # Connexion et envoi
            try:
                smtp = connexion_smtp(self.compte)
                from email.utils import formatdate
                msg = MIMEMultipart("alternative")
                msg["From"]    = f"{self.compte.get('nom', '')} <{self.compte['adresse']}>"
                msg["To"]      = email
                msg["Subject"] = Header(self.sujet, "utf-8")
                msg["Date"]    = formatdate(localtime=True)
                msg.attach(MIMEText(self.corps_html, "html", "utf-8"))
                smtp.sendmail(self.compte["adresse"], [email], msg.as_bytes())
                smtp.quit()
                envoyes += 1
                self.signal_progress.emit(envoyes, total)
                self.signal_log.emit(f"✓ {email}")
                self._sauvegarder_progression(i + 1)
            except Exception as e:
                self.signal_log.emit(f"✗ {email} — {e}")

            # Attendre avec décompte sauf si dernier
            if i < total - 1 and not self._stop:
                for sec in range(self.intervalle, 0, -1):
                    if self._stop:
                        break
                    while self._pause and not self._stop:
                        time.sleep(0.5)
                    self.signal_countdown.emit(sec)
                    time.sleep(1)
                self.signal_countdown.emit(0)

        self.signal_fini.emit(_TF('Terminé ! {0}/{1} mails envoyés.', (envoyes), (total)))

    def _sauvegarder_progression(self, index):
        try:
            with open(FICHIER_PROGRESSION, "w", encoding="utf-8") as f:
                json.dump({
                    "index": index,
                    "total": len(self.destinataires),
                    "sujet": self.sujet,
                    "compte": self.compte.get("adresse", ""),
                }, f, ensure_ascii=False, indent=2)
        except Exception:
            pass


class FenetreMailing(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("MAILING")
        # Minimum réduit (15/10/2026) : à 150 % sur un écran 1080p, 700 px
        # logiques dépassaient la hauteur utile et les boutons du bas
        # passaient sous la barre des tâches.
        self.setMinimumSize(600, 340)
        self.setStyleSheet(STYLE)
        self.thread_envoi = None
        self.destinataires = []
        self.corps_html = ""
        self._init_ui()
        self._ajuster_a_l_ecran()
        self._charger_comptes()
        self._verifier_progression()

        # Cacher la console
        try:
            import ctypes
            ctypes.windll.user32.ShowWindow(
                ctypes.windll.kernel32.GetConsoleWindow(), 0)
        except Exception:
            pass

    def _init_ui(self):
        # Contenu dans une zone défilante (invisible quand tout tient) ;
        # CONSOLE / FERMER restent hors défilement, toujours visibles.
        central = QWidget()
        self.setCentralWidget(central)
        layout_central = QVBoxLayout(central)
        layout_central.setContentsMargins(0, 0, 0, 10)
        layout_central.setSpacing(0)
        self.zone_defilante = QScrollArea()
        self.zone_defilante.setWidgetResizable(True)
        self.zone_defilante.setFrameShape(QFrame.Shape.NoFrame)
        self.zone_defilante.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.contenu = QWidget()
        self.zone_defilante.setWidget(self.contenu)
        layout_central.addWidget(self.zone_defilante, 1)
        layout = QVBoxLayout(self.contenu)
        layout.setContentsMargins(20, 15, 20, 5)
        layout.setSpacing(10)

        # Titre
        titre = QLabel("MAILING")
        titre.setStyleSheet("color: #A52A2A; font-size: 16px; font-weight: bold; padding: 5px 0;")
        layout.addWidget(titre)

        sep = QFrame(); sep.setFrameShape(QFrame.Shape.HLine); sep.setStyleSheet("color: #A52A2A;")
        layout.addWidget(sep)

        # Compte expéditeur
        h_compte = QHBoxLayout()
        h_compte.addWidget(QLabel(_T('Compte expéditeur :')))
        self.combo_compte = QComboBox()
        self.combo_compte.setMinimumWidth(300)
        h_compte.addWidget(self.combo_compte)
        h_compte.addStretch(1)
        layout.addLayout(h_compte)

        # Sujet
        h_sujet = QHBoxLayout()
        h_sujet.addWidget(QLabel(_T('Sujet :')))
        self.champ_sujet = QLineEdit()
        self.champ_sujet.setPlaceholderText(_T('Objet de la newsletter...'))
        h_sujet.addWidget(self.champ_sujet)
        layout.addLayout(h_sujet)

        # Fichiers
        h_csv = QHBoxLayout()
        self.lbl_csv = QLabel(_T('Aucun fichier CSV chargé'))
        self.lbl_csv.setStyleSheet("color: #888;")
        btn_csv = QPushButton(_T('CHARGER CSV'))
        btn_csv.clicked.connect(self._charger_csv)
        h_csv.addWidget(btn_csv)
        h_csv.addWidget(self.lbl_csv, 1)
        layout.addLayout(h_csv)

        # Destinataires pris dans un dossier du carnet d'adresses (07/10/2026)
        h_carnet = QHBoxLayout()
        self.lbl_carnet = QLabel(_T("Aucun groupe d'adresses chargé"))
        self.lbl_carnet.setStyleSheet("color: #888;")
        btn_carnet = QPushButton(_T('CHARGER GROUPE ADRESSES'))
        btn_carnet.clicked.connect(self._charger_dossier_carnet)
        h_carnet.addWidget(btn_carnet)
        h_carnet.addWidget(self.lbl_carnet, 1)
        layout.addLayout(h_carnet)

        # Destinataires pris dans un classeur Excel, .xlsx ou .xls (08/10/2026)
        h_excel = QHBoxLayout()
        self.lbl_excel = QLabel(_T('Aucun classeur Excel chargé'))
        self.lbl_excel.setStyleSheet("color: #888;")
        btn_excel = QPushButton(_T('CHARGER EXCEL'))
        btn_excel.clicked.connect(self._charger_excel)
        h_excel.addWidget(btn_excel)
        h_excel.addWidget(self.lbl_excel, 1)
        layout.addLayout(h_excel)

        h_html = QHBoxLayout()
        self.lbl_html = QLabel(_T('Aucun fichier HTML chargé'))
        self.lbl_html.setStyleSheet("color: #888;")
        btn_html = QPushButton(_T('CHARGER HTML'))
        btn_html.clicked.connect(self._charger_html)
        h_html.addWidget(btn_html)
        h_html.addWidget(self.lbl_html, 1)
        layout.addLayout(h_html)

        # Intervalle
        h_interval = QHBoxLayout()
        h_interval.addWidget(QLabel(_T('Intervalle entre envois :')))
        self.spin_intervalle = QSpinBox()
        self.spin_intervalle.setRange(10, 300)
        self.spin_intervalle.setValue(30)
        self.spin_intervalle.setSuffix(_T(' secondes'))
        self.spin_intervalle.setFixedWidth(130)
        h_interval.addWidget(self.spin_intervalle)
        h_interval.addStretch(1)
        layout.addLayout(h_interval)

        # Progression
        self.progress = QProgressBar()
        self.progress.setFixedHeight(22)
        self.progress.setFormat("%v / %m (%p%)")
        layout.addWidget(self.progress)

        self.lbl_statut = QLabel(_T('Prêt.'))
        self.lbl_statut.setStyleSheet("color: #aaaaaa; font-style: italic;")
        layout.addWidget(self.lbl_statut)

        self.lbl_countdown = QLabel("")
        self.lbl_countdown.setStyleSheet(
            "color: #A52A2A; font-size: 18px; font-weight: bold; qproperty-alignment: AlignCenter;")
        self.lbl_countdown.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_countdown.setFixedHeight(30)
        layout.addWidget(self.lbl_countdown)

        # Boutons d'action
        h_actions = QHBoxLayout()
        self.btn_lancer = QPushButton(_T("LANCER L'ENVOI"))
        # Jaune clair de COURRIER (blé #F5DEB3, 05/12/2026, demandé) ;
        # grisé comme les autres pendant l'envoi
        self.btn_lancer.setStyleSheet(
            "QPushButton { background-color: #F5DEB3; color: black;"
            " border-bottom: 3px solid #CD853F; border-right: 2px solid #CD853F; }"
            "QPushButton:hover { background-color: #FFE9C2; }"
            "QPushButton:pressed { border-bottom: 1px solid #CD853F; }"
            "QPushButton:disabled { background-color: #555; color: #888; border-bottom: 1px solid #333; }")
        self.btn_lancer.clicked.connect(self._lancer)

        self.btn_pause = QPushButton("PAUSE")
        self.btn_pause.setEnabled(False)
        self.btn_pause.clicked.connect(self._pause)

        self.btn_stop = QPushButton(_T('ARRÊTER'))
        self.btn_stop.setEnabled(False)
        self.btn_stop.clicked.connect(self._stop)

        self.btn_reprendre = QPushButton(_T('REPRENDRE'))
        self.btn_reprendre.clicked.connect(self._reprendre_progression)
        self.btn_reprendre.setEnabled(False)

        h_actions.addWidget(self.btn_lancer)
        h_actions.addWidget(self.btn_pause)
        h_actions.addWidget(self.btn_stop)
        h_actions.addSpacing(20)
        h_actions.addWidget(self.btn_reprendre)
        h_actions.addStretch(1)
        layout.addLayout(h_actions)

        sep2 = QFrame(); sep2.setFrameShape(QFrame.Shape.HLine); sep2.setStyleSheet("color: #444;")
        layout.addWidget(sep2)

        # Log
        log_lbl = QLabel(_T("Journal d'envoi :"))
        log_lbl.setStyleSheet("color: #888; font-size: 10px;")
        layout.addWidget(log_lbl)
        self.log = QTextEdit()
        self.log.setReadOnly(True)
        self.log.setMinimumHeight(110)
        self.log.setStyleSheet("background-color: #1a1a1a; color: #cccccc; border: 1px solid #444; font-family: Verdana; font-size: 14px;")
        layout.addWidget(self.log)

        # Boutons CONSOLE / FERMER (style global de l'appli, pas d'override)
        h_bas = QHBoxLayout()
        h_bas.setContentsMargins(20, 0, 20, 0)
        h_bas.addStretch(1)
        btn_console = QPushButton("CONSOLE")
        btn_console.clicked.connect(self._basculer_console)
        h_bas.addWidget(btn_console)

        btn_fermer = QPushButton(_T('FERMER'))
        btn_fermer.clicked.connect(self.close)
        h_bas.addWidget(btn_fermer)
        layout_central.addLayout(h_bas)

    def _ajuster_a_l_ecran(self):
        """Taille initiale bornée à la zone utile de l'écran (hors barre des
        tâches), fenêtre centrée. Utile à 150 % ou plus : si le contenu ne
        tient pas, la zone défilante prend le relais."""
        ecran = self.screen() or QApplication.primaryScreen()
        if ecran is None:
            self.resize(800, 760)
            return
        dispo = ecran.availableGeometry()
        cadre = 40  # barre de titre + bordures (logique), avant affichage
        voulu_h = self.contenu.sizeHint().height() + 50  # + ligne CONSOLE / FERMER
        largeur = min(max(800, self.contenu.sizeHint().width() + 20), dispo.width() - 20)
        hauteur = min(max(voulu_h, 700), dispo.height() - cadre)
        self.resize(largeur, hauteur)
        self.move(dispo.x() + (dispo.width() - largeur) // 2,
                  dispo.y() + max(0, (dispo.height() - cadre - hauteur) // 2))

    def showEvent(self, event):
        super().showEvent(event)
        if not getattr(self, "_recentree", False):
            self._recentree = True
            QTimer.singleShot(0, self._recentrer_avec_cadre)

    def _recentrer_avec_cadre(self):
        """Une fois affichée, réduit si besoin et centre la fenêtre dans la
        zone utile de l'écran. Sous Windows, mesures prises directement à
        Windows (pixels physiques) : à 150 % avec la barre des tâches en
        haut, Qt renvoie une zone utile dont le coin haut-gauche n'est pas
        mis à l'échelle (124 au lieu de 83), d'où une fenêtre trop basse
        (remonté le 15/10/2026)."""
        if sys.platform == "win32":
            try:
                self._recentrer_windows()
                return
            except Exception:
                pass
        ecran = self.screen() or QApplication.primaryScreen()
        if ecran is None:
            return
        dispo = ecran.availableGeometry()
        marge = 8
        cadre_h = self.frameGeometry().height() - self.geometry().height()
        cadre_l = self.frameGeometry().width() - self.geometry().width()
        hauteur = min(self.height(), dispo.height() - cadre_h - 2 * marge)
        largeur = min(self.width(), dispo.width() - cadre_l - 2 * marge)
        if (largeur, hauteur) != (self.width(), self.height()):
            self.resize(largeur, hauteur)
        total_h = hauteur + cadre_h
        total_l = largeur + cadre_l
        self.move(dispo.x() + max(0, (dispo.width() - total_l) // 2),
                  dispo.y() + max(0, (dispo.height() - total_h) // 2))

    def _recentrer_windows(self):
        import ctypes, math
        from ctypes import wintypes

        class MONITORINFO(ctypes.Structure):
            _fields_ = [("cbSize", wintypes.DWORD), ("rcMonitor", wintypes.RECT),
                        ("rcWork", wintypes.RECT), ("dwFlags", wintypes.DWORD)]

        user32 = ctypes.windll.user32
        hwnd = wintypes.HWND(int(self.winId()))

        def rectangles():
            # Rectangle Windows + rectangle visible (sans bordures invisibles)
            r = wintypes.RECT()
            user32.GetWindowRect(hwnd, ctypes.byref(r))
            v = wintypes.RECT()
            if ctypes.windll.dwmapi.DwmGetWindowAttribute(
                    hwnd, 9, ctypes.byref(v), ctypes.sizeof(v)) != 0:
                v = r
            return r, v

        info = MONITORINFO()
        info.cbSize = ctypes.sizeof(MONITORINFO)
        user32.GetMonitorInfoW(user32.MonitorFromWindow(hwnd, 2), ctypes.byref(info))
        zone = info.rcWork
        zone_l = zone.right - zone.left
        zone_h = zone.bottom - zone.top
        dpr = self.devicePixelRatioF() or 1.0
        marge = round(8 * dpr)

        r, v = rectangles()
        trop_h = (v.bottom - v.top) - (zone_h - 2 * marge)
        trop_l = (v.right - v.left) - (zone_l - 2 * marge)
        if trop_h > 0 or trop_l > 0:
            self.resize(self.width() - max(0, math.ceil(trop_l / dpr)),
                        self.height() - max(0, math.ceil(trop_h / dpr)))
            QApplication.processEvents()
            r, v = rectangles()

        vis_l = v.right - v.left
        vis_h = v.bottom - v.top
        x = zone.left + max(0, (zone_l - vis_l) // 2) - (v.left - r.left)
        y = zone.top + max(0, (zone_h - vis_h) // 2) - (v.top - r.top)
        # SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE
        user32.SetWindowPos(hwnd, None, x, y, 0, 0, 0x0001 | 0x0004 | 0x0010)

    def _charger_comptes(self):
        comptes = charger_comptes()
        self.comptes = comptes
        for c in comptes:
            self.combo_compte.addItem(c.get("adresse", ""), c)

    def _charger_csv(self):
        chemin, _ = QFileDialog.getOpenFileName(
            self, _T('Charger la liste CSV'), DOSSIER_APP, "CSV (*.csv *.txt)")
        if not chemin:
            return
        emails = []
        try:
            with open(chemin, encoding="utf-8", errors="ignore") as f:
                for ligne in f:
                    email = ligne.strip().strip(";,").strip()
                    if "@" in email and "." in email:
                        emails.append(email)
        except Exception as e:
            QMessageBox.critical(self, _T('Erreur'), str(e))
            return
        self.destinataires = emails
        self.lbl_csv.setText(_TF('{0} adresses chargées — {1}', (len(emails)), (os.path.basename(chemin))))
        self.lbl_csv.setStyleSheet("color: #80c080;")
        self.progress.setMaximum(len(emails))
        self._reinitialiser_sources(sauf=self.lbl_csv)

    def _reinitialiser_sources(self, sauf):
        """Une seule source de destinataires à la fois (CSV, dossier ou
        Excel) : la dernière chargée remplace les autres, dont l'étiquette
        revient à "Aucun … chargé"."""
        for lbl, texte in ((self.lbl_csv, _T('Aucun fichier CSV chargé')),
                           (self.lbl_carnet, _T("Aucun groupe d'adresses chargé")),
                           (self.lbl_excel, _T('Aucun classeur Excel chargé'))):
            if lbl is not sauf:
                lbl.setText(texte)
                lbl.setStyleSheet("color: #888;")

    def _charger_excel(self):
        """Adresses lues dans un classeur Excel (.xlsx, .xlsm ou .xls d'Excel
        2003) : colonne Email (ou E-mail, Courriel, Mail...) si l'onglet en
        a une, sinon toute cellule contenant une adresse. Avec plusieurs
        onglets, on choisit lequel (un export Excel du carnet de COURRIER a
        un onglet par dossier)."""
        chemin, _ = QFileDialog.getOpenFileName(
            self, _T('Charger un classeur Excel'), DOSSIER_APP, _T('Classeur Excel (*.xlsx *.xlsm *.xls)'))
        if not chemin:
            return
        try:
            feuilles = lire_classeur(chemin)
        except Exception as e:
            QMessageBox.critical(self, _T('Erreur'), _TF('Impossible de lire le classeur :\n{0}', (e)))
            return
        utilisables = []
        for titre, lignes in feuilles:
            if not lignes:
                continue
            entete = [str(c or "").strip().lower() for c in lignes[0]]
            i_email = next((entete.index(n) for n in COLONNES_EMAIL if n in entete), None)
            emails, vus = [], set()
            for ligne in (lignes[1:] if i_email is not None else lignes):
                cellules = [ligne[i_email]] if i_email is not None and i_email < len(ligne) else ligne
                for v in cellules:
                    email = str(v or "").strip().strip(";,").strip()
                    if "@" in email and "." in email and " " not in email:
                        if email.lower() not in vus:
                            vus.add(email.lower())
                            emails.append(email)
                        break  # une adresse par ligne
            if emails:
                utilisables.append((titre, emails))
        if not utilisables:
            QMessageBox.warning(self, _T('Attention'), _T('Aucune adresse email trouvée dans ce classeur.'))
            return
        # Onglet récapitulatif d'un export du carnet : proposé en dernier
        utilisables.sort(key=lambda o: o[0].strip().upper() == _TE('TOUS LES CONTACTS'))
        if len(utilisables) == 1:
            titre, emails = utilisables[0]
        else:
            libelles = [f"{t}  ({len(e)})" for t, e in utilisables]
            choix, ok = QInputDialog.getItem(
                self, _T('Classeur Excel'), _T("Envoyer le mailing aux adresses de l'onglet :"),
                libelles, 0, False)
            if not ok:
                return
            titre, emails = utilisables[libelles.index(choix)]
        self.destinataires = emails
        self.lbl_excel.setText(_TF('{0} adresses chargées — {1}, onglet « {2} »', (len(emails)), (os.path.basename(chemin)), (titre)))
        self.lbl_excel.setStyleSheet("color: #80c080;")
        self.progress.setMaximum(len(emails))
        self._reinitialiser_sources(sauf=self.lbl_excel)

    def _charger_dossier_carnet(self):
        carnet = charger_carnet()
        contacts = carnet.get("contacts", [])
        nb_par_dossier = {}
        for c in contacts:
            d = c.get("dossier", "")
            nb_par_dossier[d] = nb_par_dossier.get(d, 0) + 1
        dossiers = sorted((d for d in carnet.get("dossiers", []) if nb_par_dossier.get(d)),
                          key=str.casefold)
        if not dossiers:
            QMessageBox.warning(self, _T('Attention'),
                _T('Aucun groupe contenant des adresses dans le carnet.'))
            return
        libelles = [f"{d}  ({nb_par_dossier[d]})" for d in dossiers]
        choix, ok = QInputDialog.getItem(
            self, _T("Groupe d'adresses"), _T('Envoyer le mailing au groupe :'),
            libelles, 0, False)
        if not ok:
            return
        dossier = dossiers[libelles.index(choix)]

        # Adresses valides du dossier, sans doublons (casse ignorée)
        emails, vus = [], set()
        for c in contacts:
            if c.get("dossier", "") != dossier:
                continue
            email = (c.get("email") or "").strip()
            if "@" in email and "." in email and email.lower() not in vus:
                vus.add(email.lower())
                emails.append(email)
        if not emails:
            QMessageBox.warning(self, _T('Attention'),
                _TF('Le groupe « {0} » ne contient aucune adresse valide.', (dossier)))
            return
        self.destinataires = emails
        self.lbl_carnet.setText(_TF('{0} adresses chargées — groupe « {1} »', (len(emails)), (dossier)))
        self.lbl_carnet.setStyleSheet("color: #80c080;")
        self.progress.setMaximum(len(emails))
        self._reinitialiser_sources(sauf=self.lbl_carnet)

    def _charger_html(self):
        chemin, _ = QFileDialog.getOpenFileName(
            self, _T('Charger le modèle HTML'), DOSSIER_APP, "HTML (*.html *.htm)")
        if not chemin:
            return
        try:
            with open(chemin, encoding="utf-8") as f:
                self.corps_html = f.read()
        except Exception as e:
            QMessageBox.critical(self, _T('Erreur'), str(e))
            return
        self.lbl_html.setText(f"✓ {os.path.basename(chemin)}")
        self.lbl_html.setStyleSheet("color: #80c080;")

    def _verifier_progression(self):
        if not os.path.exists(FICHIER_PROGRESSION):
            return
        try:
            with open(FICHIER_PROGRESSION, encoding="utf-8") as f:
                prog = json.load(f)
            index = prog.get("index", 0)
            total = prog.get("total", 0)
            sujet = prog.get("sujet", "")
            compte = prog.get("compte", "")
            if index > 0 and index < total:
                self.btn_reprendre.setEnabled(True)
                self.btn_reprendre.setToolTip(
                    _TF('Reprendre à {0}/{1}\nSujet: {2}\nCompte: {3}', (index), (total), (sujet), (compte)))
                self.lbl_statut.setText(
                    _TF('⚠ Envoi interrompu à {0}/{1} — cliquez REPRENDRE', (index), (total)))
                self.lbl_statut.setStyleSheet("color: #e08080;")
        except Exception:
            pass

    def _lancer(self):
        if not self.destinataires:
            QMessageBox.warning(self, _T('Attention'),
                _T("Chargez d'abord un fichier CSV, un groupe d'adresses ou un classeur Excel."))
            return
        if not self.corps_html:
            QMessageBox.warning(self, _T('Attention'), _T("Chargez d'abord un fichier HTML."))
            return
        sujet = self.champ_sujet.text().strip()
        if not sujet:
            QMessageBox.warning(self, _T('Attention'), _T('Entrez le sujet du mail.'))
            return
        compte = self.combo_compte.currentData()
        if not compte:
            QMessageBox.warning(self, _T('Attention'), _T('Sélectionnez un compte expéditeur.'))
            return
        self._demarrer_envoi(compte, self.destinataires, sujet, self.corps_html, 0)

    def _reprendre_progression(self):
        try:
            with open(FICHIER_PROGRESSION, encoding="utf-8") as f:
                prog = json.load(f)
        except Exception:
            return
        index = prog.get("index", 0)
        if not self.destinataires:
            QMessageBox.warning(self, _T('Attention'),
                _T("Rechargez la même liste (CSV, groupe d'adresses ou classeur Excel) pour reprendre."))
            return
        if not self.corps_html:
            QMessageBox.warning(self, _T('Attention'),
                _T('Rechargez le même fichier HTML pour reprendre.'))
            return
        sujet = prog.get("sujet", self.champ_sujet.text().strip())
        compte = self.combo_compte.currentData()
        self.log.append(_TF('\n--- Reprise à partir de {0}/{1} ---', (index), (len(self.destinataires))))
        self._demarrer_envoi(compte, self.destinataires, sujet, self.corps_html, index)

    def _demarrer_envoi(self, compte, destinataires, sujet, corps_html, index_debut):
        intervalle = self.spin_intervalle.value()
        self.thread_envoi = ThreadEnvoi(
            compte, destinataires, sujet, corps_html, intervalle, index_debut)
        self.thread_envoi.signal_log.connect(self._on_log)
        self.thread_envoi.signal_progress.connect(self._on_progress)
        self.thread_envoi.signal_fini.connect(self._on_fini)
        self.thread_envoi.signal_countdown.connect(self._on_countdown)
        self.thread_envoi.start()
        self.btn_lancer.setEnabled(False)
        self.btn_pause.setEnabled(True)
        self.btn_stop.setEnabled(True)
        self.btn_reprendre.setEnabled(False)
        self.lbl_statut.setText(_T('Envoi en cours...'))
        self.lbl_statut.setStyleSheet("color: #80c080;")

    def _pause(self):
        if not self.thread_envoi:
            return
        if self.thread_envoi._pause:
            self.thread_envoi.reprendre()
            self.btn_pause.setText("PAUSE")
            self.lbl_statut.setText(_T('Envoi en cours...'))
        else:
            self.thread_envoi.pause()
            self.btn_pause.setText(_T('REPRENDRE'))
            self.lbl_statut.setText(_T('En pause.'))

    def _stop(self):
        if self.thread_envoi:
            self.thread_envoi.stop()
        self.btn_pause.setEnabled(False)
        self.btn_stop.setEnabled(False)

    def _on_log(self, msg):
        self.log.append(msg)
        self.log.verticalScrollBar().setValue(
            self.log.verticalScrollBar().maximum())

    def _on_progress(self, envoyes, total):
        self.progress.setValue(envoyes)
        self.lbl_statut.setText(
            _TF('Envoi en cours : {0}/{1} — {2}% — reste ~{3} min', (envoyes), (total), f"""{envoyes/total*100:.1f}""", (int((total-envoyes)*self.spin_intervalle.value()/60))

))

    def _on_fini(self, msg):
        self.lbl_statut.setText(msg)
        self.lbl_statut.setStyleSheet("color: #90EE90;")
        self.btn_lancer.setEnabled(True)
        self.btn_pause.setEnabled(False)
        self.btn_stop.setEnabled(False)
        self.log.append(f"\n✅ {msg}")
        self._effacer_countdown()
        # Supprimer progression si terminé
        if _T('Terminé') in msg:
            try: os.remove(FICHIER_PROGRESSION)
            except Exception: pass

    def _on_countdown(self, sec):
        if sec > 0:
            self.lbl_countdown.setText(_TF('Prochain envoi dans {0}s', (sec)))
        else:
            self.lbl_countdown.setText(_T('Envoi en cours...'))

    def _effacer_countdown(self):
        self.lbl_countdown.setText(_T('✅ Envoi terminé !'))
        self.lbl_countdown.setStyleSheet(
            "color: #80c080; font-size: 18px; font-weight: bold; qproperty-alignment: AlignCenter;")

    def _basculer_console(self):
        try:
            import ctypes
            hwnd = ctypes.windll.kernel32.GetConsoleWindow()
            if hwnd == 0:
                # Pas de console (lancement via pythonw.exe) : on en crée une
                # à la demande et on y reconnecte stdout/stderr.
                if ctypes.windll.kernel32.AllocConsole():
                    try:
                        nouvelle_console = open("CONOUT$", "w", encoding="utf-8", buffering=1)
                        sys.stdout = nouvelle_console
                        sys.stderr = nouvelle_console
                    except Exception:
                        pass
            else:
                visible = ctypes.windll.user32.IsWindowVisible(hwnd)
                ctypes.windll.user32.ShowWindow(hwnd, 0 if visible else 5)
        except Exception:
            pass


def main():
    app = QApplication(sys.argv)
    palette = app.palette()
    palette.setColor(QPalette.ColorRole.Highlight, QColor("#A52A2A"))
    palette.setColor(QPalette.ColorRole.HighlightedText, QColor("white"))
    app.setPalette(palette)
    fenetre = FenetreMailing()
    fenetre.show()
    sys.exit(app.exec())
