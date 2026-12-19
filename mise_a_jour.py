# -*- coding: utf-8 -*-
"""Mise a jour automatique de la version diffusee de COURRIER (exe PyInstaller).

Au demarrage, verifie en arriere-plan la derniere release GitHub. Si le zip publie
est plus recent que cette build, propose de l'installer :
  1) telechargement du zip et decompression dans DOSSIER_DONNEES\\mise_a_jour ;
  2) fermeture de COURRIER (sa fermeture normale : rien n'est perdu) ;
  3) un petit script PowerShell attend la fin du processus, remplace l'exe et le
     dossier _internal (en gardant l'ancienne version jusqu'au bout, restauree en
     cas d'echec), puis relance COURRIER.
Les donnees de l'utilisateur (%LOCALAPPDATA%\\COURRIER) ne sont jamais touchees :
seul le dossier du programme est remplace.

Fichier copie dans src\\ par patch.py ; inactif hors exe (sys.frozen)."""
from langue import _T, _TF, _TE, _TV, _TN, _TM, langue as _LANGUE  # [LANGUE] traduire.py
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile

from PySide6.QtCore import QObject, QThread, QTimer, QUrl, Qt, Signal
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import QApplication, QMessageBox, QProgressBar, QProgressDialog, QStyleFactory

DEPOT_GITHUB = "courrier-adrien/courrier"
URL_API = f"https://api.github.com/repos/{DEPOT_GITHUB}/releases/latest"
URL_PAGE = f"https://github.com/{DEPOT_GITHUB}/releases/latest"
DELAI_VERIFICATION_MS = 20000  # laisse COURRIER finir de demarrer avant d'aller sur Internet
MOTIF_VERSION = re.compile(r"(\d{4}-\d{2}-\d{2})[ ._](\d{2})h(\d{2})")


def version_depuis_nom(nom):
    """'(nom du zip).2026-10-13.01h11.zip' -> '2026-10-13 01h11' (None si absent).
    Ce format se compare directement comme une chaine."""
    m = MOTIF_VERSION.search(nom or "")
    return f"{m.group(1)} {m.group(2)}h{m.group(3)}" if m else None


def version_lisible(version):
    """'2026-10-13 01h11' -> '13/10/2026 à 01h11'."""
    m = re.match(r"(\d{4})-(\d{2})-(\d{2}) (\d{2}h\d{2})", version or "")
    return _TF('{0}/{1}/{2} à {3}', (m.group(3)), (m.group(2)), (m.group(1)), (m.group(4))) if m else (version or "?")


class _Verificateur(QThread):
    resultat = Signal(object)  # dict(version, nom, url, taille) ou None

    def run(self):
        try:
            import requests
            rep = requests.get(URL_API, timeout=20,
                               headers={"Accept": "application/vnd.github+json"})
            rep.raise_for_status()
            meilleur = None
            for a in rep.json().get("assets", []):
                version = version_depuis_nom(a.get("name"))
                if (version and a.get("name", "").lower().endswith(".zip")
                        and a.get("state", "uploaded") == "uploaded"
                        and (meilleur is None or version > meilleur["version"])):
                    meilleur = {"version": version, "nom": a["name"],
                                "url": a["browser_download_url"], "taille": a.get("size") or 0}
            self.resultat.emit(meilleur)
        except Exception as e:
            print(f"[MAJ] verification impossible : {e}")
            self.resultat.emit(None)


class _Telechargeur(QThread):
    progression = Signal(int, int)  # Mo recus, Mo total
    etape = Signal(str)
    fini = Signal(str)  # dossier de la nouvelle version decompressee
    erreur = Signal(str)

    def __init__(self, info, dossier_travail, nom_exe):
        super().__init__()
        self.info = info
        self.dossier_travail = dossier_travail
        self.nom_exe = nom_exe
        self.annule = False

    def run(self):
        try:
            import requests
            shutil.rmtree(self.dossier_travail, ignore_errors=True)
            os.makedirs(self.dossier_travail, exist_ok=True)
            chemin_zip = os.path.join(self.dossier_travail, "nouvelle_version.zip")
            total = self.info["taille"]
            recu = 0
            with requests.get(self.info["url"], stream=True, timeout=60) as rep:
                rep.raise_for_status()
                total = int(rep.headers.get("Content-Length") or total or 0)
                with open(chemin_zip, "wb") as f:
                    for bloc in rep.iter_content(1024 * 1024):
                        if self.annule:
                            return
                        f.write(bloc)
                        recu += len(bloc)
                        self.progression.emit(recu // (1024 * 1024), total // (1024 * 1024))
            if total and recu != total:
                raise IOError(_TF('telechargement incomplet ({0} octets sur {1})', (recu), (total)))

            self.etape.emit(_T('Décompression de la mise à jour...'))
            dossier_extrait = os.path.join(self.dossier_travail, "extrait")
            with zipfile.ZipFile(chemin_zip) as z:
                for membre in z.infolist():
                    if self.annule:
                        return
                    z.extract(membre, dossier_extrait)
            os.remove(chemin_zip)

            # Le zip contient un seul dossier racine ("COURRIER ADRIEN\...") : on cherche
            # celui qui contient l'exe et _internal, sans dependre de son nom.
            for racine, dossiers, fichiers in os.walk(dossier_extrait):
                if self.nom_exe in fichiers and "_internal" in dossiers:
                    self.fini.emit(racine)
                    return
            raise IOError(_TF('{0} introuvable dans le zip telecharge', (self.nom_exe)))
        except Exception as e:
            if not self.annule:
                self.erreur.emit(str(e))


# Script de remplacement : tourne apres la fermeture de COURRIER. Ecrit son resultat
# dans un fichier lu au lancement suivant (message "mis a jour" ou "echec").
SCRIPT_POWERSHELL = _T('\nparam([int]$IdProcessus, [string]$Installation, [string]$Nouvelle, [string]$NomExe,\n      [string]$Resultat, [string]$Version, [int]$Relancer, [string]$Patience)\n$ErrorActionPreference = "Stop"\nfunction Ecrire-Resultat($texte) { Set-Content -LiteralPath $Resultat -Value $texte -Encoding UTF8 }\n\n# 0) Fenetre de patience (processus a part, pour que son animation ne se fige pas\n#    pendant les copies) : elle se ferme d\'elle-meme a la fin de ce script.\ntry {\n    Start-Process -FilePath "powershell.exe" -WindowStyle Hidden -ArgumentList @(\n        "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", "`"$Patience`"",\n        "-IdScript", $PID, "-Relancer", $Relancer)\n} catch {}\n\n# 1) Attendre la fin de COURRIER et de tous les processus lances depuis son dossier\n#    (fenetre MAILING, moteur web QtWebEngineProcess...). Forcer apres 90 s : la\n#    fermeture normale a deja tout enregistre a ce stade.\ntry { Wait-Process -Id $IdProcessus -Timeout 90 -ErrorAction SilentlyContinue } catch {}\n$prefixe = ($Installation.TrimEnd(\'\\\') + \'\\\').ToLower()\nfor ($i = 0; $i -lt 60; $i++) {\n    $restants = @(Get-Process -ErrorAction SilentlyContinue |\n        Where-Object { $_.Path -and $_.Path.ToLower().StartsWith($prefixe) })\n    if ($restants.Count -eq 0) { break }\n    if ($i -eq 45) { $restants | Stop-Process -Force -ErrorAction SilentlyContinue }\n    Start-Sleep -Seconds 1\n}\n\n# 2) Mettre l\'ancienne version de cote (renommage), puis copier la nouvelle.\n#    Plusieurs essais : un antivirus peut verrouiller brievement un fichier.\n$exe = Join-Path $Installation $NomExe\n$interne = Join-Path $Installation "_internal"\n$exeAncien = "$exe.ancien"\n$interneAncien = "$interne.ancien"\nRemove-Item -LiteralPath $exeAncien, $interneAncien -Recurse -Force -ErrorAction SilentlyContinue\n$deCote = $false\nfor ($i = 0; $i -lt 20 -and -not $deCote; $i++) {\n    try {\n        Rename-Item -LiteralPath $interne -NewName "_internal.ancien"\n        try { Rename-Item -LiteralPath $exe -NewName "$NomExe.ancien" }\n        catch { Rename-Item -LiteralPath $interneAncien -NewName "_internal"; throw }\n        $deCote = $true\n    } catch { Start-Sleep -Seconds 2 }\n}\nif (-not $deCote) {\n    Ecrire-Resultat "ECHEC`nLes fichiers de COURRIER ADRIEN sont restés verrouillés (antivirus ?). Rien n\'a été modifié."\n} else {\n    try {\n        Copy-Item -LiteralPath (Join-Path $Nouvelle "_internal") -Destination $interne -Recurse -Force\n        Copy-Item -LiteralPath (Join-Path $Nouvelle $NomExe) -Destination $exe -Force\n        Get-ChildItem -LiteralPath $Nouvelle -File | Where-Object { $_.Name -ne $NomExe } |\n            Copy-Item -Destination $Installation -Force\n        Remove-Item -LiteralPath $exeAncien, $interneAncien -Recurse -Force -ErrorAction SilentlyContinue\n        Ecrire-Resultat "OK`n$Version"\n    } catch {\n        # Retour a l\'ancienne version, intacte\n        $erreur = $_.Exception.Message\n        Remove-Item -LiteralPath $exe, $interne -Recurse -Force -ErrorAction SilentlyContinue\n        Rename-Item -LiteralPath $interneAncien -NewName "_internal" -ErrorAction SilentlyContinue\n        Rename-Item -LiteralPath $exeAncien -NewName $NomExe -ErrorAction SilentlyContinue\n        Ecrire-Resultat "ECHEC`nLa copie de la nouvelle version a échoué ($erreur). L\'ancienne version a été remise en place."\n    }\n}\n# Fichiers en place : la fenetre de patience l\'annonce (voir SCRIPT_PATIENCE)\ntry { Set-Content -LiteralPath (Join-Path (Split-Path -Parent $Patience) "installee") -Value "1" } catch {}\nif ($Relancer -eq 1) {\n    $nouveau = Start-Process -FilePath $exe -WorkingDirectory $Installation -PassThru\n    # La fenetre de patience reste affichee jusqu\'a l\'apparition de COURRIER (2 min maxi)\n    for ($i = 0; $i -lt 240; $i++) {\n        Start-Sleep -Milliseconds 500\n        $nouveau.Refresh()\n        if ($nouveau.HasExited -or $nouveau.MainWindowHandle -ne 0) { break }\n    }\n}\n'








































































)

# Fenetre de patience affichee pendant la fermeture, le remplacement et le redemarrage
# (aux couleurs de COURRIER, barre rouge animee). Se ferme des que le nouveau COURRIER
# est affiche (il cree le fichier "courrier_pret" a cote de ce script, 18/10/2026 :
# avant, elle restait un moment par-dessus un COURRIER deja ouvert, et l'on croyait
# l'installation inachevee), sinon quand le script principal (IdScript) est termine.
SCRIPT_PATIENCE = _T('\nparam([int]$IdScript, [int]$Relancer)\nAdd-Type -AssemblyName System.Windows.Forms, System.Drawing\n$rouge = [System.Drawing.ColorTranslator]::FromHtml("#A52A2A")\n$fond = [System.Drawing.ColorTranslator]::FromHtml("#2a2a2a")\n\n$f = New-Object System.Windows.Forms.Form\n$f.Text = "Mise à jour de COURRIER ADRIEN"\n$f.FormBorderStyle = "None"\n$f.StartPosition = "CenterScreen"\n$f.ClientSize = New-Object System.Drawing.Size(460, 140)\n$f.BackColor = $rouge          # liseré rouge autour du panneau sombre\n$f.TopMost = $true\n$f.ShowInTaskbar = $true\n\n$panneau = New-Object System.Windows.Forms.Panel\n$panneau.BackColor = $fond\n$panneau.Location = New-Object System.Drawing.Point(2, 2)\n$panneau.Size = New-Object System.Drawing.Size(456, 136)\n$f.Controls.Add($panneau)\n\n$texte = New-Object System.Windows.Forms.Label\n$texte.ForeColor = [System.Drawing.Color]::White\n$texte.Font = New-Object System.Drawing.Font("Verdana", 10)\n$texte.TextAlign = "MiddleCenter"\n$texte.Location = New-Object System.Drawing.Point(10, 14)\n$texte.Size = New-Object System.Drawing.Size(436, 70)\nif ($Relancer -eq 1) {\n    $texte.Text = "Installation de la mise à jour de COURRIER ADRIEN...`nCOURRIER ADRIEN va redémarrer tout seul.`nMerci de patienter."\n} else {\n    $texte.Text = "Installation de la mise à jour de COURRIER ADRIEN...`nMerci de patienter."\n}\n$panneau.Controls.Add($texte)\n\n$piste = New-Object System.Windows.Forms.Panel\n$piste.BackColor = [System.Drawing.ColorTranslator]::FromHtml("#1a1a1a")\n$piste.Location = New-Object System.Drawing.Point(50, 98)\n$piste.Size = New-Object System.Drawing.Size(356, 16)\n$panneau.Controls.Add($piste)\n\n$bloc = New-Object System.Windows.Forms.Panel\n$bloc.BackColor = $rouge\n$bloc.Size = New-Object System.Drawing.Size(90, 16)\n$bloc.Location = New-Object System.Drawing.Point(-90, 0)\n$piste.Controls.Add($bloc)\n\n$script:x = -90\n$script:ticks = 0\n$script:installee = $false\n$minuterie = New-Object System.Windows.Forms.Timer\n$minuterie.Interval = 25\n$minuterie.Add_Tick({\n    $script:x += 5\n    if ($script:x -gt 356) { $script:x = -90 }\n    $bloc.Left = $script:x\n    $script:ticks++\n    # Toutes les 0,5 s : le script principal est-il termine ? (securite : 5 min maxi)\n    if ($script:ticks % 20 -eq 0) {\n        if (-not $script:installee -and (Test-Path -LiteralPath (Join-Path $PSScriptRoot "installee"))) {\n            $script:installee = $true\n            if ($Relancer -eq 1) {\n                $texte.Text = "La mise à jour est installée.`nOuverture de COURRIER ADRIEN..."\n            } else {\n                $texte.Text = "La mise à jour est installée."\n            }\n        }\n        if ((Test-Path -LiteralPath (Join-Path $PSScriptRoot "courrier_pret")) -or\n            -not (Get-Process -Id $IdScript -ErrorAction SilentlyContinue) -or $script:ticks -gt 12000) {\n            $minuterie.Stop()\n            $f.Close()\n        }\n    }\n})\n$f.Add_Shown({ $minuterie.Start() })\n[System.Windows.Forms.Application]::Run($f)\n'










































































)


class GestionnaireMiseAJour(QObject):
    def __init__(self, fenetre, version_actuelle, dossier_donnees, style_boutons=""):
        super().__init__(fenetre)
        # Meme apparence que les autres boites de message de COURRIER (boutons rouges)
        self.style_boutons = style_boutons
        self.style_boites = ("QMessageBox { background-color: #2a2a2a; } QLabel { color: white; }"
                             + style_boutons)
        self.fenetre = fenetre
        self.version_actuelle = version_actuelle
        self.dossier_donnees = dossier_donnees
        self.dossier_travail = os.path.join(dossier_donnees, "mise_a_jour")
        self.fichier_prefs = os.path.join(dossier_donnees, "mise_a_jour.json")
        self.fichier_resultat = os.path.join(dossier_donnees, "mise_a_jour_resultat.txt")
        self.installation = os.path.dirname(os.path.abspath(sys.executable))
        self.nom_exe = os.path.basename(sys.executable)
        self.info = None
        self.nouvelle = None  # dossier de la version telechargee, prete a installer
        self.relancer = True
        self._verificateur = None
        self._telechargeur = None
        self._progression = None

    # ---------- demarrage ----------
    def demarrer(self):
        QApplication.instance().aboutToQuit.connect(self._arreter_threads)
        # Premier tour de la boucle Qt = fenetre principale affichee : la fenetre
        # de patience d'une mise a jour qui vient de s'installer peut se fermer
        QTimer.singleShot(0, self._signaler_courrier_pret)
        QTimer.singleShot(3000, self._annoncer_resultat_precedent)
        QTimer.singleShot(DELAI_VERIFICATION_MS, self.verifier)

    def _signaler_courrier_pret(self):
        if os.path.isdir(self.dossier_travail):
            try:
                with open(os.path.join(self.dossier_travail, "courrier_pret"), "w") as f:
                    f.write("1")
            except OSError:
                pass

    def _arreter_threads(self):
        """A la fermeture : un QThread detruit en cours d'execution fait planter Qt."""
        if self._telechargeur is not None and self._telechargeur.isRunning():
            self._telechargeur.annule = True
            self._telechargeur.wait(5000)
        if self._verificateur is not None and self._verificateur.isRunning():
            self._verificateur.wait(3000)

    def _boite(self, icone, titre, texte):
        boite = QMessageBox(self.fenetre)
        boite.setIcon(icone)
        boite.setWindowTitle(titre)
        boite.setText(texte)
        boite.setStyleSheet(self.style_boites)
        return boite

    def _annoncer_resultat_precedent(self):
        if not os.path.exists(self.fichier_resultat):
            # Restes d'une mise a jour abandonnee (telechargement interrompu, etc.)
            shutil.rmtree(self.dossier_travail, ignore_errors=True)
            return
        try:
            with open(self.fichier_resultat, encoding="utf-8-sig") as f:
                lignes = f.read().strip().splitlines()
            os.remove(self.fichier_resultat)
        except OSError:
            return
        shutil.rmtree(self.dossier_travail, ignore_errors=True)
        if lignes and lignes[0] == "OK":
            self._boite(QMessageBox.Icon.Information, _T('Mise à jour'),
                        _TF('COURRIER ADRIEN a été mis à jour (version du {0}).\n\nVos comptes, mails et réglages sont conservés.', (version_lisible(self.version_actuelle))

)).exec()
        elif lignes:
            self._boite(QMessageBox.Icon.Warning, _T('Mise à jour'),
                        _T("La mise à jour de COURRIER ADRIEN n'a pas pu être installée.\n\n")
                        + "\n".join(lignes[1:])
                        + _TF('\n\nVous pouvez la télécharger à la main :\n{0}', (URL_PAGE))).exec()

    def _prefs(self):
        try:
            with open(self.fichier_prefs, encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}

    def _sauver_prefs(self, prefs):
        try:
            with open(self.fichier_prefs, "w", encoding="utf-8") as f:
                json.dump(prefs, f, ensure_ascii=False, indent=2)
        except OSError:
            pass

    # ---------- verification ----------
    def verifier(self):
        if self._verificateur is not None or self.nouvelle is not None:
            return
        self._verificateur = _Verificateur()
        self._verificateur.resultat.connect(self._sur_resultat_verification)
        self._verificateur.finished.connect(self._fin_verificateur)
        self._verificateur.start()

    def _fin_verificateur(self):
        self._verificateur = None

    def _sur_resultat_verification(self, info):
        if not info or info["version"] <= self.version_actuelle:
            return
        if self._prefs().get("version_ignoree") == info["version"]:
            return
        self.info = info
        boite = self._boite(QMessageBox.Icon.Information, _T('Mise à jour disponible'),
                            _TF('Une nouvelle version de COURRIER ADRIEN est disponible (version du {0}).', (version_lisible(info['version']))
))
        boite.setInformativeText(
            _TF('Votre version : {0}\nTéléchargement : environ {1} Mo\n\nVos comptes, mails et réglages sont conservés.\nCOURRIER ADRIEN se fermera puis redémarrera tout seul.', (version_lisible(self.version_actuelle)), (max(1, info['taille'] // (1024 * 1024)))


))
        b_installer = boite.addButton(_T('Installer maintenant'), QMessageBox.ButtonRole.AcceptRole)
        boite.addButton(_T('Plus tard'), QMessageBox.ButtonRole.RejectRole)
        b_ignorer = boite.addButton(_T('Ignorer cette version'), QMessageBox.ButtonRole.DestructiveRole)
        boite.setDefaultButton(b_installer)
        boite.exec()
        if boite.clickedButton() is b_installer:
            self.telecharger()
        elif boite.clickedButton() is b_ignorer:
            prefs = self._prefs()
            prefs["version_ignoree"] = info["version"]
            self._sauver_prefs(prefs)

    # ---------- telechargement ----------
    def _installation_modifiable(self):
        essai = os.path.join(self.installation, ".essai_ecriture_maj")
        try:
            with open(essai, "w") as f:
                f.write("ok")
            os.remove(essai)
            return True
        except OSError:
            return False

    def telecharger(self):
        if not self._installation_modifiable():
            self._boite(
                QMessageBox.Icon.Warning, _T('Mise à jour'),
                _TF("COURRIER ADRIEN est installé dans un dossier protégé par Windows :\n{0}\n\nLa mise à jour automatique ne peut pas le modifier. Téléchargez la nouvelle version à la main (la page va s'ouvrir), ou déplacez le dossier de COURRIER ADRIEN dans C:\\COURRIER.", (self.installation)



)).exec()
            QDesktopServices.openUrl(QUrl(URL_PAGE))
            return
        total_mo = max(1, self.info["taille"] // (1024 * 1024))
        self._progression = QProgressDialog(_T('Téléchargement de la mise à jour...'), _T('Annuler'),
                                            0, total_mo, self.fenetre)
        self._progression.setWindowTitle(_T('Mise à jour de COURRIER ADRIEN'))
        self._progression.setStyleSheet("QLabel { color: white; }" + self.style_boutons)
        # Barre aux couleurs de COURRIER (17/10/2026) : sous Windows 11, le
        # style natif « windows11 » de Qt la réduit à un fin trait bleu.
        # Style Fusion sur la barre seule : il anime aussi de façon fiable la
        # barre « en cours » (décompression, plage 0..0).
        barre = QProgressBar()
        barre.setStyle(QStyleFactory.create("Fusion"))
        barre.setTextVisible(False)
        barre.setFixedHeight(16)
        barre.setStyleSheet("QProgressBar { border: 1px solid #5a5a5a; background-color: #1a1a1a; }"
                            " QProgressBar::chunk { background-color: #A52A2A; }")
        self._progression.setBar(barre)
        self._progression.setRange(0, total_mo)  # setBar ne reprend pas la plage
        # Largeur finale des l'ouverture (sinon la boite s'elargit quand le texte
        # "... 120 / 337 Mo" apparait)
        self._progression.setMinimumWidth(460)
        self._progression.setWindowModality(Qt.WindowModality.NonModal)
        self._progression.setMinimumDuration(0)
        self._progression.setAutoClose(False)
        self._progression.setAutoReset(False)
        self._progression.setValue(0)
        self._progression.canceled.connect(self._annuler_telechargement)
        self._progression.show()

        self._telechargeur = _Telechargeur(self.info, self.dossier_travail, self.nom_exe)
        self._telechargeur.progression.connect(self._sur_progression)
        self._telechargeur.etape.connect(self._sur_etape)
        self._telechargeur.fini.connect(self._sur_telechargement_fini)
        self._telechargeur.erreur.connect(self._sur_erreur_telechargement)
        self._telechargeur.start()

    def _sur_progression(self, recu, total):
        if self._progression is None:
            return
        if total and total != self._progression.maximum():
            self._progression.setMaximum(total)
        self._progression.setValue(min(recu, self._progression.maximum()))
        self._progression.setLabelText(_TF('Téléchargement de la mise à jour... {0} / {1} Mo', (recu), (self._progression.maximum())
))

    def _sur_etape(self, texte):
        if self._progression is not None:
            self._progression.setRange(0, 0)  # barre "en cours" sans pourcentage
            self._progression.setLabelText(texte)

    def _fermer_progression(self):
        if self._progression is not None:
            try:
                self._progression.canceled.disconnect(self._annuler_telechargement)
            except (RuntimeError, TypeError):
                pass
            self._progression.close()
            self._progression = None

    def _annuler_telechargement(self):
        if self._telechargeur is not None:
            self._telechargeur.annule = True
        self._fermer_progression()

    def _sur_erreur_telechargement(self, message):
        self._fermer_progression()
        shutil.rmtree(self.dossier_travail, ignore_errors=True)
        self._boite(QMessageBox.Icon.Warning, _T('Mise à jour'),
                    _TF("Le téléchargement de la mise à jour a échoué :\n{0}\n\nRien n'a été modifié. COURRIER ADRIEN vous la proposera à nouveau au prochain démarrage.", (message)

)).exec()

    def _sur_telechargement_fini(self, dossier_nouvelle):
        self._fermer_progression()
        self.nouvelle = dossier_nouvelle
        # Quoi qu'il arrive ensuite, la mise a jour s'installera a la fermeture de COURRIER.
        QApplication.instance().aboutToQuit.connect(self._lancer_remplacement)
        self.redemarrer()

    # ---------- installation ----------
    def _autres_fenetres_ouvertes(self):
        return [w for w in QApplication.topLevelWidgets()
                if w.isVisible() and w is not self.fenetre
                and w.windowType() not in (Qt.WindowType.ToolTip, Qt.WindowType.Popup)]

    def redemarrer(self):
        # Tant que l'utilisateur n'a pas confirme le redemarrage, une fermeture de
        # COURRIER par lui-meme installe la mise a jour sans relancer COURRIER.
        self.relancer = False
        autres = self._autres_fenetres_ouvertes()
        if autres:
            # Cette boite se ferme AVANT que l'utilisateur s'occupe des autres fenetres :
            # tant qu'elle est affichee, elle bloque toutes les fenetres de COURRIER
            # (impossible alors de les fermer). On surveille ensuite leur fermeture.
            titres = "\n".join(f"  - {w.windowTitle() or _T('fenêtre sans titre')}" for w in autres[:8])
            boite = self._boite(QMessageBox.Icon.Warning, _T('Mise à jour prête'),
                                _T("La mise à jour est prête, mais d'autres fenêtres de COURRIER ADRIEN sont encore ouvertes :\n"
) + titres)
            boite.setInformativeText(_T("Terminez ou fermez-les (un mail en cours de rédaction serait perdu). Dès qu'elles seront toutes fermées, COURRIER ADRIEN vous proposera de redémarrer.\n\nSinon, la mise à jour s'installera quand vous quitterez COURRIER ADRIEN."



))
            b_attendre = boite.addButton(_T('Je les ferme'), QMessageBox.ButtonRole.AcceptRole)
            boite.addButton(_T('À la fermeture de COURRIER ADRIEN'), QMessageBox.ButtonRole.RejectRole)
            boite.exec()
            if boite.clickedButton() is b_attendre:
                self._attendre_fermeture_fenetres()
            return
        self._confirmer_redemarrage(deja_confirme=True)

    def _attendre_fermeture_fenetres(self):
        if getattr(self, "_minuterie_fenetres", None) is None:
            self._minuterie_fenetres = QTimer(self)
            self._minuterie_fenetres.setInterval(1000)
            self._minuterie_fenetres.timeout.connect(self._verifier_fenetres_fermees)
        self._minuterie_fenetres.start()

    def _verifier_fenetres_fermees(self):
        if self._autres_fenetres_ouvertes():
            return
        self._minuterie_fenetres.stop()
        self._confirmer_redemarrage(deja_confirme=False)

    def _confirmer_redemarrage(self, deja_confirme):
        if not deja_confirme:
            boite = self._boite(QMessageBox.Icon.Question, _T('Mise à jour prête'),
                                _T('Les autres fenêtres sont fermées. Redémarrer COURRIER ADRIEN maintenant pour installer la mise à jour ?'
))
            b_redemarrer = boite.addButton(_T('Redémarrer'), QMessageBox.ButtonRole.AcceptRole)
            boite.addButton(_T('À la fermeture de COURRIER ADRIEN'), QMessageBox.ButtonRole.RejectRole)
            boite.exec()
            if boite.clickedButton() is not b_redemarrer:
                return
            if self._autres_fenetres_ouvertes():  # rouverte entre-temps
                self.redemarrer()
                return
        self.relancer = True
        # Script lance AVANT la fermeture : sa fenetre de patience s'affiche tout de
        # suite, pendant que COURRIER se ferme (il attend la fin du processus).
        self._lancer_remplacement()
        # Fermeture normale (enregistrements, arret propre des connexions), puis sortie.
        self.fenetre.close()
        QApplication.instance().quit()

    def _lancer_remplacement(self):
        if not self.nouvelle:
            return
        script = os.path.join(self.dossier_travail, "installer_mise_a_jour.ps1")
        patience = os.path.join(self.dossier_travail, "patience_mise_a_jour.ps1")
        try:
            # BOM UTF-8 : sinon Windows PowerShell 5 lit les accents du script de travers
            for chemin, contenu in ((script, SCRIPT_POWERSHELL), (patience, SCRIPT_PATIENCE)):
                with open(chemin, "w", encoding="utf-8-sig") as f:
                    f.write(contenu)
            if os.path.exists(self.fichier_resultat):
                os.remove(self.fichier_resultat)
            for signal in ("installee", "courrier_pret"):
                try:
                    os.remove(os.path.join(self.dossier_travail, signal))
                except OSError:
                    pass
            subprocess.Popen(
                ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass",
                 "-WindowStyle", "Hidden", "-File", script,
                 "-IdProcessus", str(os.getpid()),
                 "-Installation", self.installation,
                 "-Nouvelle", self.nouvelle,
                 "-NomExe", self.nom_exe,
                 "-Resultat", self.fichier_resultat,
                 "-Version", self.info["version"] if self.info else "",
                 "-Relancer", "1" if self.relancer else "0",
                 "-Patience", patience],
                creationflags=subprocess.CREATE_NO_WINDOW | subprocess.CREATE_NEW_PROCESS_GROUP,
                close_fds=True, cwd=self.dossier_donnees)
        except Exception as e:
            print(f"[MAJ] lancement du remplacement impossible : {e}")
        self.nouvelle = None


def demarrer(fenetre, version_actuelle, dossier_donnees, style_boutons=""):
    """Point d'entree appele par COURRIER au demarrage. Sans effet hors exe.
    style_boutons : STYLE_BOUTON de COURRIER (boutons rouges des boites de message)."""
    if not getattr(sys, "frozen", False) or not version_actuelle:
        return None
    gestionnaire = GestionnaireMiseAJour(fenetre, version_actuelle, dossier_donnees, style_boutons)
    fenetre._gestionnaire_mise_a_jour = gestionnaire  # garde l'objet en vie
    gestionnaire.demarrer()
    return gestionnaire
