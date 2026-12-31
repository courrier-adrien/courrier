# COURRIER

Client mail multi-comptes pour Windows (IMAP / Outlook), écrit en Python avec PySide6 (Qt).

Le logiciel est en français et en anglais (bouton `EN` / `FR` en bas à droite).

> **[English version of this page](README.en.md)**: COURRIER is a free multi-account email client for Windows (IMAP / Outlook), available in English and in French. Free for noncommercial use.

## Version Android

**COURRIER ADRIEN pour Android** est disponible sur Google Play :
**[Installer depuis Google Play](https://play.google.com/store/apps/details?id=fr.courrieradrien.android)**

Gratuite, sans publicité ni pisteur. Elle réunit tous vos comptes email dans une appli simple et lisible,
et peut copier vos comptes depuis COURRIER sur le PC, puis synchroniser carnet d'adresses, TODO, macros,
modèles, flux RSS et liste de spam.

**[Mode d'emploi de la version Android](https://courrier-adrien.github.io/courrier/mode-emploi-android.html)** (le même que dans l'appli : Réglages > Mode d'emploi).

**English:** [Android user guide](https://courrier-adrien.github.io/courrier/mode-emploi-android-en.html) · [Privacy policy](https://courrier-adrien.github.io/courrier/confidentialite-android-en.html). COURRIER ADRIEN for Android and COURRIER ADRIEN for Windows are both available in English and French.

## Autre appli : Bépo Adrien, clavier bépo pour Android

**Bépo Adrien** est un clavier bépo pour écrire en français sur un téléphone, avec les accents à portée de doigt.
Gratuit, sans publicité et sans accès à Internet.

**[Mode d'emploi et téléchargement](https://courrier-adrien.github.io/courrier/mode-emploi-bepo-android.html)** (Android 8 ou plus récent)

## Fonctionnalités

- Plusieurs comptes mail dans la même fenêtre (IMAP, Outlook via Microsoft Graph).
- Carnet d'adresses, agenda, modèles, macros, filtrage des expéditeurs indésirables.
- Aperçu des pièces jointes (PDF, Word, Excel, PowerPoint…).
- Lecteur de flux RSS.
- **TEL / SMS** (Android uniquement) : afficher l'écran du téléphone sur le PC et envoyer des SMS depuis le PC, via [scrcpy](https://github.com/Genymobile/scrcpy).
- Outil **MAILING** pour l'envoi de lettres d'information.
- Toutes vos données restent sur votre PC (`%LOCALAPPDATA%\COURRIER`).

## Télécharger (version prête à l'emploi)

Rendez-vous dans l'onglet **[Releases](../../releases)**, téléchargez le zip, décompressez-le et lancez `COURRIER ADRIEN.exe`.
Les instructions détaillées (premier lancement, téléphone, désinstallation) sont dans [LISEZMOI.txt](LISEZMOI.txt).

**[Mode d'emploi complet](https://courrier-adrien.github.io/courrier/mode-emploi.html)** : toutes les fonctions, avec une case de recherche (aussi accessible dans le logiciel par le bouton AIDE).
Également disponible **[en PDF : COURRIER ADRIEN mode d'emploi](https://courrier-adrien.github.io/courrier/COURRIER%20ADRIEN%20mode%20d%27emploi.pdf)**, à télécharger ou à imprimer.

Le programme n'est pas signé numériquement : Windows SmartScreen peut afficher un avertissement
(« Informations complémentaires » puis « Exécuter quand même »).

## Lancer depuis le code source

Prérequis : Windows et Python 3.13.

```bat
python -m venv venv
venv\Scripts\pip install -r requirements.txt
venv\Scripts\python COURRIER.py
```

Pour construire l'exécutable :

```bat
venv\Scripts\pip install pyinstaller
venv\Scripts\pyinstaller COURRIER.spec --noconfirm --clean
```

Le résultat se trouve dans `dist\COURRIER`.

### Comptes Outlook / Microsoft 365

La connexion Outlook utilise l'identifiant d'application (`CLIENT_ID_OAUTH_OUTLOOK` dans `COURRIER.py`)
enregistré par l'auteur. Si vous modifiez et redistribuez le programme, enregistrez votre propre
application dans [Microsoft Entra](https://entra.microsoft.com) et remplacez cet identifiant.

## Contact : évolutions et problèmes

Vous aimeriez une évolution, ou vous avez rencontré un problème ? Ouvrez une *issue* sur ce dépôt, ou écrivez-moi : [adrienmel@gmail.com](mailto:adrienmel@gmail.com).
En cas de plantage, joignez si possible `journal.txt` et `crash_traceback.txt` du dossier `%LOCALAPPDATA%\COURRIER`.

## Licence

[PolyForm Noncommercial 1.0.0](LICENSE) : vous pouvez utiliser, modifier et partager COURRIER
**pour un usage non commercial uniquement**.

Logiciels tiers : le bouton TEL utilise scrcpy et ses composants (FFmpeg, SDL, libusb, adb),
redistribués sous leurs propres licences : voir `ressources/scrcpy/`.
