# COURRIER

[Français](README.md) · **English**

Free multi-account email client for Windows (IMAP / Outlook), written in Python with PySide6 (Qt).
The program is available in English and in French. Free for noncommercial use.

## Android version

**COURRIER ADRIEN for Android** is available on Google Play:
**[Install from Google Play](https://play.google.com/store/apps/details?id=fr.courrieradrien.android)**

It is free, with no ads and no trackers. It brings all your email accounts together in a simple, easy-to-read app.
It can copy your accounts from COURRIER on the PC, then sync the address book, tasks, macros, templates, RSS feeds
and spam list.

**[Android user guide](https://courrier-adrien.github.io/courrier/mode-emploi-android-en.html)** · [Privacy policy](https://courrier-adrien.github.io/courrier/confidentialite-android-en.html)

## Features

- Several email accounts in the same window (IMAP, Outlook through Microsoft Graph).
- Address book, calendar, templates, macros, blocking of unwanted senders.
- Attachment preview (PDF, Word, Excel, PowerPoint…).
- RSS feed reader.
- **PHONE / SMS** (Android only): show the phone's screen on the PC and send text messages from the PC, using [scrcpy](https://github.com/Genymobile/scrcpy).
- **MAILING** tool for sending newsletters.
- All your data stays on your PC (`%LOCALAPPDATA%\COURRIER`).

## Download (ready to use)

Go to the **[Releases](../../releases)** page, download the zip, extract it and start `COURRIER ADRIEN.exe`.
Detailed instructions (first start, phone, uninstalling) are in [READ ME.txt](READ%20ME.txt).

On a first installation, COURRIER is in French if Windows is in French, and in English otherwise.
The `FR` / `EN` button at the bottom right changes the language.

**[Full user guide](https://courrier-adrien.github.io/courrier/user-guide.html)**: every function, with a search box (also available in the program with the HELP button).
Also available **[as a PDF: COURRIER ADRIEN user guide](https://courrier-adrien.github.io/courrier/COURRIER%20ADRIEN%20user%20guide.pdf)**, to download or print.

The program is not digitally signed: Windows SmartScreen may show a warning
("More info", then "Run anyway").

## Running from source

Requirements: Windows and Python 3.13.

```bat
python -m venv venv
venv\Scripts\pip install -r requirements.txt
venv\Scripts\python COURRIER.py
```

To build the executable:

```bat
venv\Scripts\pip install pyinstaller
venv\Scripts\pyinstaller COURRIER.spec --noconfirm --clean
```

The result is in `dist\COURRIER`. The comments in the code are in French.

### Outlook / Microsoft 365 accounts

Signing in to Outlook uses the application ID (`CLIENT_ID_OAUTH_OUTLOOK` in `COURRIER.py`)
registered by the author. If you modify and redistribute the program, register your own
application in [Microsoft Entra](https://entra.microsoft.com) and replace this ID.

## Contact: feature requests and problems

Would you like a new feature, or did you run into a problem? Open an *issue* in this repository, or write to me: [adrienmel@gmail.com](mailto:adrienmel@gmail.com).
After a crash, attach if possible `journal.txt` and `crash_traceback.txt` from the folder `%LOCALAPPDATA%\COURRIER`.

## License

[PolyForm Noncommercial 1.0.0](LICENSE): you may use, modify and share COURRIER
**for noncommercial purposes only**.

Third-party software: the PHONE button uses scrcpy and its components (FFmpeg, SDL, libusb, adb),
redistributed under their own licenses: see `ressources/scrcpy/`.
