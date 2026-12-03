# Microsoft Store (MSIX) — packaging and submission

The app is Store-ready in code (v1.4): the Google sign-in files live
in a per-user folder instead of next to the .exe, and the build is a
program folder (`--onedir`) that the MSIX wraps. What is left is
done once, on your Windows PC.

## 1. Icons — draft set ready (swap it if you want a different look)

A draft set is already in `packaging/Assets/` (made Dec 1, 2026 — navy
`#1F3864` to match the app header, white calendar page, blue header band,
green check; `make_icons.py` in the same folder regenerates them).
`AppIcon.ico` in the same folder is the same mark for the .exe — add
`--icon packaging\Assets\AppIcon.ico` to `build.bat` if you want the .exe
itself to carry it. If you prefer your own design, just replace these
files with same names and sizes:

| File | Size |
|---|---|
| `StoreLogo.png` | 300 × 300 |
| `Square150x150Logo.png` | 150 × 150 |
| `Square44x44Logo.png` | 44 × 44 |
| `Wide310x150Logo.png` | 310 × 150 |
| `Square71x71Logo.png` | 71 × 71 |
| `SplashScreen.png` | 620 × 300 |

## 2. Privacy policy — host it

`PRIVACY_POLICY.md` in this folder is the draft. Replace the
`[YOUR CONTACT EMAIL HERE]` line, then put it on the web as a page
(GitHub Pages is free and fine). The URL goes into Partner Center —
the Store requires it even though the app collects nothing.

## 3. Partner Center — account and name

1. Go to **storedeveloper.microsoft.com** and create the free
   developer account (individual: ID + selfie check).
2. **Apps and games → New product → MSIX or PWA app** → reserve
   the name **Tom Edison Schedule Converter**. The name is held for
   3 months, so submit within that window.
3. Copy the three **Product identity** values (Name, Publisher,
   PublisherDisplayName) into `AppxManifest.xml`, replacing the
   three `REPLACE-WITH-...` placeholders.

## 4. Build the app

On your PC, in the `cover-sheet-converter` folder, run `build.bat`.
It makes `dist\Tom Edison Schedule Converter\` with
`Tom Edison Schedule Converter.exe` inside it.

## 5. Pack the MSIX

Copy `AppxManifest.xml` and the `Assets` folder into
`dist\Tom Edison Schedule Converter\` — the manifest sits at the top
level of that folder, next to the .exe. Then either:

- **MSIX Packaging Tool** (free, from the Microsoft Store) — the
  easiest first time: point it at the folder and let it build the
  `.msix`; or
- **makeappx** from the Windows SDK, in PowerShell in that folder:
  `makeappx pack /d . /p "Tom Edison Schedule Converter.msix"`

For installing the package on your own PC to test it, it has to be
signed (the Packaging Tool does this with a test certificate, or
use `signtool` with a self-signed one). The copy you upload to the
Store does **not** need signing — the Store re-signs it.

## 6. Smoke-test the installed app

Double-click the `.msix` to install it, then run the app from the
Start menu and convert a cover sheet. Check the Google Sheets
sign-in too: `credentials.json` goes in
`%LOCALAPPDATA%\Tom Edison Schedule Converter\` now (Win+R, paste
that path), not next to the .exe — see `GOOGLE_SHEETS_SETUP.md`.
If you already set it up with the old build, the app copies your
existing files over once, automatically.

## 7. Run the Windows App Certification Kit

Install the Windows SDK, open the **Windows App Certification Kit**,
and run it against the `.msix`. The overall result must be **PASS**
— fix anything it flags before submitting. (The Store runs the same
checks again on upload.)

## 8. Submit in Partner Center

Fill in the listing — description, a few 1920 × 1080 screenshots,
category **Utilities + tools**, price **Free** — complete the IARC
age-rating questionnaire, paste the privacy-policy URL, and paste
this as the `runFullTrust` justification (under 500 characters):

> Desktop app that reads the Catertrax files the user picks
> (cover-sheet PDFs, invoices page source) and writes a driver
> schedule as an Excel file or a tab in the user's own Google Sheet.
> It needs normal desktop file access for the user's own picks and
> runs a bundled Tesseract OCR program. It does not access other
> apps, the registry, or system settings.

Upload the `.msix` and submit for certification — usually a few
hours, up to 3 business days.

## 9. Later updates

Bump the `Version` in `AppxManifest.xml` on every submission
(four parts, must end in `.0`: 1.4.0.0 → 1.4.1.0 → …), rebuild with
`build.bat`, repack, and upload the new `.msix`. The Store delivers
the update to users automatically.
