# Google Sheets setup — one time, on your PC

From v1.3, clicking **Submit** writes the driver schedule as a **new
tab** in your Google Sheet instead of an Excel
file. The app runs on your computer, so it signs in to Google as you
— that needs a one-time setup. It takes about 10 minutes, and you
only do it once.

## 1. Install the new packages

In VS Code's terminal, in the `cover-sheet-converter` folder:

```
.venv\Scripts\python -m pip install -r requirements.txt
```

(If you run the app with plain `python app.py` instead of the
`.venv`, use `python -m pip install -r requirements.txt`.)
If you build the program with `build.bat`, it installs them for you.

## 2. Point the app at your sheet

Copy `sheet_config.example.json` to `sheet_config.json` in the
app-data folder (press **Win+R**, paste
`%LOCALAPPDATA%\Tom Edison Schedule Converter`, press Enter — create
the folder if it does not exist yet) and put your spreadsheet's ID
in it: open your Google Sheet in the browser and copy the long
string between `/d/` and `/edit` in its web address. Never put a
real sheet ID in the code — `sheet_config.json` is ignored by git,
so it stays on your computer only.

## 3. Create the Google sign-in for the app

1. Go to [Google Cloud Console](https://console.cloud.google.com/)
   and sign in with the Google account that owns the sheet.
2. Top left, click the project dropdown → **New Project** → name it
   anything (for example `Schedule Converter`) → **Create**.
3. Left menu → **APIs & Services → Library** → search for
   **Google Sheets API** → open it → **Enable**.
4. Left menu → **APIs & Services → OAuth consent screen**:
   - User type: **External** → **Create**.
   - App name: anything (for example `Schedule Converter`), your
     email in both email boxes → **Save and Continue**.
   - Scopes: skip → **Save and Continue**.
   - **Test users → Add users** → add your own Google account email
     (the one that owns the sheet) → **Save**. This matters: while
     the app is in testing mode, only test users can sign in.
5. Left menu → **APIs & Services → Credentials** → **Create
   Credentials → OAuth client ID**:
   - Application type: **Desktop app** (not Web application) →
     **Create**.
   - **Download JSON** (top right of the client card). The file
     downloads as something like `client_secret_1234....json`.
6. Rename that file to exactly **`credentials.json`** and put it in
   the app's data folder: press **Win+R**, paste
   `%LOCALAPPDATA%\Tom Edison Schedule Converter`, press Enter —
   if that folder does not exist yet, create it — and copy the file
   there. (That folder is also where the sign-in permission is
   saved. It is the same folder whether you run `python app.py` or
   the built program.)

   If you set this up before v1.4, when the files lived next to the
   program: the new version copies them over once, automatically,
   the first time it needs them — you do not have to move anything.

## 4. First Submit

Click **Submit** as normal. The browser opens once: sign in with the
Google account that owns the sheet, and on the
**"Google hasn't verified this app"** screen click **Advanced →
Go to Schedule Converter (unsafe)** → **Allow**. (That warning is
normal for a home-made app — it is your own project, signing in as
you.)

The permission is saved in a file called **`token.json`** in the
same data folder (`%LOCALAPPDATA%\Tom Edison Schedule Converter\`),
so it only asks once. From then on, Submit just writes the
new tab — no browser, no sign-in.

## If you run the built program

`credentials.json` and `token.json` live in the app-data folder
above — **not** next to the program. They are not bundled inside
the program, and the Microsoft Store install folder is read-only,
so the program cannot keep them there. Rebuild with `build.bat`
after this update, so the Google Sheets code is inside it (the
build now makes a program folder, not one file — see README).

## If it stops working

- **"credentials.json is missing"**: the file is not in the
  app-data folder — check step 3.6.
- **Sign-in fails or asks again**: delete `token.json` from the
  app-data folder and click Submit again to re-sign-in.
- **"This app isn't verified"**: expected — click Advanced → Go,
  as in step 3.
- **Google Sheets fails for any other reason**: the app does not
  lose your schedule — it saves the Excel file instead and tells
  you why in the details box.

## Giving the app to someone else

They sign in with their own Google account the first time they click
Submit (their own `token.json`), and the sheet has to be shared with
them. They also need the same `credentials.json` file in their own
app-data folder (`%LOCALAPPDATA%\Tom Edison Schedule Converter\`). Their tabs land in the same workbook.
