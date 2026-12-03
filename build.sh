#!/bin/bash
# Builds the converter as a program folder (Linux / Mac version of build.bat).
# Same idea: PyInstaller bundles the program plus Tesseract, so the person
# you give it to needs nothing installed. Run from this folder:
#   bash build.sh
# The result is a folder, dist/Tom Edison Schedule Converter, with the
# program inside it. (It is NOT a .app bundle.)
# The build is a folder now (--onedir), not one file: a single file
# extracts ~150 MB to Temp on every launch, which is slow, and the
# Microsoft Store (MSIX) packaging wraps a folder, not a single file.
set -e
cd "$(dirname "$0")"

if [ -x ".venv/bin/python" ]; then PY=".venv/bin/python"; else PY="python3"; fi
"$PY" -m pip install --quiet --upgrade pyinstaller
"$PY" -m pip install --quiet -r requirements.txt

TESS_DATA=()
if command -v tesseract >/dev/null 2>&1; then
    TESS_EXE="$(command -v tesseract)"
    TESS_DIR="$(dirname "$TESS_EXE")"
    echo "Found Tesseract at: $TESS_EXE"
    # Bundle the tesseract program plus its language data, in the same
    # layout the Windows build uses: tesseract/tesseract + tesseract/tessdata
    TESSDATA_DIR="$(dirname "$TESS_DIR")/share/tesseract-ocr/5/tessdata"
    if [ ! -d "$TESSDATA_DIR" ]; then
        TESSDATA_DIR="$(find /usr/share -name tessdata -type d 2>/dev/null | head -1)"
    fi
    mkdir -p /tmp/tess_bundle/tesseract
    cp "$TESS_EXE" /tmp/tess_bundle/tesseract/tesseract
    cp -r "$TESSDATA_DIR" /tmp/tess_bundle/tesseract/tessdata
    TESS_DATA=(--add-data "/tmp/tess_bundle/tesseract:tesseract")
    echo "Tesseract will be bundled inside the app."
else
    echo "WARNING: tesseract not found - the app will only work where Tesseract is installed."
fi

echo "Building - this takes a few minutes the first time..."
"$PY" -m PyInstaller --noconfirm --clean --windowed --onedir \
    --name "Tom Edison Schedule Converter" "${TESS_DATA[@]}" app.py

echo
echo "Done! The app is at: $PWD/dist/Tom Edison Schedule Converter/Tom Edison Schedule Converter"
echo "Give that whole folder to the other person - they open it and run the program inside."
