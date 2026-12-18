python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install pytesseract opencv-python openpyxl

pip install lxml        # una sola vez (además de pytesseract y opencv)

---

## linux

sudo apt update
sudo apt install tesseract-ocr

pip install lxml        # una sola vez (además de pytesseract y opencv)
python strava_a_excel.py 12-17-2026.png 12-17-2026-1.png

python strava_a_excel.py 12-17-2026.png
