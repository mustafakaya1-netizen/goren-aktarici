name: Windows EXE Derle

on:
  push:
    branches: [ main ]
  workflow_dispatch:

jobs:
  build-exe:
    runs-on: windows-latest

    steps:
      - name: Depoyu indir
        uses: actions/checkout@v4

      - name: Python 3.11 kur
        uses: actions/setup-python@v5
        with:
          python-version: '3.11'

      - name: Gerekli kutuphaneleri yukle
        run: |
          python -m pip install --upgrade pip
          pip install pymupdf rapidocr-onnxruntime python-pptx pyinstaller

      - name: Tek dosyalik EXE olustur
        run: |
          pyinstaller --noconfirm --onefile --windowed --name "GOREN_Aktarici" --collect-all rapidocr_onnxruntime app.py

      - name: EXE dosyasini cikti olarak yukle
        uses: actions/upload-artifact@v4
        with:
          name: GOREN_Aktarici_Windows
          path: dist/GOREN_Aktarici.exe
