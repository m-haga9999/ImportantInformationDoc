@echo off
chcp 65001 >nul
rem 開発用: pyinstaller / openpyxl / pymupdf / rapidfuzz を入れた Python で実行
python -m PyInstaller --noconfirm --clean --onefile --windowed --name JusetsuChecker --icon app.ico --add-data "app.ico;." --add-data "項目定義.json;." --exclude-module onnxruntime --exclude-module numpy --exclude-module networkx --exclude-module pymupdf4llm --exclude-module pymupdf.layout --exclude-module PIL --exclude-module pytest main.py
