@echo off
chcp 65001 >nul
cd /d "%~dp0"
python -c "import fitz,cv2,openpyxl,PIL" 2>nul || python -m pip install pymupdf opencv-python openpyxl numpy pillow
python tashih.py
