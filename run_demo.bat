@echo off
cd /d "%~dp0"
echo Installing requirements...
python -m pip install -r requirements.txt
echo.
echo [1/2] Flat PDF template (overlay mode)
python fill_forms.py
echo.
echo [2/2] Fillable PDF template (acroform mode)
python fill_forms.py --map config\field_map_fillable.json --out output\fillable
echo.
start "" "output\all_forms.pdf"
start "" "output\index.xlsx"
pause
