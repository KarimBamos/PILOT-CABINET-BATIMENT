@echo off
REM Construit PILOT-CABINET.exe puis l'installateur (Windows uniquement).
REM Prerequis : Python 3.12 (cocher "Add to PATH") et Inno Setup 6 (https://jrsoftware.org/isinfo.php)
setlocal
set LIC=
if exist licence.json set LIC=--add-data "licence.json;."
python -m venv .venv || goto :erreur
call .venv\Scripts\activate.bat
python -m pip install --upgrade pip
pip install -r requirements.txt pyinstaller || goto :erreur
pyinstaller --noconfirm --clean --name PILOT-CABINET --icon icone.ico --console ^
  --add-data "app.py;." --add-data "OIP.jpg;." %LIC% ^
  --collect-all streamlit --collect-all plotly --collect-all altair --collect-all fpdf --collect-all gspread ^
  --collect-all sklearn --collect-all scipy --collect-all docx --collect-all qrcode ^
  --collect-submodules google --copy-metadata streamlit --copy-metadata fpdf2 --copy-metadata gspread ^
  --hidden-import openpyxl --hidden-import PIL ^
  lanceur.py || goto :erreur
"dist\PILOT-CABINET\PILOT-CABINET.exe" --autotest || goto :erreur
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" (
  "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" installateur.iss || goto :erreur
  echo.
  echo Installateur pret : sortie\PILOT-CABINET-Installateur.exe
) else (
  echo Inno Setup absent : le programme est dans dist\PILOT-CABINET\ ^(lancez PILOT-CABINET.exe^).
)
exit /b 0
:erreur
echo ECHEC de la construction.
exit /b 1
