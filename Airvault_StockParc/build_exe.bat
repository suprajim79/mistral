@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist "set_release.py" goto extraction
if not exist "airvault_garage.py" goto extraction
if not exist "form_controls.py" goto extraction
if not exist "logos\bati_recyclage.png" goto extraction
echo === Installation des outils (une seule fois) ===
py -m pip install --upgrade pyinstaller openpyxl pillow reportlab cryptography
if errorlevel 1 goto erreur
echo.
echo === Numero de version ===
py set_release.py
if errorlevel 1 goto erreur
echo === Creation de l'exe : Atelier ===
py -m PyInstaller --noconfirm --clean --onefile --noconsole ^
  --name "Atelier" ^
  --icon "icone_appli_airvault.ico" ^
  --add-data "icone_appli_airvault.ico;." ^
  --add-data "mobile;mobile" ^
  --add-data "logos;logos" ^
  --collect-data reportlab ^
  --hidden-import reportlab.pdfbase._fontdata ^
  --hidden-import stock_parc ^
  airvault_garage.py
if errorlevel 1 goto erreur
echo.
py set_release.py --receipt
if errorlevel 1 goto erreur
echo Termine : dist\Atelier.exe et dist\Atelier.release.json
echo Placez cet exe a cote de votre stock.db actuel : la base est mise a jour automatiquement.
echo Il y creera : documents\  factures_pdf\  sauvegardes_auto\
echo Toutes les fonctions sont integrees dans une seule fenetre.
pause
exit /b 0
:extraction
echo.
echo ERREUR : l'archive doit etre entierement extraite avant de lancer ce fichier.
echo Fermez WinRAR ou 7-Zip, faites "Extraire tout", puis ouvrez le dossier extrait.
echo Lancez build_exe.bat dans le meme dossier que airvault_garage.py et set_release.py.
pause
exit /b 1
:erreur
echo.
echo ERREUR : voir le message ci-dessus.
pause
exit /b 1
