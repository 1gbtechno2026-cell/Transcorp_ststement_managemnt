@echo off
REM Builds release\TranscorpStatement.exe (+ portal_config.json and accounts_template.csv next to it).
REM Run from anywhere: it switches to the project root first. Temporary build files go to build\.
cd /d "%~dp0.."
pip install -r requirements.txt pyinstaller
python -m PyInstaller --noconfirm --clean --onefile --windowed --name TranscorpStatement ^
  --distpath build\dist --workpath build\work --specpath build ^
  --collect-all playwright --collect-all pdfplumber --collect-all pdfminer --collect-all customtkinter ^
  --exclude-module pyarrow --exclude-module numpy --exclude-module pandas --exclude-module scipy ^
  --exclude-module psycopg2 --exclude-module matplotlib --exclude-module IPython ^
  desktop_app.py
if errorlevel 1 exit /b 1
if not exist release mkdir release
move /y build\dist\TranscorpStatement.exe release\ >nul
if errorlevel 1 (
  echo Could not replace release\TranscorpStatement.exe - close the app and run this again.
  exit /b 1
)
REM Keep an existing release\portal_config.json: it holds the OTP service key.
if not exist release\portal_config.json copy /y config\portal_config.json release\ >nul
copy /y templates\accounts_template.csv release\ >nul
echo.
echo Built: release\TranscorpStatement.exe
