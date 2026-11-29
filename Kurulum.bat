@echo off
chcp 65001 >nul
REM ENH Bilirkişi Raporu Kontrol - kurulum (bir kez çalıştırılır)
cd /d "%~dp0"
where py >nul 2>nul && (set PY=py -3) || (set PY=python)
%PY% -m venv .venv || (echo Python bulunamadi. Python 3.11+ kurun veya BT biriminden isteyin. & pause & exit /b 1)
if exist paketler (
  echo Internetsiz kurulum: paketler klasorunden yukleniyor...
  .venv\Scripts\python -m pip install --no-index --find-links paketler -r requirements.txt
) else (
  .venv\Scripts\python -m pip install -r requirements.txt
)
if not exist tesseract\tesseract.exe echo UYARI: tesseract\tesseract.exe bulunamadi. README dosyasindaki "Tesseract" adimina bakin.
echo Kurulum tamamlandi. Baslat.bat ile acabilirsiniz.
pause
