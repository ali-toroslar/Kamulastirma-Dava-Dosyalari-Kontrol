# İnternet erişimi olan herhangi bir Windows bilgisayarda (Python 3.11 kurulu) bir kez çalıştırılır.
# Sonuç: ENH_Kontrol_Windows.zip  -> şirket bilgisayarına kopyalanır, Python gerekmez.
$ErrorActionPreference = "Stop"
Set-Location (Split-Path $PSScriptRoot)
python -m venv .derleme-venv
.\.derleme-venv\Scripts\python -m pip install -r requirements.txt pyinstaller
.\.derleme-venv\Scripts\python -m PyInstaller --noconfirm --distpath dist --workpath build derleme\enh_kontrol.spec
$hedef = "dist\ENH_Kontrol"
Copy-Item ayarlar.yaml, README.md $hedef
Copy-Item ornek $hedef -Recurse -Force

# Tesseract OCR (taşınabilir) + Türkçe dil paketi
$tsUrl = "https://digi.bib.uni-mannheim.de/tesseract/tesseract-ocr-w64-setup-5.4.0.20240606.exe"
Invoke-WebRequest $tsUrl -OutFile tesseract-setup.exe
Start-Process .\tesseract-setup.exe -ArgumentList "/S", "/D=$PWD\$hedef\tesseract" -Wait
New-Item -ItemType Directory -Force "$hedef\tesseract\tessdata" | Out-Null
Invoke-WebRequest "https://github.com/tesseract-ocr/tessdata_best/raw/main/tur.traineddata" -OutFile "$hedef\tesseract\tessdata\tur.traineddata"

Compress-Archive -Path "$hedef\*" -DestinationPath ENH_Kontrol_Windows.zip -Force
Write-Host "Hazir: ENH_Kontrol_Windows.zip"
