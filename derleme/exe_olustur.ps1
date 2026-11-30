# İnternet erişimi olan herhangi bir Windows bilgisayarda (Python 3.11 kurulu) bir kez çalıştırılır.
# Sonuç: ENH_Kontrol_Windows.zip  -> şirket bilgisayarına kopyalanır, Python gerekmez.
$ErrorActionPreference = "Stop"
Set-Location (Split-Path $PSScriptRoot)
python -m venv .derleme-venv
.\.derleme-venv\Scripts\python -m pip install -r requirements.txt pyinstaller
.\.derleme-venv\Scripts\python -m PyInstaller --noconfirm --distpath dist --workpath build derleme\enh_kontrol.spec
$hedef = "dist\ENH_Kontrol"
Copy-Item ayarlar.yaml, README.md, GUVENLIK.md $hedef
Copy-Item ornek $hedef -Recurse -Force

# Tesseract OCR (taşınabilir) + Türkçe dil paketi
# Bilgisayarda kurulu Tesseract klasörü pakete kopyalanır; yoksa Chocolatey ile kurulur.
$tsKaynak = "C:\Program Files\Tesseract-OCR"
if (-not (Test-Path "$tsKaynak\tesseract.exe")) {
    if (Get-Command choco -ErrorAction SilentlyContinue) { choco install tesseract -y --no-progress }
    else { throw "Tesseract bulunamadi. https://github.com/UB-Mannheim/tesseract/releases adresinden kurup tekrar calistirin." }
}
Copy-Item $tsKaynak "$hedef\tesseract" -Recurse -Force
New-Item -ItemType Directory -Force "$hedef\tesseract\tessdata" | Out-Null
Invoke-WebRequest "https://github.com/tesseract-ocr/tessdata_best/raw/main/tur.traineddata" -OutFile "$hedef\tesseract\tessdata\tur.traineddata"

Compress-Archive -Path "$hedef\*" -DestinationPath ENH_Kontrol_Windows.zip -Force
Write-Host "Hazir: ENH_Kontrol_Windows.zip"
