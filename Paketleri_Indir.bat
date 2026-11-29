@echo off
REM Internet erisimi olan bir bilgisayarda calistirin; olusan "paketler" klasorunu programla birlikte sirket bilgisayarina tasiyin.
cd /d "%~dp0"
py -3 -m pip download -r requirements.txt -d paketler
pause
