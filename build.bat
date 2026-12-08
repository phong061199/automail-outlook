@echo off
echo.
echo ==============================================
echo   AUTO MAILER BUILD SCRIPT
echo ==============================================
echo.
echo 1. Dang cai dat cac thu vien can thiet...
pip install -r requirements.txt

echo.
echo 2. Dang build thanh file .exe...
pyinstaller --noconfirm --onefile --windowed --icon "assets\logo.ico" --collect-all tkinterweb --collect-all tkinterweb_tkhtml --name "AutoMailer" "main.py"

echo.
echo ==============================================
echo Build hoan tat! File .exe nam trong thu muc 'dist'.
echo Khi copy AutoMailer.exe sang may khac, hay copy kem
echo thu muc "templates" (cac file .html)
echo vao cung thu muc chua file .exe.
echo (Logo da duoc nhung san trong code, khong can copy them gi khac ngoai thu muc templates.)
echo ==============================================
pause
