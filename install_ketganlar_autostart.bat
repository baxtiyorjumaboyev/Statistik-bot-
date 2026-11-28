@echo off
chcp 65001 >nul
rem Ketganlar boti: kompyuter yoqilganda oynasiz ishga tushadi va har kuni (yakshanbadan tashqari) 20:00 da yuboradi.
cd /d "%~dp0"
for /f "delims=" %%p in ('python -c "import sys, os; print(os.path.join(os.path.dirname(sys.executable), 'pythonw.exe'))"') do set "PYW=%%p"
set "VBS=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\Ketganlar bot.vbs"
(
echo Set sh = CreateObject("WScript.Shell"^)
echo sh.CurrentDirectory = "%~dp0"
echo sh.Run """%PYW%"" ""%~dp0ketganlar.py"" run", 0, False
) > "%VBS%"
echo Avtomatik ishga tushish o'rnatildi: %VBS%
wscript "%VBS%"
echo Ketganlar boti yashirin rejimda ishga tushirildi.
