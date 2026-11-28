@echo off
chcp 65001 >nul
rem Ketganlar botining avtomatik ishga tushishini o'chiradi (ishlab turgan nusxani to'xtatmaydi).
del "%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\Ketganlar bot.vbs" 2>nul
echo Ketganlar botining avtomatik ishga tushishi o'chirildi.
