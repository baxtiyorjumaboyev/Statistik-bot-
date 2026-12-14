# Statistika bot: Ketganlar va Dars boshlaganlar

Bot HolliHop ma'lumotidan oylik ketganlar ro'yxatini va STAT jadvalini yangilaydi. So'ng STAT blokining rasmini Telegram guruhga yuboradi.

## Nima qiladi

Dushanbadan shanbagacha har kuni `KETGANLAR_TIME` da (standart 19:30) ishga tushadi, yakshanba dam olish kuni. Oyning 2-sanasidan oxirgi kunidan bir kun oldingacha ishlaydi, 1-sana va oxirgi kun qo'lda qilinadi. Har gal quyidagilarni bajaradi:

1. HolliHop API'dan guruh biriktirishlarini bitta umumiy so'rov bilan oladi. Bot faqat o'qiydi: `Get*` metodlaridan boshqasi taqiqlangan.
2. **Ketganlarni topadi.** Ketgan deb o'qishi shu oyning 1-sanasidan bugungacha tugagan va bugundan keyin hech qaysi guruhda o'qimaydigan o'quvchi sanaladi. Bunda:
   - butun guruhi bilan kursni tugatganlar (bitiruvchilar) sanalmaydi;
   - o'qishi o'tgan oyda tugagan, lekin o'tgan oy ro'yxatida yo'q o'quvchilar qo'shilmaydi va statistikaga kirmaydi: bot ular haqida admin chatiga xabar beradi (har biri haqida oyiga bir marta).
3. Yangi ketganlarni oylik varaqqa (masalan `Noyabr2026`) qo'shadi. Yoziladigan ma'lumotlar: sana, ism, HH ID, filial, ustoz (o'quvchi ketgan kundagi), yosh toifasi (guruhdan olinadi), ustoz ID va profil havolasi.
4. Oylik varaqdagi o'quvchi yana faol guruhga qaytgan bo'lsa, uning qatorini o'chiradi. O'chirishdan oldin HH ID tekshiriladi va qator bazaga zaxira qilinadi.
5. Bot qo'shgan qatorni kimdir qo'lda o'chirsa, uni qayta qo'shmaydi.
6. STAT jadvalidagi joriy oy blokini yangilaydi:
   - **Ketganlar (P)** = oylik varaqdagi filial qatorlari − Hisobga olinmasin (R) − Muzlatganlar (S)
   - **Dars boshlagan (U)** = oy boshidan bugungacha guruhga qo'shilgan va undan oldin hech qachon o'qimagan o'quvchilar
   - sana katagi yangilanadi va qatorlar Ketganlar foizi bo'yicha saralanadi.
7. STAT blokini rasm qilib Telegramga yuboradi.

Bot Google Sheets'da faqat `STAT` varag'iga va oy nomli varaqlarga (`Noyabr2026` kabi) yozadi. Boshqa ustunlarni (Muzlatganlar, Bitirganlar va hokazo) xodimlar to'ldiradi.

## O'rnatish

1. Python 3.11 yoki undan yangisini o'rnating, keyin:
   ```
   pip install -r requirements.txt
   ```
2. `.env.example` dan nusxa olib, `.env` deb nomlang va qiymatlarni to'ldiring.
3. **Google Sheets ko'prigini o'rnating:**
   1. `apps_script/ketganlar.gs.example` ichidagi `SECRET` o'rniga `.env` dagi `KETGANLAR_GAS_SECRET` qiymatini qo'ying. Bu kalit uzun tasodifiy satr bo'lishi kerak.
   2. Jadvalda **Extensions → Apps Script** ni oching va kodni joylang.
   3. **Deploy → New deployment → Web app** ni tanlang. Execute as: **Me**, Who has access: **Anyone**.
   4. Chiqqan URL'ni `.env` dagi `KETGANLAR_GAS_URL` ga yozing.
4. Tekshiring:
   ```
   python ketganlar.py ping
   ```
5. O'tgan oy ro'yxatini bir marta bazaga yuklang. Buning uchun jadvalni xlsx qilib yuklab olasiz:
   ```
   python ketganlar.py seed-prev jadval.xlsx Oktabr2026 2026-10
   ```

## Buyruqlar

| Buyruq | Nima qiladi |
|---|---|
| `python ketganlar.py preview [--day YYYY-MM-DD]` | Hisoblab ekranga chiqaradi, hech narsa yozmaydi |
| `python ketganlar.py once [--dry]` | Hozir bir marta bajaradi: jadvalga yozadi va Telegramga yuboradi |
| `python ketganlar.py run` | Doimiy ishlaydi va har kuni belgilangan vaqtda bajaradi |
| `python ketganlar.py wake` | Task Scheduler uchun: vaqtini kutib, kunning ishini bajaradi |
| `python ketganlar.py requests` | HolliHop'ga yuborilgan so'rovlar soni |
| `python ketganlar.py ping` | Google jadvalga ulanishni tekshiradi |

Kompyuter yoqilganda avtomatik ishga tushishi uchun `install_ketganlar_autostart.bat` ni bir marta ishga tushiring (o'chirish: `uninstall_ketganlar_autostart.bat`). Kompyuter uxlab qolmasligi uchun Windows Task Scheduler'da vazifa yarating (PowerShell, bir marta):

```powershell
$dir = "C:\yo'l\Statistik-bot"
$a = New-ScheduledTaskAction -Execute "pythonw.exe" -Argument "`"$dir\ketganlar.py`" wake" -WorkingDirectory $dir
$t = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday,Saturday -At "19:28"
$s = New-ScheduledTaskSettingsSet -WakeToRun -StartWhenAvailable -MultipleInstances IgnoreNew
Register-ScheduledTask -TaskName "Ketganlar bot" -Action $a -Trigger $t -Settings $s
powercfg /setacvalueindex SCHEME_CURRENT SUB_SLEEP BD3B718A-0680-4D9D-8AB2-E1D2B4AC806D 1; powercfg /setactive SCHEME_CURRENT
```

Kompyuter 19:28 da uyg'onadi, bot 19:30 da ishini bajaradi. Kuniga faqat bitta xabar ketadi: rasm yuborilishi bilan kun «bajarildi» deb belgilanadi, keyingi xato qayta yuborishga olib kelmaydi. Kompyuter 19:30 da o'chiq bo'lsa, o'sha kuni yoqilganda bir marta yuboradi; o'tib ketgan kunlar keyin yuborilmaydi.

## Xavfsizlik

- `.env`, maxfiy kalitli `apps_script/ketganlar.gs`, baza (`*.db`), loglar va rasmlar git'ga tushmaydi. O'quvchilar ma'lumoti faqat shu kompyuterdagi `ketganlar.db` da saqlanadi.
- Bir ishga tushishda HolliHop'ga `KETGANLAR_MAX_REQUESTS` dan (standart 40) ko'p so'rov ketsa, bot to'xtaydi va admin chatiga xabar beradi.
