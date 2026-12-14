"""Ketganlar va Dars boshlaganlar statistikasi (HolliHop → Google Sheets → Telegram).

Har kuni, oyning 2-sanasidan oxirgi kunidan bir kun oldingacha, KETGANLAR_TIME da:
1. HolliHop'dan guruh biriktirishlarini bitta umumiy so'rov bilan oladi.
2. Oylik varaqqa (masalan Noyabr2026 yoki Dekabr) yangi ketganlarni qo'shadi, qaytganlarni o'chiradi.
   Oylik varaqqa faqat shu oyda guruhdan chiqarilganlar tushadi (butun guruhi bilan bitirganlar ham;
   ularni xodimlar o'zi ajratadi). O'tgan oy ko'chirilmaydi.
3. STAT dagi joriy oy blokida Ketganlar va Dars boshlagan ustunlarini yangilaydi, foiz bo'yicha saralaydi.
4. Blokni rasm qilib Telegram guruhga yuboradi.

Ustoz o'quvchi ketgan kundagi dars jadvalidan (HolliHop) olinadi.
Google Sheets'da faqat oylik varaq va STAT ga yoziladi.

Buyruqlar:
  python ketganlar.py preview [--xlsx FAYL]   hisoblaydi va ekranga chiqaradi, hech narsa yozmaydi
  python ketganlar.py once                     hozir bir marta bajaradi (yozadi va yuboradi)
  python ketganlar.py run                      jadval bo'yicha har kuni ishlaydi
  python ketganlar.py wake                     Task Scheduler uyg'otganda: vaqtini kutib, kunning ishini bajaradi
  python ketganlar.py seed-prev FAYL VARAQ OY  o'tgan oy ro'yxatini xlsx nusxadan bazaga yozadi (OY: 2026-10)
  python ketganlar.py requests                 API so'rovlari statistikasi
  python ketganlar.py ping                     Google jadvalga ulanishni tekshiradi
"""
import calendar
import json
import logging
import os
import re
import sqlite3
import sys
import time
import urllib.parse
import urllib.request
import uuid
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta

import config
from hh_api import HHClient, HHError

# ---------- Sozlamalar (.env) ----------

SHEET_ID = os.environ.get("KETGANLAR_SHEET_ID", "")
SA_FILE = config.BASE_DIR / os.environ.get("KETGANLAR_GOOGLE_SA", "google_sa.json")
# Apps Script ko'prigi (apps_script/ketganlar.gs): URL berilsa service account o'rniga shu ishlatiladi
GAS_URL = os.environ.get("KETGANLAR_GAS_URL", "")
GAS_SECRET = os.environ.get("KETGANLAR_GAS_SECRET", "")
BOT_TOKEN = os.environ.get("KETGANLAR_BOT_TOKEN", "") or config.TELEGRAM_BOT_TOKEN
CHAT_ID = os.environ.get("KETGANLAR_CHAT_ID", "") or os.environ.get("ADMIN_ID", "")
THREAD_ID = os.environ.get("KETGANLAR_THREAD_ID", "")
# So'rovlar chegaradan oshsa ogohlantirish shu chatga boradi (bo'sh bo'lsa faqat logga yoziladi)
ADMIN_CHAT_ID = os.environ.get("KETGANLAR_ADMIN_CHAT_ID", "") or os.environ.get("ADMIN_ID", "")
SEND_TIME = os.environ.get("KETGANLAR_TIME", "18:00")
# Bitta ishga tushishda HH ga ko'pi bilan shuncha so'rov; oshsa ish to'xtaydi va xabar beriladi
MAX_REQUESTS = int(os.environ.get("KETGANLAR_MAX_REQUESTS") or 40)
DRY_RUN = os.environ.get("KETGANLAR_DRY_RUN", "0") == "1"
EXCLUDE_OFFICES = {"Abutech TEST"}
HAFTADA_BIR_KUN = "haftada bir kun"
_HH_HOST = config.HH_DOMAIN.replace("https://", "").replace("http://", "").strip().strip("/")
PROFILE_URL = f"https://{_HH_HOST if '.' in _HH_HOST else _HH_HOST + '.t8s.ru'}/Profile//{{}}/"

DB_PATH = config.BASE_DIR / "ketganlar.db"
LOG_PATH = config.BASE_DIR / "ketganlar.log"

MONTHS = ["Yanvar", "Fevral", "Mart", "Aprel", "May", "Iyun",
          "Iyul", "Avgust", "Sentabr", "Oktabr", "Noyabr", "Dekabr"]

log = logging.getLogger("ketganlar")


# ---------- Yordamchilar ----------

def now():
    return datetime.now(config.TZ)


def parse_date(s):
    return date.fromisoformat(s[:10]) if s else None


def fmt(d):
    return d.strftime("%d.%m.%Y")


def norm(s):
    return re.sub(r"\s+", " ", str(s or "")).strip().lower()


def clean(s):
    return re.sub(r"\s+", " ", str(s or "")).strip()


def month_start(d):
    return d.replace(day=1)


def prev_month_start(d):
    return (d.replace(day=1) - timedelta(days=1)).replace(day=1)


def last_day(d):
    return calendar.monthrange(d.year, d.month)[1]


def sheet_name(d):
    return f"{MONTHS[d.month - 1]}{d.year}"


def month_sheet(sh, d):
    """Jadvaldagi oylik varaq nomi: avval «Dekabr2026», bo'lmasa yilsiz «Dekabr» (2026-dekabrdan yilsiz ochilgan)."""
    errors = []
    for name in (sheet_name(d), MONTHS[d.month - 1]):
        try:
            dates = sh.get(f"{name}!A2:A")
        except Exception as e:
            errors.append(f"{name}: {e}")
            continue
        if name != sheet_name(d):
            # Yilsiz «Dekabr» kelasi yil ham shu nomda bo'ladi: ichida boshqa oy/yil sanasi bo'lsa ishlatilmaydi
            other = set()
            for r in dates:
                try:
                    x = datetime.strptime((r[0] if r else "").strip(), "%d.%m.%Y").date()
                except ValueError:
                    continue
                if (x.year, x.month) != (d.year, d.month):
                    other.add(x.strftime("%m.%Y"))
            if other:
                errors.append(f"{name}: ichida boshqa oy sanalari bor ({', '.join(sorted(other))})")
                continue
        return name
    raise RuntimeError("Oylik varaq topilmadi (" + "; ".join(errors) + ")")


def is_work_day(d):
    """Dushanbadan shanbagacha, oyning 2-sanasidan oxirgi kunidan bir kun oldingacha.
    Yakshanba dam olish kuni; 1-sana va oxirgi kun qo'lda qilinadi."""
    return d.weekday() != 6 and 2 <= d.day <= last_day(d) - 1


def to_int(v):
    try:
        return int(float(str(v).replace(",", ".").strip()))
    except (TypeError, ValueError):
        return None


def to_num(v):
    try:
        return float(str(v).replace(",", ".").strip())
    except (TypeError, ValueError):
        return 0.0


# ---------- Baza ----------

def connect():
    conn = sqlite3.connect(DB_PATH, timeout=30)
    conn.row_factory = sqlite3.Row
    conn.executescript("""
        CREATE TABLE IF NOT EXISTS raw(key TEXT PRIMARY KEY, json TEXT, fetched_at TEXT);
        CREATE TABLE IF NOT EXISTS students(client_id INTEGER PRIMARY KEY, profile_id INTEGER, name TEXT);
        CREATE TABLE IF NOT EXISTS prev_lists(month TEXT, profile_id INTEGER, name TEXT, PRIMARY KEY(month, profile_id));
        CREATE TABLE IF NOT EXISTS reported(month TEXT, client_id INTEGER, ts TEXT, PRIMARY KEY(month, client_id));
        CREATE TABLE IF NOT EXISTS teachers(edunit_id INTEGER PRIMARY KEY, teacher_id INTEGER, teacher_name TEXT);
        CREATE TABLE IF NOT EXISTS api_log(ts TEXT, method TEXT);
        CREATE TABLE IF NOT EXISTS runs(day TEXT PRIMARY KEY, ts TEXT, added INTEGER, removed INTEGER, requests INTEGER);
        CREATE TABLE IF NOT EXISTS changes(ts TEXT, day TEXT, action TEXT, profile_id INTEGER, client_id INTEGER,
                                           name TEXT, office TEXT, details TEXT);
    """)
    return conn


def save_raw(conn, key, data):
    conn.execute("INSERT OR REPLACE INTO raw VALUES(?, ?, ?)",
                 (key, json.dumps(data, ensure_ascii=False), now().isoformat(timespec="seconds")))
    conn.commit()


def load_raw(conn, key):
    row = conn.execute("SELECT json FROM raw WHERE key=?", (key,)).fetchone()
    return json.loads(row[0]) if row else None


# ---------- HolliHop (faqat o'qish, so'rovlar sanaladi) ----------

class LimitExceeded(HHError):
    pass


class CountingClient(HHClient):
    def __init__(self, conn):
        super().__init__(config.HH_DOMAIN, config.HH_API_KEY)
        self.conn = conn
        self.count = 0

    def call(self, method, **params):
        if self.count >= MAX_REQUESTS:
            raise LimitExceeded(f"HH so'rovlari bir ishga tushishda {MAX_REQUESTS} tadan oshib ketdi, ish to'xtatildi")
        self.count += 1
        self.conn.execute("INSERT INTO api_log VALUES(?, ?)", (now().isoformat(timespec="seconds"), method))
        self.conn.commit()
        return super().call(method, **params)


def fetch_window(hh, conn, day):
    """O'tgan oyning 1-sanasidan boshlab hozirgi va kelajakdagi barcha guruh biriktirishlari (bitta umumiy so'rov)."""
    links = hh.ed_unit_students(edUnitTypes=config.GROUP_TYPES,
                                dateFrom=prev_month_start(day).isoformat(),
                                dateTo=(day + timedelta(days=400)).isoformat())
    links = [l for l in links if l.get("StudentClientId") and l.get("EdUnitOfficeOrCompanyName") not in EXCLUDE_OFFICES]
    save_raw(conn, "window", {"day": day.isoformat(), "links": links})
    return links


def studied_before(hh, conn, start):
    """`start` sanasidan oldin biror guruhda o'qigan o'quvchilar (ClientId). Oyiga bir marta olinadi, faqat ID saqlanadi."""
    key = f"studied_before:{start.isoformat()}"
    ids = load_raw(conn, key)
    if ids is None:
        links = hh.ed_unit_students(edUnitTypes=config.GROUP_TYPES, dateFrom="2000-01-01",
                                    dateTo=(start - timedelta(days=1)).isoformat())
        ids = sorted({l["StudentClientId"] for l in links
                      if l.get("StudentClientId") and parse_date(l.get("BeginDate")) and parse_date(l["BeginDate"]) < start})
        save_raw(conn, key, ids)
    return set(ids)


def profile_of(hh, conn, client_id):
    """ClientId → HH profil raqami (jadvaldagi ID). Bazada bo'lmasa bitta so'rov."""
    row = conn.execute("SELECT profile_id FROM students WHERE client_id=?", (client_id,)).fetchone()
    if row:
        return row[0]
    students = hh.call("GetStudents", clientId=client_id).get("Students") or []
    if not students:
        return None
    s = students[0]
    conn.execute("INSERT OR REPLACE INTO students VALUES(?, ?, ?)",
                 (client_id, s.get("Id"), clean(" ".join(filter(None, [s.get("LastName"), s.get("FirstName"), s.get("MiddleName")])))))
    conn.commit()
    return s.get("Id")


def schedule_of(hh, conn, edunit_id, day):
    """Guruhning dars jadvali (ustozlar sanalari bilan). Har bir guruh uchun kuniga ko'pi bilan bitta so'rov."""
    key = f"schedule:{edunit_id}"
    cached = load_raw(conn, key)
    if cached and cached.get("day") == day.isoformat():
        return cached["items"]
    units = hh.call("GetEdUnits", id=edunit_id, types=config.GROUP_TYPES).get("EdUnits") or []
    items = [{"BeginDate": (i.get("BeginDate") or "")[:10], "EndDate": (i.get("EndDate") or "")[:10],
              "TeacherIds": i.get("TeacherIds") or [], "Teachers": i.get("Teachers") or []}
             for i in ((units[0].get("ScheduleItems") or []) if units else [])]
    save_raw(conn, key, {"day": day.isoformat(), "items": items})
    return items


def teacher_of(hh, conn, edunit_id, on_date, day):
    """O'quvchi ketgan kundagi (on_date) ustoz: shu sanani o'z ichiga olgan jadval bandidan.
    Bunday band bo'lmasa, shu sanagacha bo'lgan eng oxirgi banddan."""
    on = on_date.isoformat()
    items = [i for i in schedule_of(hh, conn, edunit_id, day) if i["TeacherIds"] and i["BeginDate"]]
    covering = [i for i in items if i["BeginDate"] <= on <= (i["EndDate"] or "9999-12-31")]
    before = [i for i in items if i["BeginDate"] <= on]
    pick = max(covering or before or items, key=lambda i: i["BeginDate"], default=None)
    if not pick:
        return None, ""
    return pick["TeacherIds"][0], clean((pick["Teachers"] or [""])[0])


# ---------- Hisoblash ----------

def is_open(link, day):
    """Biriktirish shu kuni yoki undan keyin davom etadimi (filtrdagi «Интервал» chap katagi = bugun)."""
    end = parse_date(link.get("EndDate"))
    return end is None or end >= day


def leavers(links, day):
    """O'tgan oyning 1-sanasidan bugungacha o'qishi tugagan va bugundan boshlab hech qaysi guruhda o'qimaydiganlar."""
    by = defaultdict(list)
    for l in links:
        by[l["StudentClientId"]].append(l)
    start = prev_month_start(day)
    result = {}
    for cid, ls in by.items():
        if any(is_open(l, day) for l in ls):
            continue
        ended = [l for l in ls if parse_date(l.get("EndDate")) and start <= parse_date(l["EndDate"]) < day]
        if ended:
            result[cid] = max(ended, key=lambda l: l["EndDate"])
    return result


def closed_groups(links, day):
    """Hech kim o'qishda davom etmayotgan (to'liq tugagan) guruhlar: ularning o'quvchilari bitiruvchi, ketgan emas."""
    alive = {l["EdUnitId"] for l in links if is_open(l, day)}
    return {l["EdUnitId"] for l in links} - alive


def returned_ids(links, day):
    """Bugun yoki keyin davom etadigan faol (Normal) guruhi bor o'quvchilar."""
    return {l["StudentClientId"] for l in links if l.get("Status") == "Normal" and is_open(l, day)}


def started(links, day, before):
    """Oy boshidan bugungacha guruhga qo'shilgan va undan oldin hech qachon o'qimagan o'quvchilar, filial bo'yicha."""
    first = month_start(day)
    by = defaultdict(list)
    for l in links:
        b = parse_date(l.get("BeginDate"))
        if b and first <= b <= day:
            by[l["StudentClientId"]].append(l)
    earlier = before | {l["StudentClientId"] for l in links
                        if parse_date(l.get("BeginDate")) and parse_date(l["BeginDate"]) < first}
    counts = Counter()
    for cid, ls in by.items():
        if cid not in earlier:
            counts[min(ls, key=lambda l: l["BeginDate"])["EdUnitOfficeOrCompanyName"]] += 1
    return counts


# ---------- Google Sheets ----------

class Sheets:
    SCOPES = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive.readonly"]

    def __init__(self):
        from google.auth.transport.requests import AuthorizedSession
        from google.oauth2 import service_account
        if not SA_FILE.exists():
            raise RuntimeError(f"Google service account fayli topilmadi: {SA_FILE.name}")
        creds = service_account.Credentials.from_service_account_file(str(SA_FILE), scopes=self.SCOPES)
        self.s = AuthorizedSession(creds)
        self.base = f"https://sheets.googleapis.com/v4/spreadsheets/{SHEET_ID}"
        self._ids = None

    def _check(self, r):
        if r.status_code >= 400:
            raise RuntimeError(f"Google Sheets: HTTP {r.status_code} {r.text[:300]}")
        return r

    def sheet_ids(self):
        if self._ids is None:
            r = self._check(self.s.get(self.base, params={"fields": "sheets.properties(sheetId,title)"}))
            self._ids = {p["properties"]["title"]: p["properties"]["sheetId"] for p in r.json()["sheets"]}
        return self._ids

    def get(self, rng):
        r = self._check(self.s.get(f"{self.base}/values/{urllib.parse.quote(rng)}",
                                   params={"valueRenderOption": "FORMATTED_VALUE"}))
        return r.json().get("values", [])

    def update(self, data):
        """data: [(diapazon, qiymatlar, matnmi)]. RAW: sana matn bo'lib qoladi, raqamlar raqam."""
        body = {"valueInputOption": "RAW", "data": [{"range": rng, "values": vals} for rng, vals, _ in data]}
        self._check(self.s.post(f"{self.base}/values:batchUpdate", json=body))

    def batch(self, requests):
        if requests:
            self._check(self.s.post(f"{self.base}:batchUpdate", json={"requests": requests}))

    def delete_rows(self, name, rows):
        sid = self.sheet_ids()[name]
        self.batch([{"deleteDimension": {"range": {"sheetId": sid, "dimension": "ROWS", "startIndex": r - 1, "endIndex": r}}}
                    for r in sorted(rows, reverse=True)])

    def sort_stat(self, first, last):
        """STAT M:Z qatorlarini Q (Ketganlar foizi) bo'yicha o'sish tartibida saralaydi."""
        self.batch([{"sortRange": {"range": {"sheetId": self.sheet_ids()["STAT"], "startRowIndex": first - 1,
                                             "endRowIndex": last, "startColumnIndex": 12, "endColumnIndex": 26},
                                   "sortSpecs": [{"dimensionIndex": 16, "sortOrder": "ASCENDING"}]}}])

    def stat_pdf(self, rng):
        params = dict(PDF_PARAMS, gid=self.sheet_ids()["STAT"], range=rng)
        r = self._check(self.s.get(f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/export", params=params))
        return r.content


PDF_PARAMS = {"format": "pdf", "portrait": "false", "fitw": "true", "gridlines": "false", "printtitle": "false",
              "sheetnames": "false", "pagenum": "UNDEFINED", "top_margin": "0.2", "bottom_margin": "0.2",
              "left_margin": "0.2", "right_margin": "0.2"}


class GasSheets:
    """Jadval ichidagi Apps Script ko'prigi orqali (apps_script/ketganlar.gs). Skript o'zi ham faqat
    oylik varaqlar va STAT ga ruxsat beradi."""

    def __init__(self):
        if not GAS_URL or not GAS_SECRET:
            raise RuntimeError("KETGANLAR_GAS_URL yoki KETGANLAR_GAS_SECRET sozlanmagan")

    def _call(self, action, **payload):
        body = json.dumps({"secret": GAS_SECRET, "action": action, **payload}).encode("utf-8")
        req = urllib.request.Request(GAS_URL, data=body, headers={"Content-Type": "application/json"})
        with urllib.request.urlopen(req, timeout=180) as resp:
            text = resp.read().decode("utf-8")
        try:
            out = json.loads(text)
        except json.JSONDecodeError:
            raise RuntimeError(f"Apps Script javobi JSON emas (deploy sozlamasini tekshiring): {text[:200]}")
        if not out.get("ok"):
            raise RuntimeError(f"Apps Script: {out.get('error')}")
        return out.get("result")

    def ping(self):
        return self._call("ping")

    def get(self, rng):
        rows = self._call("get", range=rng) or []
        while rows and not any(str(c).strip() for c in rows[-1]):
            rows.pop()
        return [[str(c) for c in r] for r in rows]

    def update(self, data):
        self._call("update", data=[{"range": rng, "values": vals, "text": bool(text)} for rng, vals, text in data])

    def delete_rows(self, name, rows):
        if rows:
            self._call("deleteRows", sheet=name, rows=sorted(rows, reverse=True))

    def sort_stat(self, first, last):
        self._call("sort", range=f"M{first}:Z{last}", column=17)

    def stat_pdf(self, rng):
        import base64
        return base64.b64decode(self._call("pdf", params=dict(PDF_PARAMS, range=rng)))


def open_sheets():
    return GasSheets() if GAS_URL else Sheets()


class XlsxSheets:
    """Faqat o'qish: Google'ga ulanmasdan, yuklab olingan xlsx nusxa bilan sinab ko'rish uchun."""

    def __init__(self, path):
        import openpyxl
        self.wb = openpyxl.load_workbook(path)

    def get(self, rng):
        name, cells = rng.split("!")
        ws = self.wb[name]
        m = re.match(r"([A-Z]+)(\d*):([A-Z]+)(\d*)", cells)
        from openpyxl.utils import column_index_from_string as ci
        c1, r1, c2, r2 = ci(m[1]), int(m[2] or 1), ci(m[3]), int(m[4] or ws.max_row)
        out = []
        for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2, values_only=True):
            out.append(["" if v is None else (str(int(v)) if isinstance(v, float) and v.is_integer() else str(v)) for v in row])
        while out and not any(out[-1]):
            out.pop()
        return out


def read_month_sheet(sh, name):
    """Oylik varaq: A..I ustunlari. Qaytaradi: [(qator raqami, qiymatlar)]."""
    rows = sh.get(f"{name}!A2:O")
    return [(i + 2, r + [""] * (15 - len(r))) for i, r in enumerate(rows) if any(c.strip() for c in r[:4])]


def find_stat_block(sh, day):
    """STAT varag'ida joriy oy bloki: sarlavhasida «1-<Oy> holati» bo'lgan qator."""
    rows = sh.get("STAT!M1:Z1200")
    key = f"1-{MONTHS[day.month - 1].lower()}"
    found = None
    # Yangi bloklar pastga qo'shiladi: bir xil oy nomli bloklardan eng pastdagisi olinadi
    # (aks holda kelasi yil iyulida 2026-yil iyul bloki ustidan yozilib ketardi)
    for i, r in enumerate(rows):
        cell = norm(r[2]) if len(r) > 2 else ""
        if key in cell and "holati" in cell:
            data = []
            j = i + 2
            while j < len(rows) and len(rows[j]) > 1 and rows[j][1].strip() and to_int(rows[j][0]) is not None:
                data.append((j + 1, rows[j] + [""] * (14 - len(rows[j]))))
                j += 1
            if data:
                found = (i + 1, data, r[0] if r else "")
    if found:
        head, data, stamp = found
        try:
            d = datetime.strptime(stamp.strip(), "%d.%m.%Y").date()
        except ValueError:
            d = None  # yangi blok: sana katagi hali bo'sh
        if d is None or (d.year, d.month) == (day.year, day.month):
            return head, data
        raise RuntimeError(f"STAT dagi eng oxirgi «1-{MONTHS[day.month - 1]} holati» bloki {stamp} sanasiga tegishli "
                           f"(o'tgan yil). {day.year}-yil uchun yangi blok qo'shing")
    raise RuntimeError(f"STAT varag'ida «1-{MONTHS[day.month - 1]} holati» bloki topilmadi")


# ---------- Asosiy ish ----------

def build_plan(hh, conn, sh, day, lookup=True):
    """lookup=False: har bir o'quvchi uchun alohida so'rov yuborilmaydi (faqat ko'rib chiqish uchun)."""
    name = month_sheet(sh, day)
    links = fetch_window(hh, conn, day)
    rows = read_month_sheet(sh, name)
    in_sheet_ids = {to_int(r[2]) for _, r in rows if to_int(r[2])}
    in_sheet_names = {norm(r[1]) for _, r in rows}

    prev_month = prev_month_start(day).strftime("%Y-%m")
    prev_rows = None
    prev = conn.execute("SELECT profile_id, name FROM prev_lists WHERE month=?", (prev_month,)).fetchall()
    if not prev:
        # O'tgan oy ro'yxati bazada yo'q bo'lsa, o'tgan oy varag'idan olinadi (faqat ID va ism)
        prev_rows = read_month_sheet(sh, month_sheet(sh, prev_month_start(day)))
        if lookup:
            conn.executemany("INSERT OR IGNORE INTO prev_lists VALUES(?, ?, ?)",
                             [(prev_month, to_int(r[2]), norm(r[1])) for _, r in prev_rows if to_int(r[2])])
            conn.commit()
        prev = [(to_int(r[2]), norm(r[1])) for _, r in prev_rows if to_int(r[2])]
    prev_ids = {p[0] for p in prev}
    prev_names = {p[1] for p in prev}

    closed = closed_groups(links, day)

    month_key = month_start(day).strftime("%Y-%m")
    carry = []  # 2026-12-02 dan o'tgan oy ko'chirilmaydi: varaqqa faqat shu oyda guruhdan chiqarilganlar tushadi

    # 1) Yangi ketganlar: jadvalda ham, o'tgan oy ro'yxatida ham yo'qlar
    # Bot shu oy oldin qo'shgan, keyin jadvaldan qo'lda o'chirilganlar qayta qo'shilmaydi
    month_from = month_start(day).isoformat()
    dismissed = {r[0] for r in conn.execute(
        "SELECT client_id FROM changes WHERE action='ketdi' AND day>=?", (month_from,))}
    new_rows = []
    first = month_start(day)
    known = in_sheet_names | prev_names  # ism bo'yicha bor: so'rov yo'q
    candidates = [(cid, link) for cid, link in sorted(leavers(links, day).items(), key=lambda x: x[1]["EndDate"])
                  if norm(link.get("StudentName")) not in known
                  # Shu oyda guruhi bilan tugatganlar (bitiruvchilar) ham qo'shiladi: ularni xodimlar o'zi ajratadi.
                  # O'tgan oyda guruhi bilan tugatganlar xatolik emas, ular haqida xabar berilmaydi.
                  and (link["EdUnitId"] not in closed or parse_date(link["EndDate"]) >= month_start(day))]
    # Faqat shu oyda ketganlar qo'shiladi; o'tgan oyda ketgan, lekin o'tgan oy ro'yxatida yo'qlar
    # qo'shilmaydi va statistikaga kirmaydi: ular haqida faqat xabar beriladi (har biri oyiga bir marta)
    month_key = first.strftime("%Y-%m")
    reported = {r[0] for r in conn.execute("SELECT client_id FROM reported WHERE month=?", (month_key,))}
    suspects = []
    for cid, link in candidates:
        if parse_date(link["EndDate"]) < first and cid not in reported:
            if lookup:
                pid = profile_of(hh, conn, cid)
            else:
                row = conn.execute("SELECT profile_id FROM students WHERE client_id=?", (cid,)).fetchone()
                pid = row[0] if row else f"?{cid}"
            suspects.append({"client_id": cid, "profile_id": pid, "name": clean(link.get("StudentName")),
                             "office": link.get("EdUnitOfficeOrCompanyName") or "",
                             "group": link.get("EdUnitName") or "", "end": link["EndDate"][:10]})
    pending = [(cid, link) for cid, link in candidates
               if parse_date(link["EndDate"]) >= first and cid not in dismissed]
    if lookup and len(pending) > 150:
        raise LimitExceeded(f"{len(pending)} ta yangi ketgan chiqdi, bu odatdagidan juda ko'p. Avval preview bilan tekshiring")
    uncached = [cid for cid, _ in pending
                if not conn.execute("SELECT 1 FROM students WHERE client_id=?", (cid,)).fetchone()]
    if lookup and len(uncached) > 10:
        # Ko'p o'quvchi (masalan butun guruh bitirgan): profillar bittalab emas, umumiy ro'yxatdan olinadi
        for s in hh.paged("GetStudents", "Students"):
            if s.get("ClientId"):
                conn.execute("INSERT OR REPLACE INTO students VALUES(?, ?, ?)", (s["ClientId"], s.get("Id"), clean(
                    " ".join(filter(None, [s.get("LastName"), s.get("FirstName"), s.get("MiddleName")])))))
        conn.commit()
    for cid, link in pending:
        if lookup:
            pid = profile_of(hh, conn, cid)
            if pid is None or pid in in_sheet_ids or pid in prev_ids:
                continue
            tid, tname = teacher_of(hh, conn, link["EdUnitId"], parse_date(link["EndDate"]), day)
        else:
            row = conn.execute("SELECT profile_id FROM students WHERE client_id=?", (cid,)).fetchone()
            pid = row[0] if row else f"?{cid}"
            tid, tname = None, "?"
        discipline = clean(link.get("EdUnitDiscipline"))
        new_rows.append({
            "client_id": cid, "profile_id": pid, "office": link.get("EdUnitOfficeOrCompanyName") or "",
            "values": [fmt(day), clean(link.get("StudentName")), pid, link.get("EdUnitOfficeOrCompanyName") or "",
                       tname, "" if norm(discipline) == HAFTADA_BIR_KUN else discipline,
                       tid if tid is not None else "", PROFILE_URL.format(pid), ""],
            "group": link.get("EdUnitName") or "", "end": link["EndDate"][:10],
        })

    # 2) Qaytganlar: jadvaldagi o'quvchi yana faol guruhda
    active = returned_ids(links, day)
    by_name = defaultdict(set)
    for l in links:
        by_name[norm(l.get("StudentName"))].add(l["StudentClientId"])
    remove = []
    for row_no, r in rows:
        pid = to_int(r[2])
        if pid is None:
            continue
        candidates = by_name.get(norm(r[1]), set()) & active
        for cid in candidates:
            # Faqat o'chirishdan oldin aniq tekshiriladi: ism bir xil boshqa o'quvchi bo'lishi mumkin
            if (profile_of(hh, conn, cid) if lookup else pid) == pid:
                remove.append({"row": row_no, "profile_id": pid, "client_id": cid, "name": r[1], "office": r[3],
                               "groups": ", ".join(sorted({l.get("EdUnitName") or "" for l in links
                                                           if l["StudentClientId"] == cid and is_open(l, day)}))})
                break

    # 3) Dars boshlaganlar
    before = studied_before(hh, conn, month_start(day))
    starts = started(links, day, before)

    # 4) STAT: Ketganlar = oylik varaqdagi filial qatorlari − Hisobga olinmasin (R) − Muzlatganlar (S)
    removed_rows = {x["row"] for x in remove}
    per_office = Counter(r[3].strip() for row_no, r in rows if row_no not in removed_rows)
    per_office.update(x["office"] for x in new_rows)
    per_office.update(str(v[3]).strip() for v in carry)
    head, block = find_stat_block(sh, day)
    stat = []
    for row_no, r in block:
        office = r[1].strip()
        ketgan = per_office.get(office, 0) - int(to_num(r[5])) - int(to_num(r[6]))
        if ketgan < 0:
            # Ketganlar soni manfiy bo'lolmaydi: R/S dagi o'quvchilar oylik varaqda yo'q (xodimlar tekshiradi)
            log.warning("%s: Ketganlar manfiy chiqdi (%d qator - R %s - S %s), 0 yozildi", office,
                        per_office.get(office, 0), r[5], r[6])
            ketgan = 0
        stat.append({"row": row_no, "office": office, "aktiv": to_num(r[2]), "old_p": r[3], "old_u": r[8],
                     "ketgan": ketgan, "boshlagan": starts.get(office, 0)})
    unknown = sorted(set(per_office) - {s["office"] for s in stat})
    return {"day": day, "sheet": name, "month": month_key, "carry": carry, "new": new_rows, "suspects": suspects, "remove": remove, "stat_head": head, "stat": stat,
            "unknown_offices": unknown, "requests": hh.count}


def print_plan(p):
    print(f"\n=== {fmt(p['day'])} | varaq: {p['sheet']} | HH so'rovlari: {p['requests']} ===")
    if p["carry"]:
        print(f"\nO'tgan oy varag'idan ko'chiriladi ({len(p['carry'])}):")
        for v in p["carry"]:
            print(f"  > {v[1]} | ID {v[2]} | {v[3]} | ustoz: {v[4] or '—'} | toifa: {v[5] or '—'}")
    print(f"\nYangi ketganlar ({len(p['new'])}):")
    for x in p["new"]:
        v = x["values"]
        print(f"  + {v[1]} | ID {v[2]} | {v[3]} | {x['group']} | tugagan {x['end']} | ustoz: {v[4] or '—'} | toifa: {v[5] or '—'}")
    if p["suspects"]:
        print(f"\nXato ehtimoli, qo'shilmaydi, xabar yuboriladi ({len(p['suspects'])}):")
        for x in p["suspects"]:
            print(f"  ! {x['name']} | ID {x['profile_id']} | {x['office']} | {x['group']} | tugagan {x['end']}")
    print(f"\nQaytganlar, o'chiriladi ({len(p['remove'])}):")
    for x in p["remove"]:
        print(f"  - {x['row']}-qator: {x['name']} | ID {x['profile_id']} | {x['office']} | hozir: {x['groups']}")
    print(f"\nSTAT ({p['stat_head']}-qator bloki):")
    print(f"  {'Filial':11} {'Aktiv':>6} {'Ketgan':>12} {'Foiz':>7} {'Boshlagan':>14}")
    for s in sorted(p["stat"], key=lambda s: s["ketgan"] / s["aktiv"] if s["aktiv"] else 0):
        foiz = f"{s['ketgan'] / s['aktiv'] * 100:.2f}%" if s["aktiv"] else "—"
        print(f"  {s['office']:11} {s['aktiv']:6.0f} {s['old_p'] or '—':>5} → {s['ketgan']:<4} {foiz:>7} "
              f"{s['old_u'] or '—':>6} → {s['boshlagan']}")
    if p["unknown_offices"]:
        print(f"\nDiqqat: STAT da yo'q filiallar: {', '.join(p['unknown_offices'])}")


def apply_plan(conn, sh, p):
    name = p["sheet"]
    stamp = now().isoformat(timespec="seconds")
    day = p["day"].isoformat()
    # Zaxira: o'chiriladigan qatorlar (A:O to'liq) va STAT blokining eski holati bazaga yoziladi
    backup = {"rows": {x["row"]: sh.get(f"{name}!A{x['row']}:O{x['row']}") for x in p["remove"]},
              "stat": sh.get(f"STAT!M{p['stat_head']}:Z{max(s['row'] for s in p['stat']) + 3}")}
    save_raw(conn, f"backup:{stamp}", backup)
    # Qaytganlarni pastdan yuqoriga o'chirish (qator raqamlari surilmasligi uchun)
    sh.delete_rows(name, [x["row"] for x in p["remove"]])
    for x in p["remove"]:
        conn.execute("INSERT INTO changes VALUES(?, ?, 'qaytdi', ?, ?, ?, ?, ?)",
                     (stamp, day, x["profile_id"], x["client_id"], x["name"], x["office"], x["groups"]))
    values = p["carry"] + [x["values"] for x in p["new"]]
    if values:
        if not sh.get(f"{name}!A1:O1"):
            # Yangi ochilgan bo'sh varaq: sarlavha qatori o'tgan oy varag'idan olinadi
            head = sh.get(f"{month_sheet(sh, prev_month_start(p['day']))}!A1:O1")
            if head:
                sh.update([(f"{name}!A1:O1", [head[0] + [""] * (15 - len(head[0]))], False)])
        # A–D bo'yicha: Sana (A) yozilmay qo'lda qo'shilgan qator ustidan yozib yuborilmasligi uchun
        last = max(len(sh.get(f"{name}!A1:D")), 1) + 1
        end = last + len(values) - 1
        # Sana (A) mavjud qatorlardagidek matn bo'lib yoziladi, qolgani (ID raqam) o'z holicha
        sh.update([(f"{name}!A{last}:A{end}", [v[:1] for v in values], True),
                   (f"{name}!B{last}:I{end}", [v[1:] for v in values], False)])
    if load_raw(conn, f"carry:{p['month']}") is None:
        save_raw(conn, f"carry:{p['month']}", {"day": day, "rows": len(p["carry"])})
    if p["new"]:
        for x in p["new"]:
            conn.execute("INSERT INTO changes VALUES(?, ?, 'ketdi', ?, ?, ?, ?, ?)",
                         (stamp, day, x["profile_id"], x["client_id"], x["values"][1], x["office"], x["group"]))
    data = [(f"STAT!M{p['stat_head']}", [[fmt(p["day"])]], True)]
    for s in p["stat"]:
        data.append((f"STAT!P{s['row']}", [[s["ketgan"]]], False))
        data.append((f"STAT!U{s['row']}", [[s["boshlagan"]]], False))
    sh.update(data)
    # Qatorlarni Ketganlar foizi (Q) bo'yicha o'sish tartibida saralash; qator butunligicha ko'chadi
    rows = [s["row"] for s in p["stat"]]
    sh.sort_stat(min(rows), max(rows))
    conn.commit()


def screenshot(sh, p):
    import pymupdf
    rows = [s["row"] for s in p["stat"]]
    pdf = sh.stat_pdf(f"M{p['stat_head']}:Z{max(rows) + 3}")
    doc = pymupdf.open(stream=pdf, filetype="pdf")
    page = doc[0]
    box = None
    for _, rect in page.get_bboxlog():
        r = pymupdf.Rect(rect)
        if r.is_empty or r.width >= page.rect.width * 0.99:
            continue
        box = r if box is None else box | r
    clip = (box + (-6, -6, 6, 6)) & page.rect if box else page.rect
    png = page.get_pixmap(matrix=pymupdf.Matrix(3, 3), clip=clip).tobytes("png")
    (config.BASE_DIR / "ketganlar_stat.png").write_bytes(png)
    return png


def tg(method, fields, files=None):
    boundary = uuid.uuid4().hex
    body = b""
    for k, v in fields.items():
        body += f'--{boundary}\r\nContent-Disposition: form-data; name="{k}"\r\n\r\n{v}\r\n'.encode()
    for k, (fname, data, ctype) in (files or {}).items():
        body += (f'--{boundary}\r\nContent-Disposition: form-data; name="{k}"; filename="{fname}"\r\n'
                 f"Content-Type: {ctype}\r\n\r\n").encode() + data + b"\r\n"
    body += f"--{boundary}--\r\n".encode()
    req = urllib.request.Request(f"https://api.telegram.org/bot{BOT_TOKEN}/{method}", data=body,
                                 headers={"Content-Type": f"multipart/form-data; boundary={boundary}"})
    with urllib.request.urlopen(req, timeout=60) as resp:
        return json.loads(resp.read().decode("utf-8"))


def send_photo(png, caption):
    if not BOT_TOKEN or not CHAT_ID:
        raise RuntimeError("KETGANLAR_BOT_TOKEN yoki KETGANLAR_CHAT_ID sozlanmagan")
    fields = {"chat_id": CHAT_ID, "caption": caption}
    if THREAD_ID:
        fields["message_thread_id"] = THREAD_ID
    tg("sendPhoto", fields, {"photo": ("statistika.png", png, "image/png")})


def suspects_text(p):
    prev = MONTHS[prev_month_start(p["day"]).month - 1]
    lines = [f"Diqqat: {len(p['suspects'])} ta o'quvchida xatolik bor. O'qishi {prev} oyida tugagan, "
             f"lekin {prev} ro'yxatida yo'q. Ular {p['sheet']} ga qo'shilmadi va statistikaga kirmadi, tekshirib ko'ring:", ""]
    for i, x in enumerate(p["suspects"], 1):
        lines.append(f"{i}. {x['name']} ({x['office']}, {x['group']}), tugagan {fmt(parse_date(x['end']))}")
        if isinstance(x["profile_id"], int):
            lines.append(PROFILE_URL.format(x["profile_id"]))
    return "\n".join(lines)


def split_text(text, limit=4000):
    """Telegram xabari 4096 belgidan oshmasligi uchun matnni qatorlar bo'yicha bo'laklarga ajratadi."""
    parts, cur = [], ""
    for line in text.split("\n"):
        while len(line) > limit:
            if cur:
                parts.append(cur)
                cur = ""
            parts.append(line[:limit])
            line = line[limit:]
        if cur and len(cur) + 1 + len(line) > limit:
            parts.append(cur)
            cur = line
        else:
            cur = f"{cur}\n{line}" if cur else line
    if cur:
        parts.append(cur)
    return parts


def warn_admin(text):
    log.warning(text)
    if ADMIN_CHAT_ID and BOT_TOKEN and not DRY_RUN:
        try:
            tg("sendMessage", {"chat_id": ADMIN_CHAT_ID, "text": text})
        except Exception:
            log.exception("Ogohlantirishni yuborib bo'lmadi")


def job(day, dry=False, manual=False):
    """manual=True (once buyrug'i): kun «bajarildi» deb belgilanmaydi, kechki jadvaldagi yuborish baribir bo'ladi."""
    conn = connect()
    hh = CountingClient(conn)
    try:
        sh = open_sheets()
        p = build_plan(hh, conn, sh, day)
        print_plan(p)
        if dry or DRY_RUN:
            print("\n(DRY_RUN: jadvalga yozilmadi, Telegramga yuborilmadi)")
            return p
        apply_plan(conn, sh, p)
        png = screenshot(sh, p)
        send_photo(png, f"Ketganlar va dars boshlaganlar, {fmt(day)}")
        log.info("%s: statistika rasmi Telegramga yuborildi%s", day, " (qo'lda)" if manual else "")
        # Rasm ketishi bilan kun «bajarildi» deb yoziladi: keyingi qadamlardagi xato qayta urinishga
        # va rasmning ikkinchi marta yuborilishiga olib kelmasin (kuniga faqat bitta xabar)
        if not manual:
            conn.execute("INSERT OR REPLACE INTO runs VALUES(?, ?, ?, ?, ?)",
                         (day.isoformat(), now().isoformat(timespec="seconds"), len(p["new"]), len(p["remove"]), hh.count))
        conn.commit()
        if p["suspects"]:
            try:
                for part in split_text(suspects_text(p)):
                    tg("sendMessage", {"chat_id": ADMIN_CHAT_ID or CHAT_ID, "text": part,
                                       "disable_web_page_preview": "true"})
                log.info("%s: %d ta o'quvchi haqida xatolik xabari yuborildi: %s", day, len(p["suspects"]),
                         ", ".join(str(x["profile_id"]) for x in p["suspects"]))
                conn.executemany("INSERT OR IGNORE INTO reported VALUES(?, ?, ?)",
                                 [(month_start(day).strftime("%Y-%m"), x["client_id"], now().isoformat(timespec="seconds"))
                                  for x in p["suspects"]])
                conn.commit()
            except Exception:
                log.exception("%s: xatolik haqidagi xabarni yuborib bo'lmadi (rasm yuborilgan)", day)
        log.info("%s: +%d ketgan, -%d qaytgan, HH so'rovlari: %d", day, len(p["new"]), len(p["remove"]), hh.count)
        return p
    except LimitExceeded as e:
        warn_admin(f"Ketganlar boti: {e}. Sabab tekshirilmaguncha bot qayta urinmaydi.")
        raise
    finally:
        conn.close()


def preview(day, xlsx=None):
    conn = connect()
    hh = CountingClient(conn)
    try:
        sh = XlsxSheets(xlsx) if xlsx else open_sheets()
        p = build_plan(hh, conn, sh, day, lookup=False)
        print_plan(p)
        print("\n(PREVIEW: hech narsa yozilmadi va yuborilmadi; ID va ustoz faqat haqiqiy ishga tushishda olinadi)")
    finally:
        conn.close()


def seed_prev(path, name, month):
    """O'tgan oy ro'yxatini (faqat ID va ism) bazaga yozadi. Google'ga ulanmaydi."""
    sh = XlsxSheets(path)
    rows = read_month_sheet(sh, name)
    conn = connect()
    conn.execute("DELETE FROM prev_lists WHERE month=?", (month,))
    conn.executemany("INSERT OR IGNORE INTO prev_lists VALUES(?, ?, ?)",
                     [(month, to_int(r[2]), norm(r[1])) for _, r in rows if to_int(r[2])])
    conn.commit()
    print(f"{name}: {len(rows)} ta qator → prev_lists[{month}]")


def single_instance():
    """Bot faqat bitta nusxada ishlashi uchun (aks holda xabar ikki marta ketadi)."""
    import socket
    lock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        lock.bind(("127.0.0.1", int(os.environ.get("KETGANLAR_LOCK_PORT") or 47821)))
    except OSError:
        log.info("Ketganlar boti allaqachon ishlab turibdi, ikkinchi nusxa yopildi")
        sys.exit(0)
    return lock


def keep_awake(on):
    """Ish davomida Windows uxlab qolmasligi uchun (faqat Windows'da)."""
    try:
        import ctypes
        ES_CONTINUOUS, ES_SYSTEM_REQUIRED = 0x80000000, 0x00000001
        ctypes.windll.kernel32.SetThreadExecutionState(ES_CONTINUOUS | (ES_SYSTEM_REQUIRED if on else 0))
    except Exception:
        pass


def is_done(d):
    conn = connect()
    try:
        return conn.execute("SELECT 1 FROM runs WHERE day=?", (d.isoformat(),)).fetchone() is not None
    finally:
        conn.close()


def due_day(t):
    """Hozir bajarilishi kerak bo'lgan kun yoki None: bugun ish kuni, vaqti (SEND_TIME) kelgan va hali
    bajarilmagan bo'lsa, bugun. Kuniga faqat bitta xabar: o'tkazib yuborilgan o'tgan kunlar keyin yuborilmaydi."""
    d = t.date()
    if is_work_day(d) and t.time() >= datetime.strptime(SEND_TIME, "%H:%M").time() and not is_done(d):
        return d
    return None


def skip_reason(d):
    """Shu kuni jadval bo'yicha nega yuborilmasligi (logga yozish uchun)."""
    if d.weekday() == 6:
        return "yakshanba, dam olish kuni"
    if not (2 <= d.day <= last_day(d) - 1):
        return "oyning 1-sanasi yoki oxirgi kuni, bu kunni xodimlar qo'lda qiladi"
    conn = connect()
    try:
        row = conn.execute("SELECT ts FROM runs WHERE day=?", (d.isoformat(),)).fetchone()
    finally:
        conn.close()
    return f"bugungi ish allaqachon bajarilgan ({row[0]})" if row else "sababi noma'lum"


def job_lock():
    """Jadvalga yozadigan ish bir vaqtda faqat bitta jarayonda bajarilishi uchun qulf (band bo'lsa None)."""
    import socket
    lock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        lock.bind(("127.0.0.1", int(os.environ.get("KETGANLAR_JOB_PORT") or 47822)))
    except OSError:
        lock.close()
        return None
    return lock


def run_due(d):
    """Bitta kunning ishini bajaradi; boshqa jarayon shu payt bajarayotgan bo'lsa, kutmay chiqadi."""
    lock = job_lock()
    if lock is None:
        log.info("%s ishi boshqa jarayonda bajarilyapti", d)
        return
    keep_awake(True)
    try:
        if not is_done(d):
            if d != now().date():
                log.info("O'tkazib yuborilgan kun bajarilyapti: %s", d)
            job(d)
    finally:
        keep_awake(False)
        lock.close()


def run_forever():
    _lock = single_instance()  # noqa: F841 (jarayon tugaguncha ochiq turadi)
    failures = {}
    log.info("Ketganlar boti ishga tushdi: dushanba-shanba %s da", SEND_TIME)
    noted = None
    while True:
        t = now()
        d = due_day(t)
        if d is None and noted != t.date() and t.time() >= datetime.strptime(SEND_TIME, "%H:%M").time():
            noted = t.date()
            log.info("%s %s: yuborilmaydi, %s", t.date(), SEND_TIME, skip_reason(t.date()))
        if d is not None and failures.get(d, 0) < 3:
            try:
                run_due(d)
            except LimitExceeded:
                failures[d] = 3
            except Exception:
                failures[d] = failures.get(d, 0) + 1
                log.exception("Ketganlar ishi bajarilmadi (%d-urinish)", failures[d])
                if failures[d] >= 3:
                    warn_admin(f"Ketganlar boti {fmt(d)} kuni 3 marta urinib ham ishlamadi, logni tekshiring.")
                time.sleep(600)
                continue
        time.sleep(60)


def wake():
    """Windows Task Scheduler kompyuterni uyg'otib shu buyruqni ishga tushiradi (SEND_TIME dan bir necha daqiqa oldin).
    Vaqt kelguncha kompyuterni uyg'oq ushlab turadi, keyin kunning ishini bajaradi."""
    keep_awake(True)
    try:
        target = datetime.combine(now().date(), datetime.strptime(SEND_TIME, "%H:%M").time(), tzinfo=config.TZ)
        wait = (target - now()).total_seconds()
        if 0 < wait <= 15 * 60:
            time.sleep(wait + 5)
        for attempt in range(3):
            d = due_day(now())
            if d is None:
                log.info("wake: %s yuborilmaydi, %s", now().date(), skip_reason(now().date()))
                return
            try:
                run_due(d)
                return
            except LimitExceeded:
                return
            except Exception:
                log.exception("wake: ish bajarilmadi (%d-urinish)", attempt + 1)
                time.sleep(300)
    finally:
        keep_awake(False)


def setup_logging():
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s",
                        handlers=[logging.FileHandler(LOG_PATH, encoding="utf-8"), logging.StreamHandler()])


def main():
    for _s in (sys.stdout, sys.stderr):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    setup_logging()
    args = sys.argv[1:]
    cmd = args[0] if args else "preview"
    if cmd == "preview":
        xlsx = args[args.index("--xlsx") + 1] if "--xlsx" in args else None
        day = date.fromisoformat(args[args.index("--day") + 1]) if "--day" in args else now().date()
        preview(day, xlsx)
    elif cmd == "once":
        lock = job_lock()
        if lock is None:
            print("Hozir bot jadval bo'yicha ishlayapti, bir daqiqadan keyin qayta urinib ko'ring.")
            return
        try:
            job(now().date(), dry="--dry" in args, manual=True)
        finally:
            lock.close()
    elif cmd == "wake":
        wake()
    elif cmd == "run":
        run_forever()
    elif cmd == "seed-prev":
        seed_prev(args[1], args[2], args[3])
    elif cmd == "ping":
        sh = open_sheets()
        print("Ulanish bor:", sh.ping() if isinstance(sh, GasSheets) else list(sh.sheet_ids()))
    elif cmd == "requests":
        conn = connect()
        for d, n in conn.execute("SELECT substr(ts,1,10), count(*) FROM api_log GROUP BY 1 ORDER BY 1 DESC LIMIT 14"):
            print(d, n)
    else:
        print(__doc__)


if __name__ == "__main__":
    try:
        main()
    except (SystemExit, KeyboardInterrupt):
        raise
    except Exception:
        # Qo'lda (once) yoki oynasiz (pythonw) ishga tushganda ham xato logda qolsin
        log.exception("ketganlar.py %s xato bilan tugadi", " ".join(sys.argv[1:]))
        raise
