import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import json
import os
import sys
import datetime
import calendar
import csv
import subprocess
import threading
import traceback
import shutil
import urllib.request

try:
    from plyer import notification as _plyer_notification
except Exception:
    _plyer_notification = None

DATA_FILE = "veriler.json"
LOG_FILE = "hata_log.txt"
INSTALL_FLAG = "kurulum_tamamlandi.flag"
DEFAULT_INSTALL_DIR = r"C:\BorcTakip"
ROWS_PER_PAGE = 20
COLUMNS = [
    "Borçlu Adı Soyadı",
    "Telefon",
    "Tutar (TL)",
    "Türü",
    "Ödeme Tarihi",
    "Durum",
    "Notlar",
]

TURKEY_CITIES = {
    "Adana": (37.0000, 35.3213),
    "Ankara": (39.9334, 32.8597),
    "Antalya": (36.8969, 30.7133),
    "Bursa": (40.1885, 29.0610),
    "Diyarbakır": (37.9144, 40.2306),
    "Erzurum": (39.9055, 41.2658),
    "Eskişehir": (39.7767, 30.5206),
    "Gaziantep": (37.0662, 37.3833),
    "İstanbul": (41.0082, 28.9784),
    "İzmir": (38.4237, 27.1428),
    "Karaman": (37.1759, 33.2287),
    "Kayseri": (38.7312, 35.4787),
    "Konya": (37.8746, 32.4932),
    "Mersin": (36.8121, 34.6415),
    "Samsun": (41.2867, 36.3300),
    "Trabzon": (41.0027, 39.7168),
}

MONTH_NAMES_TR = [
    "", "Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran",
    "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"
]

WEATHER_CODES_TR = {
    0: "Açık", 1: "Az Bulutlu", 2: "Parçalı Bulutlu", 3: "Kapalı",
    45: "Sisli", 48: "Kırağı/Sis", 51: "Hafif Çiseleme", 61: "Yağmurlu",
    63: "Orta Yağmurlu", 71: "Kar Yağışlı", 80: "Sağanak", 95: "Fırtına"
}


def get_app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def get_data_path():
    return os.path.join(get_app_dir(), DATA_FILE)


def write_crash_log(exc_text):
    try:
        log_path = os.path.join(get_app_dir(), LOG_FILE)
        stamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with open(log_path, "a", encoding="utf-8") as f:
            f.write(f"\n[{stamp}]\n{exc_text}\n")
    except Exception:
        pass


def parse_date_safe(date_str):
    date_str = (date_str or "").strip()
    for fmt in ("%d.%m.%Y", "%d/%m/%Y"):
        try:
            return datetime.datetime.strptime(date_str, fmt).date()
        except ValueError:
            continue
    return None


def parse_amount_safe(val):
    s = (val or "").replace("TL", "").replace(" ", "").strip()
    if not s:
        return 0.0
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    else:
        parts = s.split(".")
        if len(parts) > 1 and all(len(p) == 3 for p in parts[1:]):
            s = "".join(parts)
    try:
        return float(s)
    except ValueError:
        return 0.0


def format_tl(amount):
    return f"{amount:,.2f} TL".replace(",", "X").replace(".", ",").replace("X", ".")


def open_windows_notification_settings():
    if sys.platform.startswith("win"):
        try:
            subprocess.Popen(["cmd", "/c", "start", "ms-settings:notifications"], shell=False)
        except Exception:
            pass


def prompt_notification_permission_if_needed(parent=None):
    if not sys.platform.startswith("win"):
        return
    flag_file = os.path.join(get_app_dir(), "bildirim_izin_soruldu.flag")
    if os.path.exists(flag_file):
        return
    msg = (
        "Bildirimlerin masaüstünde görünmesi için Windows Bildirimleri açık olmalıdır.\n\n"
        "Şimdi Windows Bildirim Ayarları açılsın mı?"
    )
    try:
        if messagebox.askyesno("Bildirim İzni", msg, parent=parent):
            open_windows_notification_settings()
        with open(flag_file, "w", encoding="utf-8") as f:
            f.write("ok")
    except Exception:
        pass


def build_year_range_schedule(day_of_month, start_year, end_year):
    if end_year < start_year:
        start_year, end_year = end_year, start_year
    items = []
    for year in range(start_year, end_year + 1):
        for month in range(1, 13):
            last_day = calendar.monthrange(year, month)[1]
            d = min(day_of_month, last_day)
            dt = datetime.date(year, month, d)
            label = f"{year} {MONTH_NAMES_TR[month]} {d}"
            items.append((label, dt.strftime("%d/%m/%Y")))
    return items


def fetch_json_url(url, timeout=6):
    req = urllib.request.Request(url, headers={"User-Agent": "BorcTakipApp/3.5"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8"))


def fetch_weather_tr(city):
    lat, lon = TURKEY_CITIES.get(city, TURKEY_CITIES["Karaman"])
    url = (
        f"https://api.open-meteo.com/v1/forecast?latitude={lat}&longitude={lon}"
        "&current=temperature_2m,weather_code&timezone=Europe/Istanbul"
    )
    data = fetch_json_url(url)
    cur = data.get("current", {})
    temp = cur.get("temperature_2m")
    code = cur.get("weather_code", 0)
    desc = WEATHER_CODES_TR.get(code, "Güncel")
    if temp is None:
        return "Veri yok"
    return f"{temp}°C • {desc}"


def fetch_prayer_times_tr(city):
    today = datetime.date.today()
    date_str = today.strftime("%d-%m-%Y")
    lat, lon = TURKEY_CITIES.get(city, TURKEY_CITIES["Karaman"])
    url = (
        f"https://api.aladhan.com/v1/timings/{date_str}"
        f"?latitude={lat}&longitude={lon}&method=13"
    )
    data = fetch_json_url(url)
    timings = data.get("data", {}).get("timings", {})
    keys = ["Fajr", "Sunrise", "Dhuhr", "Asr", "Maghrib", "Isha"]
    labels = ["İmsak", "Güneş", "Öğle", "İkindi", "Akşam", "Yatsı"]
    result = {}
    for k, lbl in zip(keys, labels):
        raw = (timings.get(k) or "")[:5]
        if raw:
            result[lbl] = raw
    return result


def compute_prayer_status(timings):
    if not timings:
        return "Vakitler yüklenmedi", ""
    now = datetime.datetime.now()
    now_mins = now.hour * 60 + now.minute
    order = ["İmsak", "Güneş", "Öğle", "İkindi", "Akşam", "Yatsı"]
    parsed = []
    for name in order:
        t = timings.get(name)
        if not t or ":" not in t:
            continue
        try:
            h, m = map(int, t.split(":")[:2])
        except ValueError:
            continue
        parsed.append((name, t, h * 60 + m))
    if not parsed:
        return "Vakitler yüklenmedi", ""

    ogle_entry = next((x for x in parsed if x[0] == "Öğle"), None)
    ogle_note = ""
    if ogle_entry:
        diff_ogle = ogle_entry[2] - now_mins
        if 0 < diff_ogle <= 45:
            ogle_note = f"Öğle ({ogle_entry[1]}) yaklaşıyor"
        elif diff_ogle <= 0:
            ogle_note = f"Öğle ({ogle_entry[1]}) geçti"
        else:
            ogle_note = f"Öğle: {ogle_entry[1]}"

    next_prayer = None
    for name, t, mins in parsed:
        if mins > now_mins:
            next_prayer = (name, t, mins - now_mins)
            break

    if next_prayer:
        h_rem, m_rem = divmod(next_prayer[2], 60)
        summary = f"Sıradaki: {next_prayer[0]} {next_prayer[1]} ({h_rem}sa {m_rem}dk)"
    else:
        summary = f"Bugünkü vakitler tamamlandı • Yarın İmsak {parsed[0][1]}"
    return summary, ogle_note


def fetch_league_matches(league_key):
    league_ids = {
        "Süper Lig": "4339",
        "Ziraat Kupası": "4929",
        "CL Ligi": "4480",
        "UEFA Ligi": "4481",
    }
    lid = league_ids.get(league_key, "4339")
    url = f"https://www.thesportsdb.com/api/v1/json/3/eventsnextleague.php?id={lid}"
    try:
        data = fetch_json_url(url, timeout=5)
        events = data.get("events") or []
        if not events:
            return ["Bu hafta kayıtlı maç yok — en yakın fikstür bekleniyor."]
        out = []
        for ev in events[:3]:
            home = ev.get("strHomeTeam", "")
            away = ev.get("strAwayTeam", "")
            dt = ev.get("dateEvent", "")
            tm = (ev.get("strTime") or "")[:5]
            out.append(f"{dt} {tm} • {home} - {away}".strip())
        return out
    except Exception:
        return [f"{league_key}: Fikstür çevrimiçi alınamadı (en yakın maç takvimi kontrol edilecek)."]


def load_store():
    default_store = {
        "city": "Karaman",
        "sections": {
            "Borçlular": {
                "type": "table",
                "pages": {
                    f"Sayfa {i}": [{c: "" for c in COLUMNS} for _ in range(ROWS_PER_PAGE)]
                    for i in range(1, 4)
                },
            }
        },
        "notifications_log": [],
    }
    path = get_data_path()
    if not os.path.exists(path):
        return default_store
    try:
        with open(path, "r", encoding="utf-8") as f:
            raw = json.load(f)
        if isinstance(raw, dict) and "sections" in raw and isinstance(raw["sections"], dict):
            raw.setdefault("city", "Karaman")
            raw.setdefault("notifications_log", [])
            for sec_name, sec_val in list(raw["sections"].items()):
                if isinstance(sec_val, dict) and "type" not in sec_val:
                    raw["sections"][sec_name] = {"type": "table", "pages": sec_val}
            if raw["sections"]:
                return raw
    except Exception:
        try:
            backup_path = os.path.join(get_app_dir(), "veriler_bozuk.json")
            os.replace(path, backup_path)
        except Exception:
            pass
    return default_store


def save_store(store):
    try:
        with open(get_data_path(), "w", encoding="utf-8") as f:
            json.dump(store, f, ensure_ascii=False, indent=4)
    except Exception as exc:
        write_crash_log(f"save_store error: {exc}")


def send_desktop_notification(title, message):
    if _plyer_notification is not None:
        try:
            _plyer_notification.notify(
                title=title,
                message=message,
                app_name="Borçlu Takip",
                timeout=10,
            )
            return True
        except Exception:
            pass
    return False


def check_notifications(interactive_permission=False, parent=None):
    if interactive_permission:
        prompt_notification_permission_if_needed(parent=parent)

    store = load_store()
    sections = store.get("sections", {})
    today = datetime.date.today()
    alerts = []

    for _, sec_obj in sections.items():
        if not isinstance(sec_obj, dict) or sec_obj.get("type", "table") != "table":
            continue
        for _, rows in sec_obj.get("pages", {}).items():
            if not isinstance(rows, list):
                continue
            for row in rows:
                if not isinstance(row, dict):
                    continue
                isim = (row.get("Borçlu Adı Soyadı") or "").strip()
                turu = (row.get("Türü") or "").strip()
                tarih_str = (row.get("Ödeme Tarihi") or "").strip()
                durum = (row.get("Durum") or "").strip().lower()
                if not tarih_str or durum == "ödendi":
                    continue
                due = parse_date_safe(tarih_str)
                if not due:
                    continue
                diff = (due - today).days
                if diff == 0:
                    if turu.lower() == "kiracı":
                        alerts.append(f"{isim} ödemesi bugün")
                    elif turu:
                        alerts.append(f"{turu} - {isim} ödemesi bugün")
                    else:
                        alerts.append(f"{isim} ödemesi bugün")
                elif 0 < diff <= 3:
                    etiket = f"{turu} - " if turu else ""
                    alerts.append(f"{etiket}{isim} ödemesine {diff} gün kaldı")
                elif diff < 0:
                    etiket = f"{turu} - " if turu else ""
                    alerts.append(f"{etiket}{isim} ödemesi {abs(diff)} gün gecikti")

    if alerts:
        now_str = datetime.datetime.now().strftime("%d.%m.%Y %H:%M")
        logs = store.get("notifications_log", [])
        for a in alerts[:5]:
            logs.insert(0, {"time": now_str, "msg": a})
        store["notifications_log"] = logs[:30]
        save_store(store)

        mesaj = "\n".join(alerts[:4])
        if len(alerts) > 4:
            mesaj += f"\n...ve {len(alerts) - 4} kayıt daha."
        ok = send_desktop_notification("Ödeme Hatırlatıcısı", mesaj)
        if not ok and parent is not None:
            messagebox.showwarning("Bildirim", mesaj, parent=parent)
    elif parent is not None:
        messagebox.showinfo("Bildirim Kontrolü", "Bugün veya yakın tarihte hatırlatılacak ödeme bulunamadı.", parent=parent)


class DatePickerDialog(tk.Toplevel):
    def __init__(self, parent, current_value, on_select, on_bulk_insert=None):
        super().__init__(parent)
