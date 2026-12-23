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
import queue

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
        self.title("Tarih Seç")
        self.resizable(False, False)
        self.transient(parent)
        self.on_select = on_select
        self.on_bulk_insert = on_bulk_insert

        self.selected = parse_date_safe(current_value)
        base = self.selected or datetime.date.today()
        self.year = base.year
        self.month = base.month

        nav = ttk.Frame(self, padding=6)
        nav.pack(fill="x")
        ttk.Button(nav, text="◀", width=3, command=lambda: self._shift(-1)).pack(side="left")
        self.title_var = tk.StringVar()
        ttk.Label(nav, textvariable=self.title_var, width=20, anchor="center",
                  font=("Segoe UI", 10, "bold")).pack(side="left", expand=True)
        ttk.Button(nav, text="▶", width=3, command=lambda: self._shift(1)).pack(side="right")

        self.grid_frame = ttk.Frame(self, padding=(6, 0, 6, 6))
        self.grid_frame.pack()

        bottom = ttk.Frame(self, padding=6)
        bottom.pack(fill="x")
        ttk.Button(bottom, text="Bugün", command=self._pick_today).pack(side="left")
        ttk.Button(bottom, text="Temizle", command=self._clear).pack(side="left", padx=4)
        if on_bulk_insert is not None:
            ttk.Button(bottom, text="Yıllık Tekrarla...", command=self._bulk).pack(side="right")

        self._render()

    def _shift(self, delta):
        m = self.month + delta
        self.year += (m - 1) // 12
        self.month = (m - 1) % 12 + 1
        self._render()

    def _render(self):
        for w in self.grid_frame.winfo_children():
            w.destroy()
        self.title_var.set(f"{MONTH_NAMES_TR[self.month]} {self.year}")
        for c, name in enumerate(["Pt", "Sa", "Ça", "Pe", "Cu", "Ct", "Pz"]):
            ttk.Label(self.grid_frame, text=name, width=4, anchor="center").grid(row=0, column=c)
        weeks = calendar.Calendar(firstweekday=0).monthdayscalendar(self.year, self.month)
        for r, week in enumerate(weeks, start=1):
            for c, day in enumerate(week):
                if day == 0:
                    ttk.Label(self.grid_frame, text="", width=4).grid(row=r, column=c)
                    continue
                txt = str(day)
                if self.selected == datetime.date(self.year, self.month, day):
                    txt = f"[{day}]"
                ttk.Button(self.grid_frame, text=txt, width=4,
                           command=lambda d=day: self._choose(d)).grid(row=r, column=c, padx=1, pady=1)

    def _choose(self, day):
        chosen = datetime.date(self.year, self.month, day)
        self.on_select(chosen.strftime("%d/%m/%Y"))
        self.destroy()

    def _pick_today(self):
        self.on_select(datetime.date.today().strftime("%d/%m/%Y"))
        self.destroy()

    def _clear(self):
        self.on_select("")
        self.destroy()

    def _bulk(self):
        from tkinter import simpledialog
        base = self.selected or datetime.date.today()
        day = simpledialog.askinteger("Yıllık Tekrarla", "Ayın kaçıncı günü? (1-31)",
                                      parent=self, minvalue=1, maxvalue=31, initialvalue=base.day)
        if day is None:
            return
        y1 = simpledialog.askinteger("Yıllık Tekrarla", "Başlangıç yılı:",
                                     parent=self, initialvalue=base.year)
        if y1 is None:
            return
        y2 = simpledialog.askinteger("Yıllık Tekrarla", "Bitiş yılı:",
                                     parent=self, initialvalue=base.year + 1)
        if y2 is None:
            return
        if y2 - y1 > 30:
            messagebox.showwarning("Yıllık Tekrarla", "En fazla 30 yıllık aralık eklenebilir.", parent=self)
            return
        self.on_bulk_insert(build_year_range_schedule(day, y1, y2))
        self.destroy()


WIDTHS = [26, 16, 13, 13, 13, 13, 34]
DURUM_VALUES = ["", "Ödenmedi", "Ödendi"]


class BorcTakipApp:
    def __init__(self, root):
        self.root = root
        root.title("Borçlu Takip")
        root.geometry("1220x780")
        root.minsize(980, 560)

        self.store = load_store()
        tables = [n for n, s in self.store["sections"].items()
                  if isinstance(s, dict) and s.get("type", "table") == "table"]
        if not tables:
            self.store["sections"]["Borçlular"] = {
                "type": "table",
                "pages": {f"Sayfa {i}": [{c: "" for c in COLUMNS} for _ in range(ROWS_PER_PAGE)]
                          for i in range(1, 4)},
            }
            tables = ["Borçlular"]
        self.section_name = tables[0]
        self.page_index = 0
        self.cells = []
        self.timings = {}
        self.queue = queue.Queue()

        self._build_ui()
        self._show_page()
        self._refresh_log()
        self._load_info_async()
        self._poll_queue()
        self._tick_prayer()
        self._periodic_weather()
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        root.after(800, self._startup_notifications)

    # ---------- veri yardımcıları ----------
    def _section(self):
        sec = self.store["sections"][self.section_name]
        sec.setdefault("pages", {})
        if not sec["pages"]:
            sec["pages"]["Sayfa 1"] = [{c: "" for c in COLUMNS} for _ in range(ROWS_PER_PAGE)]
        return sec

    def _page_names(self):
        def key(name):
            try:
                return int(name.split()[-1])
            except ValueError:
                return 10 ** 9
        return sorted(self._section()["pages"].keys(), key=key)

    def _current_page_name(self):
        names = self._page_names()
        self.page_index = max(0, min(self.page_index, len(names) - 1))
        return names[self.page_index]

    def _sync_from_disk(self):
        self.store = load_store()
        self._refresh_log()

    # ---------- arayüz ----------
    def _build_ui(self):
        try:
            ttk.Style().theme_use("clam")
        except tk.TclError:
            pass

        top = ttk.Frame(self.root, padding=(8, 6))
        top.pack(fill="x")
        ttk.Label(top, text="Şehir:").pack(side="left")
        self.city_var = tk.StringVar(value=self.store.get("city", "Karaman"))
        city_box = ttk.Combobox(top, textvariable=self.city_var, values=list(TURKEY_CITIES.keys()),
                                state="readonly", width=14)
        city_box.pack(side="left", padx=(4, 14))
        city_box.bind("<<ComboboxSelected>>", lambda e: self._on_city_change())
        self.weather_var = tk.StringVar(value="Hava durumu yükleniyor...")
        self.prayer_var = tk.StringVar(value="Namaz vakitleri yükleniyor...")
        ttk.Label(top, textvariable=self.weather_var).pack(side="left", padx=6)
        ttk.Label(top, textvariable=self.prayer_var).pack(side="left", padx=6)

        bar = ttk.Frame(self.root, padding=(8, 0))
        bar.pack(fill="x")
        ttk.Button(bar, text="◀ Önceki", command=lambda: self._change_page(-1)).pack(side="left")
        self.page_var = tk.StringVar()
        ttk.Label(bar, textvariable=self.page_var, width=26, anchor="center").pack(side="left", padx=6)
        ttk.Button(bar, text="Sonraki ▶", command=lambda: self._change_page(1)).pack(side="left")
        ttk.Button(bar, text="Yeni Sayfa", command=self._add_page).pack(side="left", padx=(12, 0))
        ttk.Button(bar, text="Kaydet", command=self._save_all).pack(side="right")
        ttk.Button(bar, text="CSV Dışa Aktar", command=self._export_csv).pack(side="right", padx=6)
        ttk.Button(bar, text="Bildirimleri Kontrol Et", command=self._check_now).pack(side="right", padx=6)

        footer = ttk.Frame(self.root, padding=(8, 6))
        footer.pack(side="bottom", fill="x")
        self.status_var = tk.StringVar(value="Hazır")
        self.total_var = tk.StringVar()
        ttk.Label(footer, textvariable=self.status_var).pack(side="left")
        ttk.Label(footer, textvariable=self.total_var, font=("Segoe UI", 10, "bold")).pack(side="right")

        log_frame = ttk.LabelFrame(self.root, text="Son Bildirimler", padding=4)
        log_frame.pack(side="bottom", fill="x", padx=8, pady=(0, 4))
        self.log_list = tk.Listbox(log_frame, height=4)
        self.log_list.pack(fill="x")

        self.grid_frame = ttk.Frame(self.root, padding=8)
        self.grid_frame.pack(fill="both", expand=True)
        self._build_grid()

    def _build_grid(self):
        for c, col in enumerate(COLUMNS):
            ttk.Label(self.grid_frame, text=col, font=("Segoe UI", 9, "bold")).grid(
                row=0, column=c, padx=2, pady=2, sticky="we")
        for r in range(ROWS_PER_PAGE):
            row_vars = {}
            for c, col in enumerate(COLUMNS):
                var = tk.StringVar()
                row_vars[col] = var
                if col == "Durum":
                    widget = ttk.Combobox(self.grid_frame, textvariable=var, values=DURUM_VALUES,
                                          state="readonly", width=WIDTHS[c])
                else:
                    widget = ttk.Entry(self.grid_frame, textvariable=var, width=WIDTHS[c])
                widget.grid(row=r + 1, column=c, padx=1, pady=1, sticky="we")
                if col == "Ödeme Tarihi":
                    widget.bind("<Double-Button-1>",
                                lambda e, v=var, idx=r: self._open_date_picker(v, idx))
            self.cells.append(row_vars)
        for c, w in enumerate(WIDTHS):
            self.grid_frame.columnconfigure(c, weight=1 if c in (0, 6) else 0)

    def _show_page(self):
        name = self._current_page_name()
        rows = self._section()["pages"][name]
        for r in range(ROWS_PER_PAGE):
            data = rows[r] if r < len(rows) else {}
            for col in COLUMNS:
                self.cells[r][col].set(str(data.get(col, "")))
        names = self._page_names()
        self.page_var.set(f"{name}   ({self.page_index + 1} / {len(names)})")
        self._update_totals()

    def _save_current_page(self):
        name = self._current_page_name()
        pages = self._section()["pages"]
        rows = pages[name]
        new_rows = [{col: self.cells[r][col].get().strip() for col in COLUMNS}
                    for r in range(ROWS_PER_PAGE)]
        pages[name] = new_rows + rows[ROWS_PER_PAGE:]
        self._update_totals()

    def _save_all(self):
        self._save_current_page()
        self.store["city"] = self.city_var.get()
        save_store(self.store)
        self.status_var.set(f"Kaydedildi: {datetime.datetime.now():%H:%M:%S}")

    def _update_totals(self):
        total = 0.0
        for name in self._page_names():
            for row in self._section()["pages"][name]:
                if (row.get("Durum") or "").strip().lower() == "ödendi":
                    continue
                total += parse_amount_safe(row.get("Tutar (TL)"))
        self.total_var.set(f"Toplam açık tutar: {format_tl(total)}")

    def _change_page(self, delta):
        self._save_current_page()
        names = self._page_names()
        new_index = self.page_index + delta
        if 0 <= new_index < len(names):
            self.page_index = new_index
            self._show_page()

    def _add_page(self):
        self._save_current_page()
        pages = self._section()["pages"]
        n = len(pages) + 1
        while f"Sayfa {n}" in pages:
            n += 1
        pages[f"Sayfa {n}"] = [{c: "" for c in COLUMNS} for _ in range(ROWS_PER_PAGE)]
        self.page_index = len(self._page_names()) - 1
        self._show_page()

    def _open_date_picker(self, var, row_index):
        self._picker_row = row_index
        DatePickerDialog(self.root, var.get(), on_select=var.set,
                         on_bulk_insert=self._bulk_from_picker)

    def _bulk_from_picker(self, items):
        template = {col: self.cells[self._picker_row][col].get().strip() for col in COLUMNS}
        self._save_current_page()
        pages = self._section()["pages"]

        def free_slots():
            out = []
            for name in self._page_names():
                for i, row in enumerate(pages[name]):
                    if not any(str(row.get(c, "")).strip() for c in COLUMNS):
                        out.append((name, i))
            return out

        slots = free_slots()
        first_page = None
        for label, date_str in items:
            if not slots:
                n = len(pages) + 1
                while f"Sayfa {n}" in pages:
                    n += 1
                name = f"Sayfa {n}"
                pages[name] = [{c: "" for c in COLUMNS} for _ in range(ROWS_PER_PAGE)]
                slots = [(name, i) for i in range(ROWS_PER_PAGE)]
            page_name, idx = slots.pop(0)
            row = {c: "" for c in COLUMNS}
            for k in ("Borçlu Adı Soyadı", "Telefon", "Tutar (TL)", "Türü"):
                row[k] = template.get(k, "")
            row["Ödeme Tarihi"] = date_str
            row["Durum"] = "Ödenmedi"
            row["Notlar"] = label
            pages[page_name][idx] = row
            if first_page is None:
                first_page = page_name
        if first_page is not None:
            self.page_index = self._page_names().index(first_page)
        save_store(self.store)
        self._show_page()
        self.status_var.set(f"{len(items)} ödeme tarihi eklendi.")

    def _on_city_change(self):
        self.store["city"] = self.city_var.get()
        save_store(self.store)
        self._load_info_async()

    def _refresh_log(self):
        self.log_list.delete(0, tk.END)
        for entry in self.store.get("notifications_log", [])[:10]:
            self.log_list.insert(tk.END, f"{entry.get('time', '')}   {entry.get('msg', '')}")

    # ---------- arka plan işleri ----------
    def _load_info_async(self):
        city = self.city_var.get()
        self.weather_var.set("Hava durumu yükleniyor...")
        self.prayer_var.set("Namaz vakitleri yükleniyor...")

        def worker():
            try:
                weather = fetch_weather_tr(city)
            except Exception:
                weather = "Hava durumu alınamadı"
            try:
                timings = fetch_prayer_times_tr(city)
            except Exception:
                timings = {}
            self.queue.put(("info", city, weather, timings))

        threading.Thread(target=worker, daemon=True).start()

    def _poll_queue(self):
        try:
            while True:
                kind, city, weather, timings = self.queue.get_nowait()
                if kind == "info" and city == self.city_var.get():
                    self.weather_var.set(f"{city}: {weather}")
                    self.timings = timings
                    self._update_prayer()
        except queue.Empty:
            pass
        self.root.after(200, self._poll_queue)

    def _update_prayer(self):
        summary, note = compute_prayer_status(self.timings)
        self.prayer_var.set(summary + (f"   |   {note}" if note else ""))

    def _tick_prayer(self):
        self._update_prayer()
        self.root.after(60_000, self._tick_prayer)

    def _periodic_weather(self):
        self._load_info_async()
        self.root.after(30 * 60_000, self._periodic_weather)

    def _startup_notifications(self):
        try:
            prompt_notification_permission_if_needed(parent=self.root)
            check_notifications(interactive_permission=False, parent=None)
            self._sync_from_disk()
        except Exception:
            write_crash_log(traceback.format_exc())

    def _check_now(self):
        self._save_current_page()
        save_store(self.store)
        check_notifications(interactive_permission=True, parent=self.root)
        self._sync_from_disk()
        self._show_page()

    def _export_csv(self):
        self._save_current_page()
        path = filedialog.asksaveasfilename(parent=self.root, defaultextension=".csv",
                                            filetypes=[("CSV dosyası", "*.csv")],
                                            initialfile="borclar.csv")
        if not path:
            return
        try:
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f, delimiter=";")
                writer.writerow(["Sayfa"] + COLUMNS)
                for name in self._page_names():
                    for row in self._section()["pages"][name]:
                        if any(str(row.get(c, "")).strip() for c in COLUMNS):
                            writer.writerow([name] + [row.get(c, "") for c in COLUMNS])
            messagebox.showinfo("Dışa Aktar", f"Dosya kaydedildi:\n{path}", parent=self.root)
        except OSError as exc:
            messagebox.showerror("Hata", f"Dosya yazılamadı:\n{exc}", parent=self.root)

    def on_close(self):
        try:
            self._save_all()
        except Exception:
            write_crash_log(traceback.format_exc())
        self.root.destroy()


def handle_tk_exception(exc_type, exc_value, exc_tb):
    text = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
    write_crash_log(text)
    try:
        messagebox.showerror("Beklenmeyen Hata",
                             f"Bir hata oluştu. Ayrıntılar '{LOG_FILE}' dosyasına yazıldı.\n\n{exc_value}")
    except Exception:
        pass


def main():
    root = tk.Tk()
    root.report_callback_exception = handle_tk_exception
    BorcTakipApp(root)
    root.mainloop()


if __name__ == "__main__":
    try:
        main()
    except Exception:
        write_crash_log(traceback.format_exc())
        raise
