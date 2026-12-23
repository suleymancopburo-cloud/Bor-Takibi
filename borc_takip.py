import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog
import json
import os
import sys
import datetime
import calendar
import csv
import subprocess
import threading
import traceback
import urllib.request
import queue
import webbrowser

try:
    from plyer import notification as _plyer_notification
except Exception:
    _plyer_notification = None

APP_TITLE = "Borçlu Takip"
DATA_FILE = "veriler.json"
LOG_FILE = "hata_log.txt"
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
WIDTHS = [26, 16, 13, 13, 13, 13, 30]
DURUM_VALUES = ["Ödenmedi", "Ödendi"]
WHATSAPP_NUMBER = "905000000000"  # Kendi numaranızı 90 ile, boşluksuz yazın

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

C = {
    "bg": "#F4F5FA",
    "card": "#FFFFFF",
    "text": "#1F2A3D",
    "muted": "#8A94A6",
    "purple": "#7C3AED",
    "purple_soft": "#F1ECFF",
    "orange": "#FF9A24",
    "blue": "#0B8CFF",
    "pink": "#F0456B",
    "red": "#E5484D",
    "line": "#E6E8F0",
    "head": "#FAFBFD",
}
FONT = "Segoe UI"


# ---------------- yardımcı fonksiyonlar ----------------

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


def build_schedule_until(day_of_month, start_ref, end_year, end_month):
    """start_ref'ten (dahil) itibaren, her ayın belirtilen gününde, end_year/end_month'a (dahil) kadar tarihler üretir."""
    end_last = calendar.monthrange(end_year, end_month)[1]
    end_date = datetime.date(end_year, end_month, end_last)
    items = []
    y, m = start_ref.year, start_ref.month
    while True:
        last = calendar.monthrange(y, m)[1]
        d = datetime.date(y, m, min(day_of_month, last))
        if d > end_date:
            break
        if d >= start_ref:
            items.append((f"{d.year} {MONTH_NAMES_TR[m]} {d.day}", d.strftime("%d/%m/%Y")))
        m += 1
        if m > 12:
            m = 1
            y += 1
    return items


def fetch_json_url(url, timeout=6):
    req = urllib.request.Request(url, headers={"User-Agent": "BorcTakipApp/4.0"})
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


def default_rows():
    return [{c: "" for c in COLUMNS} for _ in range(ROWS_PER_PAGE)]


def load_store():
    default_store = {
        "city": "Karaman",
        "sections": {
            "Borçlular": {
                "type": "table",
                "pages": {f"Sayfa {i}": default_rows() for i in range(1, 4)},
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
            os.replace(path, os.path.join(get_app_dir(), "veriler_bozuk.json"))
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
            _plyer_notification.notify(title=title, message=message,
                                       app_name=APP_TITLE, timeout=10)
            return True
        except Exception:
            pass
    return False


def collect_alerts(store, today=None):
    """Ödeme tarihi bugün, 3 gün içinde veya gecikmiş olan kayıtların mesajlarını döndürür.
    Mesaj biçimi: '<İsim Soyisim> <Türü> ödemesi bugün'"""
    today = today or datetime.date.today()
    alerts = []
    for sec_obj in store.get("sections", {}).values():
        if not isinstance(sec_obj, dict) or sec_obj.get("type", "table") != "table":
            continue
        for rows in sec_obj.get("pages", {}).values():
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
                ad = " ".join(x for x in (isim, turu) if x) or "İsimsiz kayıt"
                if diff == 0:
                    alerts.append(f"{ad} ödemesi bugün")
                elif 0 < diff <= 3:
                    alerts.append(f"{ad} ödemesine {diff} gün kaldı")
                elif diff < 0:
                    alerts.append(f"{ad} ödemesi {abs(diff)} gün gecikti")
    return alerts


def check_notifications(parent=None):
    store = load_store()
    alerts = collect_alerts(store)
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
        messagebox.showinfo("Bildirim Kontrolü",
                            "Bugün veya yakın tarihte hatırlatılacak ödeme bulunamadı.",
                            parent=parent)
    return alerts


# ---------------- arayüz bileşenleri ----------------

class ScrollFrame(tk.Frame):
    def __init__(self, parent, bg):
        super().__init__(parent, bg=bg)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0)
        sb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = tk.Frame(self.canvas, bg=bg)
        self.inner.bind("<Configure>",
                        lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(win, width=e.width))
        self.canvas.configure(yscrollcommand=sb.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.canvas.bind("<Enter>", lambda e: self.canvas.bind_all("<MouseWheel>", self._wheel))
        self.canvas.bind("<Leave>", lambda e: self.canvas.unbind_all("<MouseWheel>"))

    def _wheel(self, event):
        self.canvas.yview_scroll(int(-event.delta / 120), "units")


class DatePickerDialog(tk.Toplevel):
    """1) Takvimden tek tarih seçimi  2) Her ayın belirli günü + bitiş ayı/yılı"""

    def __init__(self, parent, current_value, on_select, on_bulk_insert):
        super().__init__(parent)
        self.title("Ödeme Tarihi")
        self.configure(bg=C["card"])
        self.resizable(False, False)
        self.transient(parent)
        self.on_select = on_select
        self.on_bulk_insert = on_bulk_insert

        self.selected = parse_date_safe(current_value)
        base = self.selected or datetime.date.today()
        self.year, self.month = base.year, base.month

        self.mode = tk.IntVar(value=1)
        modes = tk.Frame(self, bg=C["card"])
        modes.pack(fill="x", padx=16, pady=(14, 6))
        for val, text in ((1, "1. Tarih seç"), (2, "2. Her ayın belirli günü")):
            tk.Radiobutton(modes, text=text, variable=self.mode, value=val, command=self._switch,
                           bg=C["card"], activebackground=C["card"], fg=C["text"],
                           selectcolor=C["purple_soft"], font=(FONT, 10, "bold")).pack(side="left", padx=(0, 18))

        self.cal_frame = tk.Frame(self, bg=C["card"])
        self.rec_frame = tk.Frame(self, bg=C["card"])
        self._build_calendar(self.cal_frame)
        self._build_recurring(self.rec_frame, base)
        self._switch()

    def _switch(self):
        if self.mode.get() == 1:
            self.rec_frame.pack_forget()
            self.cal_frame.pack(fill="both", padx=16, pady=(4, 14))
        else:
            self.cal_frame.pack_forget()
            self.rec_frame.pack(fill="both", padx=16, pady=(4, 14))

    # --- seçenek 1: takvim ---
    def _build_calendar(self, parent):
        nav = tk.Frame(parent, bg=C["card"])
        nav.pack(fill="x", pady=(0, 6))
        tk.Button(nav, text="◀", command=lambda: self._shift(-1), relief="flat", bg=C["purple_soft"],
                  fg=C["purple"], bd=0, width=3, cursor="hand2").pack(side="left")
        self.title_var = tk.StringVar()
        tk.Label(nav, textvariable=self.title_var, bg=C["card"], fg=C["text"],
                 font=(FONT, 11, "bold"), width=20).pack(side="left", expand=True)
        tk.Button(nav, text="▶", command=lambda: self._shift(1), relief="flat", bg=C["purple_soft"],
                  fg=C["purple"], bd=0, width=3, cursor="hand2").pack(side="right")
        self.grid_frame = tk.Frame(parent, bg=C["card"])
        self.grid_frame.pack()
        bottom = tk.Frame(parent, bg=C["card"])
        bottom.pack(fill="x", pady=(8, 0))
        tk.Button(bottom, text="Bugün", command=self._pick_today, relief="flat", bg=C["card"],
                  fg=C["text"], highlightthickness=1, highlightbackground=C["line"], bd=0,
                  cursor="hand2", padx=10).pack(side="left")
        tk.Button(bottom, text="Temizle", command=self._clear, relief="flat", bg=C["card"],
                  fg=C["red"], highlightthickness=1, highlightbackground=C["line"], bd=0,
                  cursor="hand2", padx=10).pack(side="left", padx=6)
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
            tk.Label(self.grid_frame, text=name, bg=C["card"], fg=C["muted"],
                     font=(FONT, 9, "bold"), width=4).grid(row=0, column=c, pady=2)
        weeks = calendar.Calendar(firstweekday=0).monthdayscalendar(self.year, self.month)
        for r, week in enumerate(weeks, start=1):
            for c, day in enumerate(week):
                if day == 0:
                    tk.Label(self.grid_frame, text="", bg=C["card"], width=4).grid(row=r, column=c)
                    continue
                is_sel = self.selected == datetime.date(self.year, self.month, day)
                tk.Button(self.grid_frame, text=str(day), width=4, relief="flat", bd=0,
                          bg=C["purple"] if is_sel else C["purple_soft"],
                          fg="white" if is_sel else C["text"], cursor="hand2",
                          command=lambda d=day: self._choose(d)).grid(row=r, column=c, padx=2, pady=2)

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

    # --- seçenek 2: her ayın günü + bitiş ---
    def _build_recurring(self, parent, base):
        lbl = dict(bg=C["card"], fg=C["text"], font=(FONT, 10))
        tk.Label(parent, text="Ayın kaçında ödeme yapılacak?", **lbl).grid(row=0, column=0, sticky="w", pady=6)
        self.day_var = tk.StringVar(value=str(base.day))
        tk.Spinbox(parent, from_=1, to=31, textvariable=self.day_var, width=6,
                   font=(FONT, 10)).grid(row=0, column=1, sticky="w", padx=8)

        end_m = (base.month - 1 + 12) % 12 + 1
        end_y = base.year + (base.month - 1 + 12) // 12
        tk.Label(parent, text="Hangi aya kadar?", **lbl).grid(row=1, column=0, sticky="w", pady=6)
        self.end_month_var = tk.StringVar(value=MONTH_NAMES_TR[end_m])
        ttk.Combobox(parent, values=MONTH_NAMES_TR[1:], textvariable=self.end_month_var,
                     state="readonly", width=10).grid(row=1, column=1, sticky="w", padx=8)

        tk.Label(parent, text="Hangi yıla kadar?", **lbl).grid(row=2, column=0, sticky="w", pady=6)
        self.end_year_var = tk.StringVar(value=str(end_y))
        tk.Spinbox(parent, from_=base.year - 1, to=base.year + 30, textvariable=self.end_year_var,
                   width=6, font=(FONT, 10)).grid(row=2, column=1, sticky="w", padx=8)

        tk.Label(parent,
                 text="Başlangıç: bugün veya seçili tarihten sonraki ilk uygun ay.\n"
                      "Örnek: 15 seçilip 2027 Mayıs seçilirse, 15 Ocak 2027'den 15 Mayıs 2027'ye kadar\n"
                      "her ayın 15'i için ayrı ödeme kaydı oluşturulur.",
                 bg=C["card"], fg=C["muted"], font=(FONT, 9), justify="left").grid(
            row=3, column=0, columnspan=2, sticky="w", pady=(6, 10))
        tk.Button(parent, text="Ödemeleri Oluştur ve Ekle", command=self._create_recurring,
                  bg=C["purple"], fg="white", activebackground=C["purple"], activeforeground="white",
                  relief="flat", bd=0, font=(FONT, 10, "bold"), cursor="hand2", padx=14, pady=6).grid(
            row=4, column=0, columnspan=2, sticky="we")

    def _create_recurring(self):
        try:
            day = int(self.day_var.get())
            end_year = int(self.end_year_var.get())
        except ValueError:
            messagebox.showwarning("Uyarı", "Gün ve yıl sayı olmalıdır.", parent=self)
            return
        if not 1 <= day <= 31:
            messagebox.showwarning("Uyarı", "Gün 1 ile 31 arasında olmalıdır.", parent=self)
            return
        name = self.end_month_var.get()
        if name not in MONTH_NAMES_TR[1:]:
            messagebox.showwarning("Uyarı", "Bitiş ayı seçiniz.", parent=self)
            return
        end_month = MONTH_NAMES_TR.index(name)
        start_ref = self.selected or datetime.date.today()
        items = build_schedule_until(day, start_ref, end_year, end_month)
        if not items:
            messagebox.showwarning("Uyarı",
                                   "Seçilen aralıkta ödeme oluşturulamadı.\nBitiş tarihi başlangıçtan önce olabilir.",
                                   parent=self)
            return
        if len(items) > 240:
            messagebox.showwarning("Uyarı", "En fazla 240 ödeme tarihi eklenebilir.", parent=self)
            return
        if not messagebox.askyesno(
                "Onay",
                f"{len(items)} ödeme tarihi eklenecek.\nİlk: {items[0][1]}\nSon: {items[-1][1]}\n\nDevam edilsin mi?",
                parent=self):
            return
        self.on_bulk_insert(items)
        self.destroy()


# ---------------- ana uygulama ----------------

class BorcTakipApp:
    def __init__(self, root):
        self.root = root
        root.title(APP_TITLE)
        root.geometry("1280x800")
        root.minsize(1100, 680)
        root.configure(bg=C["bg"])
        try:
            ttk.Style().theme_use("clam")
        except tk.TclError:
            pass

        self.store = load_store()
        self._ensure_table_section()
        self.current_section = self.table_names()[0]
        self.city_var = tk.StringVar(value=self.store.get("city", "Karaman"))
        self.weather_var = tk.StringVar(value="Hava durumu yükleniyor...")
        self.prayer_var = tk.StringVar(value="Namaz vakitleri yükleniyor...")
        self.page_var = tk.StringVar()
        self.total_var = tk.StringVar()
        self.status_var = tk.StringVar()
        self.timings = {}
        self.queue = queue.Queue()
        self.view = "panel"
        self.page_index = 0
        self.cells = []
        self.nav = {}
        self.sections_expanded = True

        self.sidebar = tk.Frame(root, bg=C["card"], width=240)
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)
        self.main = tk.Frame(root, bg=C["bg"])
        self.main.pack(side="left", fill="both", expand=True)

        self._build_sidebar()
        self._build_topbar()
        self.body = tk.Frame(self.main, bg=C["bg"])
        self.body.pack(fill="both", expand=True)
        self.content = self.body

        root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.show_panel()
        self._load_info_async()
        self._poll_queue()
        self._tick_prayer()
        self._periodic_weather()
        root.after(800, self._startup_notifications)

    # ----- veri erişimi -----
    def _ensure_table_section(self):
        if not self.table_names():
            self.store["sections"]["Borçlular"] = {
                "type": "table",
                "pages": {f"Sayfa {i}": default_rows() for i in range(1, 4)},
            }

    def table_names(self):
        return [n for n, s in self.store["sections"].items()
                if isinstance(s, dict) and s.get("type", "table") == "table"]

    def _section(self, name=None):
        sec = self.store["sections"][name or self.current_section]
        sec.setdefault("pages", {})
        if not sec["pages"]:
            sec["pages"]["Sayfa 1"] = default_rows()
        return sec

    def _page_names(self, name=None):
        def key(n):
            try:
                return int(n.split()[-1])
            except ValueError:
                return 10 ** 9
        return sorted(self._section(name)["pages"].keys(), key=key)

    def _current_page_name(self):
        names = self._page_names()
        self.page_index = max(0, min(self.page_index, len(names) - 1))
        return names[self.page_index]

    def _stats(self):
        people = unpaid = 0
        total = 0.0
        for sec in self.table_names():
            for name in self._page_names(sec):
                for row in self._section(sec)["pages"][name]:
                    if not any(str(row.get(c, "")).strip() for c in COLUMNS):
                        continue
                    if (row.get("Borçlu Adı Soyadı") or "").strip():
                        people += 1
                    if (row.get("Durum") or "").strip().lower() != "ödendi":
                        unpaid += 1
                        total += parse_amount_safe(row.get("Tutar (TL)"))
        return people, unpaid, total

    # ----- ortak arayüz yardımcıları -----
    def _btn(self, parent, text, cmd, style="outline"):
        if style == "primary":
            bg, fg, hl = C["purple"], "white", C["purple"]
        elif style == "danger":
            bg, fg, hl = C["red"], "white", C["red"]
        else:
            bg, fg, hl = C["card"], C["text"], C["line"]
        return tk.Button(parent, text=text, command=cmd, bg=bg, fg=fg, activebackground=bg,
                         activeforeground=fg, relief="flat", bd=0, highlightthickness=1,
                         highlightbackground=hl, highlightcolor=hl, font=(FONT, 9, "bold"),
                         cursor="hand2", padx=12, pady=5)

    def _clear_content(self, scroll=False):
        for w in self.body.winfo_children():
            w.destroy()
        if scroll:
            sf = ScrollFrame(self.body, C["bg"])
            sf.pack(fill="both", expand=True)
            holder = sf.inner
        else:
            holder = self.body
        self.content = tk.Frame(holder, bg=C["bg"])
        self.content.pack(fill="both", expand=True, padx=28, pady=(4, 16))

    def _header(self, title, actions=(), subtitle=None):
        row = tk.Frame(self.content, bg=C["bg"])
        row.pack(fill="x", pady=(8, 6))
        left = tk.Frame(row, bg=C["bg"])
        left.pack(side="left")
        tk.Label(left, text=title, bg=C["bg"], fg=C["text"], font=(FONT, 20, "bold")).pack(anchor="w")
        if subtitle:
            tk.Label(left, text=subtitle, bg=C["bg"], fg=C["muted"], font=(FONT, 10)).pack(anchor="w")
        for text, cmd, style in reversed(list(actions)):
            self._btn(row, text, cmd, style).pack(side="right", padx=(8, 0))

    def _section_title(self, text, link_text=None, link_cmd=None):
        row = tk.Frame(self.content, bg=C["bg"])
        row.pack(fill="x", pady=(16, 6))
        tk.Label(row, text=text, bg=C["bg"], fg=C["text"], font=(FONT, 15, "bold")).pack(side="left")
        if link_text:
            lk = tk.Label(row, text=f"{link_text}  ›", bg=C["bg"], fg=C["purple"],
                          font=(FONT, 9, "bold"), cursor="hand2")
            lk.pack(side="right")
            lk.bind("<Button-1>", lambda e: link_cmd())

    # ----- sol menü -----
    def _caption(self, text, top=20):
        tk.Label(self.sidebar, text=text, bg=C["card"], fg=C["muted"], font=(FONT, 8, "bold"),
                 anchor="w").pack(fill="x", padx=24, pady=(top, 6))

    def _nav_item(self, key, text, command, parent=None, indent=False, arrow=None):
        parent = parent or self.sidebar
        frame = tk.Frame(parent, bg=C["card"], cursor="hand2")
        frame.pack(fill="x", padx=12, pady=2)
        lbl = tk.Label(frame, text=text, bg=C["card"], fg=C["text"], font=(FONT, 10),
                       anchor="w", cursor="hand2")
        lbl.pack(side="left", fill="x", expand=True, padx=(28 if indent else 12, 0), pady=8)
        parts = [frame, lbl]
        if arrow is not None:
            arr = tk.Label(frame, text=arrow, bg=C["card"], fg=C["muted"], font=(FONT, 10), cursor="hand2")
            arr.pack(side="right", padx=12)
            parts.append(arr)
        for w in parts:
            w.bind("<Button-1>", lambda e: command())
        self.nav[key] = parts
        return parts

    def _set_nav(self, key):
        for k, parts in self.nav.items():
            if k == "sections_toggle":
                continue
            active = (k == key)
            bg = C["purple_soft"] if active else C["card"]
            fg = C["purple"] if active else C["text"]
            for w in parts:
                w.configure(bg=bg)
                if isinstance(w, tk.Label) and w.cget("text") not in ("›", "▸", "▾"):
                    w.configure(fg=fg)

    def _build_sidebar(self):
        logo = tk.Frame(self.sidebar, bg=C["card"])
        logo.pack(fill="x", padx=24, pady=(26, 10))
        tk.Label(logo, text="BORÇ TAKİP", bg=C["card"], fg=C["purple"], font=(FONT, 16, "bold")).pack(anchor="w")
        tk.Label(logo, text="Site ödeme yönetimi", bg=C["card"], fg=C["muted"], font=(FONT, 8)).pack(anchor="w")
        self._caption("ANA MENÜ", top=18)
        self._nav_item("panel", "Panelim", self.nav_panel)
        self._nav_item("sections_toggle", "Site Sakinleri", self._toggle_sections,
                       arrow="▾" if self.sections_expanded else "▸")
        self.sections_box = tk.Frame(self.sidebar, bg=C["card"])
        self.sections_box.pack(fill="x")
        self._build_sections_list()
        self._nav_item("notifications", "Bildirimler", self.nav_notifications)
        self._caption("DESTEK", top=24)
        self._nav_item("whatsapp", "WhatsApp Destek", self.open_whatsapp)

    def _build_sections_list(self):
        for w in self.sections_box.winfo_children():
            w.destroy()
        self.nav = {k: v for k, v in self.nav.items()
                    if not k.startswith("sec:") and k != "add_section"}
        if self.sections_expanded:
            for name in self.table_names():
                self._nav_item(f"sec:{name}", name, lambda n=name: self.nav_section(n),
                               parent=self.sections_box, indent=True)
            self._nav_item("add_section", "+ Bölüm Ekle", self.nav_add_section,
                           parent=self.sections_box, indent=True)
        self._set_nav(self._view_key())

    def _toggle_sections(self):
        self.sections_expanded = not self.sections_expanded
        arrow_parts = self.nav.get("sections_toggle")
        if arrow_parts:
            arrow_parts[-1].configure(text="▾" if self.sections_expanded else "▸")
        self._build_sections_list()

    def _view_key(self):
        if self.view == "section":
            return f"sec:{self.current_section}"
        return self.view

    def open_whatsapp(self):
        webbrowser.open(f"https://wa.me/{WHATSAPP_NUMBER}")

    # ----- üst çubuk -----
    def _build_topbar(self):
        bar = tk.Frame(self.main, bg=C["bg"])
        bar.pack(fill="x", padx=28, pady=(18, 4))
        tk.Label(bar, text="Şehir:", bg=C["bg"], fg=C["muted"], font=(FONT, 10)).pack(side="left")
        city = ttk.Combobox(bar, textvariable=self.city_var, values=list(TURKEY_CITIES.keys()),
                            state="readonly", width=14)
        city.pack(side="left", padx=6)
        city.bind("<<ComboboxSelected>>", lambda e: self._on_city_change())

        self.avatar = tk.Canvas(bar, width=38, height=38, bg=C["bg"], highlightthickness=0)
        self.avatar.create_oval(2, 2, 36, 36, fill=C["purple"], outline="")
        self.avatar.create_text(19, 19, text="B", fill="white", font=(FONT, 11, "bold"))
        self.avatar.pack(side="right")

        self.bell_btn = tk.Button(bar, text="", command=self.nav_notifications, bg=C["card"],
                                  fg=C["text"], relief="flat", bd=0, font=(FONT, 10, "bold"),
                                  cursor="hand2", padx=14, pady=6, highlightthickness=1,
                                  highlightbackground=C["line"])
        self.bell_btn.pack(side="right", padx=12)
        self._update_bell()

    def _update_bell(self):
        n = len(collect_alerts(self.store))
        self.bell_btn.configure(text=f"Bildirimler ({n})")

    # ----- görünümler: dışarıdan çağrılanlar (önce mevcut değişiklikleri kaydeder) -----
    def nav_panel(self):
        self._leave_view()
        self.show_panel()

    def nav_notifications(self):
        self._leave_view()
        self.show_notifications()

    def nav_section(self, name):
        self._leave_view()
        self.current_section = name
        self.page_index = 0
        self.show_section()

    def nav_add_page(self):
        self._leave_view()
        pages = self._section()["pages"]
        n = len(pages) + 1
        while f"Sayfa {n}" in pages:
            n += 1
        pages[f"Sayfa {n}"] = default_rows()
        self.page_index = len(self._page_names()) - 1
        self.show_section()

    def nav_add_section(self):
        self._leave_view()
        name = simpledialog.askstring("Yeni Bölüm", "Bölüm adı (örn. A Blok, Kiracılar):", parent=self.root)
        name = (name or "").strip()
        if not name:
            self._refresh_view()
            return
        if name in self.store["sections"]:
            messagebox.showwarning("Uyarı", "Bu isimde bir bölüm zaten var.", parent=self.root)
            self._refresh_view()
            return
        self.store["sections"][name] = {"type": "table", "pages": {"Sayfa 1": default_rows()}}
        save_store(self.store)
        self.current_section = name
        self.page_index = 0
        self._build_sections_list()
        self.show_section()

    def nav_delete_section(self, name):
        self._leave_view()
        if len(self.table_names()) <= 1:
            messagebox.showwarning("Uyarı", "En az bir bölüm kalmalıdır.", parent=self.root)
            self._refresh_view()
            return
        if not messagebox.askyesno("Bölümü Sil",
                                   f"'{name}' bölümü ve içindeki tüm kayıtlar silinecek.\nDevam edilsin mi?",
                                   parent=self.root):
            self._refresh_view()
            return
        del self.store["sections"][name]
        save_store(self.store)
        self.current_section = self.table_names()[0]
        self.page_index = 0
        self._build_sections_list()
        self.show_panel()

    def _leave_view(self):
        if self.view == "section" and self.cells:
            self._save_current_page()
        self._update_bell()

    def _refresh_view(self):
        if self.view == "notifications":
            self.show_notifications()
        elif self.view == "section":
            self.show_section()
        else:
            self.show_panel()

    # ----- Panelim -----
    def show_panel(self):
        self.view = "panel"
        self._update_bell()
        self._clear_content(scroll=True)
        self._set_nav("panel")
        self._header("Hoşgeldiniz", [("Bildirim Kontrolü", self.run_check, "primary")],
                     subtitle="Borç takip paneli")

        info = tk.Frame(self.content, bg=C["bg"])
        info.pack(fill="x", pady=(4, 0))
        tk.Label(info, textvariable=self.weather_var, bg=C["bg"], fg=C["muted"], font=(FONT, 10)).pack(side="left")
        tk.Label(info, text="   •   ", bg=C["bg"], fg=C["muted"], font=(FONT, 10)).pack(side="left")
        tk.Label(info, textvariable=self.prayer_var, bg=C["bg"], fg=C["muted"], font=(FONT, 10)).pack(side="left")

        people, unpaid, total = self._stats()
        alerts = collect_alerts(self.store)
        first = self.table_names()[0]
        cards = [
            ("Kayıtlı Borçlu", str(people), "kişi", "Tüm bölümlerdeki kayıtlı kişi sayısı.",
             "Tümünü Göster", lambda s=first: self.nav_section(s), C["purple"]),
            ("Ödenmeyen Borç", str(unpaid), "adet", "Henüz ödenmemiş kayıt sayısı.",
             "Tümünü Göster", lambda s=first: self.nav_section(s), C["orange"]),
            ("Yaklaşan / Gecikmiş", str(len(alerts)), "adet",
             "Bugün, 3 gün içinde veya gecikmiş ödemeler.", "Bildirimler", self.nav_notifications, C["blue"]),
            ("Toplam Açık Tutar", format_tl(total), "", "Ödenmemiş tutarların toplamı.",
             "", None, C["pink"]),
        ]
        grid = tk.Frame(self.content, bg=C["bg"])
        grid.pack(fill="x", pady=(12, 0))
        for i in range(2):
            grid.columnconfigure(i, weight=1, uniform="stat")
        for i, (title, value, unit, sub, link, cmd, color) in enumerate(cards):
            card = self._stat_card(grid, title, value, unit, sub, link, cmd, color)
            card.grid(row=i // 2, column=i % 2, sticky="nsew", padx=8, pady=8)

        self._section_title("İşlemler")
        acts = tk.Frame(self.content, bg=C["bg"])
        acts.pack(fill="x")
        for i in range(3):
            acts.columnconfigure(i, weight=1, uniform="act")
        actions = [
            ("Bildirim Kontrolü", "Yaklaşan ve gecikmiş ödemeler için masaüstü bildirimi gönderir.",
             self.run_check, C["blue"]),
            ("Dışa Aktar (CSV)", "Tüm bölümlerdeki kayıtları tek bir dosyada indirir.",
             lambda: self.export_csv(all_sections=True), C["orange"]),
            ("Yeni Bölüm Ekle", "Sol menüden yeni bir site/blok bölümü oluşturun.",
             self.nav_add_section, C["purple"]),
        ]
        for i, (title, desc, cmd, color) in enumerate(actions):
            card = self._action_card(acts, title, desc, cmd, color)
            card.grid(row=0, column=i, sticky="nsew", padx=8, pady=8)

        self._section_title("Son Bildirimler", "Tümünü Göster", self.nav_notifications)
        self._notification_table(self.content, self.store.get("notifications_log", [])[:6])

    def _stat_card(self, parent, title, value, unit, sub, link, cmd, color):
        card = tk.Frame(parent, bg=color, padx=22, pady=16)
        top = tk.Frame(card, bg=color)
        top.pack(fill="x")
        tk.Label(top, text=title, bg=color, fg="white", font=(FONT, 11)).pack(side="left")
        if link:
            lk = tk.Label(top, text=link, bg=color, fg="white", font=(FONT, 9, "bold"), cursor="hand2")
            lk.pack(side="right")
            if cmd:
                lk.bind("<Button-1>", lambda e: cmd())
        val = tk.Frame(card, bg=color)
        val.pack(fill="x", pady=(12, 4), anchor="w")
        tk.Label(val, text=value, bg=color, fg="white", font=(FONT, 26, "bold")).pack(side="left")
        if unit:
            tk.Label(val, text=f" {unit}", bg=color, fg="white", font=(FONT, 13)).pack(side="left", pady=(10, 0))
        tk.Label(card, text=sub, bg=color, fg="white", font=(FONT, 9), anchor="w").pack(fill="x")
        return card

    def _action_card(self, parent, title, desc, cmd, color):
        card = tk.Frame(parent, bg=C["card"], highlightbackground=C["line"], highlightthickness=1)
        tk.Frame(card, bg=color, height=4).pack(fill="x")
        body = tk.Frame(card, bg=C["card"], padx=20, pady=16)
        body.pack(fill="both", expand=True)
        tk.Label(body, text=title, bg=C["card"], fg=C["text"], font=(FONT, 13, "bold")).pack(anchor="w", pady=(4, 4))
        tk.Label(body, text=desc, bg=C["card"], fg=C["muted"], font=(FONT, 9),
                 wraplength=230, justify="left", anchor="w").pack(anchor="w", fill="x")
        self._btn(body, "+ İŞLEM YAP", cmd, "outline").pack(anchor="e", pady=(14, 0))
        return card

    def _notification_table(self, parent, entries):
        card = tk.Frame(parent, bg=C["card"], highlightbackground=C["line"], highlightthickness=1)
        card.pack(fill="x", pady=(0, 10))
        for c in range(4):
            card.columnconfigure(c, weight=[2, 1, 4, 2][c])
        for c, text in enumerate(["BAŞLIK", "TÜR", "MESAJ", "GÖNDERİM TARİHİ"]):
            tk.Label(card, text=text, bg=C["head"], fg=C["muted"], font=(FONT, 8, "bold"),
                     anchor="w").grid(row=0, column=c, sticky="we", padx=14, pady=9)
        if not entries:
            tk.Label(card, text="Henüz bildirim yok.", bg=C["card"], fg=C["muted"],
                     font=(FONT, 10), anchor="w").grid(row=1, column=0, columnspan=4, sticky="we", padx=14, pady=14)
            return
        for r, e in enumerate(entries, start=1):
            tk.Label(card, text="Ödeme Hatırlatıcısı", bg=C["card"], fg=C["text"], font=(FONT, 10),
                     anchor="w").grid(row=r, column=0, sticky="we", padx=14, pady=9)
            tk.Label(card, text="Bildirim", bg="#E6F1FF", fg=C["blue"], font=(FONT, 8, "bold"),
                     padx=8, pady=2).grid(row=r, column=1, sticky="w", padx=14)
            tk.Label(card, text=e.get("msg", ""), bg=C["card"], fg=C["text"], font=(FONT, 10),
                     anchor="w", justify="left", wraplength=520).grid(row=r, column=2, sticky="we", padx=14)
            tk.Label(card, text=e.get("time", ""), bg=C["card"], fg=C["muted"], font=(FONT, 9),
                     anchor="w").grid(row=r, column=3, sticky="we", padx=14)

    # ----- Bildirimler -----
    def show_notifications(self):
        self.view = "notifications"
        self._clear_content(scroll=True)
        self._set_nav("notifications")
        self._header("Bildirimler", [("Kontrolü Çalıştır", self.run_check, "primary")],
                     subtitle="Gönderilen tüm ödeme hatırlatıcıları")
        self._notification_table(self.content, self.store.get("notifications_log", []))

    # ----- Bölüm (Site Sakinleri) görünümü -----
    def show_section(self):
        self.view = "section"
        self._clear_content()
        self._set_nav(f"sec:{self.current_section}")
        name = self.current_section
        self._header(name, [
            ("Yeni Sayfa", self.nav_add_page, "outline"),
            ("CSV İndir", lambda: self.export_csv(all_sections=False), "outline"),
            ("Bölümü Sil", lambda n=name: self.nav_delete_section(n), "danger"),
        ], subtitle="Borçlu kayıtları — Ödeme Tarihi hücresine çift tıklayın")

        bar = tk.Frame(self.content, bg=C["bg"])
        bar.pack(fill="x", pady=(6, 10))
        self._btn(bar, "◀ Önceki", lambda: self.change_page(-1), "outline").pack(side="left")
        tk.Label(bar, textvariable=self.page_var, bg=C["bg"], fg=C["text"],
                 font=(FONT, 10, "bold"), width=26).pack(side="left", padx=8)
        self._btn(bar, "Sonraki ▶", lambda: self.change_page(1), "outline").pack(side="left")
        self._btn(bar, "Kaydet", self.save_click, "primary").pack(side="right")
        tk.Label(bar, textvariable=self.status_var, bg=C["bg"], fg=C["muted"],
                 font=(FONT, 9)).pack(side="right", padx=12)
        tk.Label(bar, textvariable=self.total_var, bg=C["bg"], fg=C["text"],
                 font=(FONT, 10, "bold")).pack(side="right", padx=16)

        card = tk.Frame(self.content, bg=C["card"], highlightbackground=C["line"], highlightthickness=1)
        card.pack(fill="both", expand=True)
        sf = ScrollFrame(card, C["card"])
        sf.pack(fill="both", expand=True, padx=8, pady=8)
        self._build_grid(sf.inner)
        self._show_page()

    def _build_grid(self, parent):
        self.cells = []
        for c, col in enumerate(COLUMNS):
            tk.Label(parent, text=col, bg=C["card"], fg=C["muted"], font=(FONT, 9, "bold"),
                     anchor="w").grid(row=0, column=c, sticky="we", padx=4, pady=(4, 6))
        for r in range(ROWS_PER_PAGE):
            row_vars = {}
            for c, col in enumerate(COLUMNS):
                var = tk.StringVar()
                row_vars[col] = var
                if col == "Durum":
                    w = ttk.Combobox(parent, textvariable=var, values=DURUM_VALUES,
                                     state="readonly", width=WIDTHS[c])
                else:
                    w = tk.Entry(parent, textvariable=var, width=WIDTHS[c], relief="solid", bd=1,
                                 bg=C["card"], font=(FONT, 10))
                w.grid(row=r + 1, column=c, sticky="we", padx=4, pady=3, ipady=2)
                if col == "Ödeme Tarihi":
                    w.bind("<Double-Button-1>", lambda e, v=var, idx=r: self._open_date_picker(v, idx))
            self.cells.append(row_vars)
        for c in range(len(COLUMNS)):
            parent.columnconfigure(c, weight=1 if c in (0, 6) else 0)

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

    def _update_totals(self):
        total = 0.0
        for name in self._page_names():
            for row in self._section()["pages"][name]:
                if (row.get("Durum") or "").strip().lower() == "ödendi":
                    continue
                total += parse_amount_safe(row.get("Tutar (TL)"))
        self.total_var.set(f"Toplam açık tutar: {format_tl(total)}")

    def change_page(self, delta):
        self._save_current_page()
        names = self._page_names()
        new_index = self.page_index + delta
        if 0 <= new_index < len(names):
            self.page_index = new_index
            self._show_page()

    def save_click(self):
        self._save_all()
        self.status_var.set(f"Kaydedildi: {datetime.datetime.now():%H:%M:%S}")

    def _save_all(self):
        if self.view == "section" and self.cells:
            self._save_current_page()
        self.store["city"] = self.city_var.get()
        save_store(self.store)

    # ----- tarih seçici ve toplu ekleme -----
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
                pages[name] = default_rows()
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
        save_store(self.store)
        if first_page is not None:
            self.page_index = self._page_names().index(first_page)
        self._show_page()
        messagebox.showinfo("Ödeme Tarihleri", f"{len(items)} ödeme tarihi eklendi.", parent=self.root)

    # ----- dışa aktarma -----
    def export_csv(self, all_sections=False):
        self._leave_view()
        path = filedialog.asksaveasfilename(parent=self.root, defaultextension=".csv",
                                            filetypes=[("CSV dosyası", "*.csv")],
                                            initialfile="borclar.csv")
        if not path:
            self._refresh_view()
            return
        sections = self.table_names() if all_sections else [self.current_section]
        try:
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f, delimiter=";")
                writer.writerow(["Bölüm", "Sayfa"] + COLUMNS)
                for sec in sections:
                    for name in self._page_names(sec):
                        for row in self._section(sec)["pages"][name]:
                            if any(str(row.get(c, "")).strip() for c in COLUMNS):
                                writer.writerow([sec, name] + [row.get(c, "") for c in COLUMNS])
            messagebox.showinfo("Dışa Aktar", f"Dosya kaydedildi:\n{path}", parent=self.root)
        except OSError as exc:
            messagebox.showerror("Hata", f"Dosya yazılamadı:\n{exc}", parent=self.root)
        self._refresh_view()

    # ----- hava durumu, namaz vakitleri, bildirim kontrolü -----
    def _on_city_change(self):
        self.store["city"] = self.city_var.get()
        save_store(self.store)
        self._load_info_async()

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

    def run_check(self):
        self._save_all()
        prompt_notification_permission_if_needed(parent=self.root)
        check_notifications(parent=self.root)
        self.store = load_store()
        self._update_bell()
        self._refresh_view()

    def _startup_notifications(self):
        try:
            prompt_notification_permission_if_needed(parent=self.root)
            check_notifications(parent=None)
            self.store = load_store()
            self._update_bell()
            self._refresh_view()
        except Exception:
            write_crash_log(traceback.format_exc())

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
