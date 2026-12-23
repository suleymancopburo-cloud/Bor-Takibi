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
import urllib.request

try:
    from plyer import notification as _plyer_notification
except Exception:
    _plyer_notification = None

DATA_FILE = "veriler.json"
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
    req = urllib.request.Request(url, headers={"User-Agent": "BorcTakipApp/3.2"})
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
        pass
    return default_store


def save_store(store):
    try:
        with open(get_data_path(), "w", encoding="utf-8") as f:
            json.dump(store, f, ensure_ascii=False, indent=4)
    except Exception:
        pass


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
        self.title("Tarih Seçeneği")
        self.geometry("490x455")
        self.configure(bg="#f8fafc")
        self.resizable(False, False)
        self.on_select = on_select
        self.on_bulk_insert = on_bulk_insert
        self.transient(parent)
        self.grab_set()

        self.mode = tk.StringVar(value="single")
        tk.Label(
            self, text="Tarih Giriş Yöntemi", font=("Segoe UI", 12, "bold"),
            bg="#f8fafc", fg="#0f172a"
        ).pack(anchor="w", padx=16, pady=(12, 6))

        tk.Radiobutton(
            self, text="1. Tarih Girme (Gün/Ay/Yıl)", variable=self.mode, value="single",
            font=("Segoe UI", 10, "bold"), bg="#f8fafc", command=self.toggle_mode
        ).pack(anchor="w", padx=16, pady=(2, 2))

        f1 = tk.Frame(self, bg="white", bd=1, relief="solid", padx=12, pady=8)
        f1.pack(fill="x", padx=16, pady=(0, 8))
        tk.Label(f1, text="GG/AA/YYYY:", font=("Segoe UI", 9), bg="white").pack(side="left")
        default_single = (
            current_value
            if ("/" in (current_value or "") or "." in (current_value or ""))
            else datetime.date.today().strftime("%d/%m/%Y")
        )
        self.ent_single = tk.Entry(f1, font=("Segoe UI", 10), width=16)
        self.ent_single.pack(side="left", padx=8)
        self.ent_single.insert(0, default_single)

        tk.Radiobutton(
            self, text="2. Her Ay (Gün ve Başlangıç–Bitiş Yılı Seç)", variable=self.mode, value="monthly",
            font=("Segoe UI", 10, "bold"), bg="#f8fafc", command=self.toggle_mode
        ).pack(anchor="w", padx=16, pady=(2, 2))

        f2 = tk.Frame(self, bg="white", bd=1, relief="solid", padx=12, pady=8)
        f2.pack(fill="both", expand=True, padx=16, pady=(0, 8))

        top_m = tk.Frame(f2, bg="white")
        top_m.pack(fill="x", pady=(0, 6))

        tk.Label(top_m, text="Gün:", font=("Segoe UI", 9), bg="white").pack(side="left")
        self.spn_day = tk.Spinbox(top_m, from_=1, to=31, width=4, font=("Segoe UI", 10), command=self.refresh_list)
        self.spn_day.delete(0, "end")
        self.spn_day.insert(0, "15")
        self.spn_day.pack(side="left", padx=(2, 8))

        today_y = datetime.date.today().year
        years = [str(y) for y in range(today_y - 1, today_y + 10)]
        default_start = str(today_y)
        default_end = str(today_y + 1)

        tk.Label(top_m, text="Başlangıç:", font=("Segoe UI", 9), bg="white").pack(side="left")
        self.cmb_start_year = ttk.Combobox(top_m, values=years, width=6, state="readonly")
        self.cmb_start_year.set(default_start)
        self.cmb_start_year.pack(side="left", padx=(2, 8))
        self.cmb_start_year.bind("<<ComboboxSelected>>", lambda e: self.refresh_list())

        tk.Label(top_m, text="Bitiş:", font=("Segoe UI", 9), bg="white").pack(side="left")
        self.cmb_end_year = ttk.Combobox(top_m, values=years, width=6, state="readonly")
        self.cmb_end_year.set(default_end)
        self.cmb_end_year.pack(side="left", padx=(2, 6))
        self.cmb_end_year.bind("<<ComboboxSelected>>", lambda e: self.refresh_list())

        tk.Button(top_m, text="Listele", font=("Segoe UI", 8, "bold"), command=self.refresh_list).pack(side="left")

        self.lst_dates = tk.Listbox(f2, font=("Segoe UI", 9), height=9)
        self.lst_dates.pack(fill="both", expand=True)
        self.schedule_items = []
        self.refresh_list()

        btns = tk.Frame(self, bg="#f8fafc")
        btns.pack(fill="x", padx=16, pady=(0, 12))
        tk.Button(btns, text="İptal", font=("Segoe UI", 9), padx=10, pady=5, command=self.destroy).pack(side="right", padx=3)
        tk.Button(
            btns, text="Seçileni Uygula", font=("Segoe UI", 9, "bold"), bg="#2563eb",
            fg="white", bd=0, padx=12, pady=5, command=self.apply_selected
        ).pack(side="right", padx=3)

        if self.on_bulk_insert is not None:
            tk.Button(
                btns, text="Tümünü Satırlara Ekle", font=("Segoe UI", 9, "bold"), bg="#0f766e",
                fg="white", bd=0, padx=12, pady=5, command=self.apply_all
            ).pack(side="left")

        self.toggle_mode()

    def toggle_mode(self):
        if self.mode.get() == "single":
            self.ent_single.config(state="normal")
            self.spn_day.config(state="disabled")
            self.cmb_start_year.config(state="disabled")
            self.cmb_end_year.config(state="disabled")
            self.lst_dates.config(state="disabled")
        else:
            self.ent_single.config(state="disabled")
            self.spn_day.config(state="normal")
            self.cmb_start_year.config(state="readonly")
            self.cmb_end_year.config(state="readonly")
            self.lst_dates.config(state="normal")

    def refresh_list(self):
        try:
            day_val = max(1, min(31, int(self.spn_day.get())))
        except ValueError:
            day_val = 15
        today_y = datetime.date.today().year
        try:
            start_y = int(self.cmb_start_year.get())
        except ValueError:
            start_y = today_y
        try:
            end_y = int(self.cmb_end_year.get())
        except ValueError:
            end_y = start_y

        self.schedule_items = build_year_range_schedule(day_val, start_y, end_y)
        self.lst_dates.delete(0, "end")
        for label, dt_str in self.schedule_items:
            self.lst_dates.insert("end", f"{label}   ({dt_str})")
        if self.schedule_items:
            self.lst_dates.selection_set(0)

    def apply_selected(self):
        if self.mode.get() == "single":
            val = self.ent_single.get().strip()
            if not parse_date_safe(val):
                messagebox.showwarning("Geçersiz Tarih", "GG/AA/YYYY formatında tarih girin.", parent=self)
                return
            self.on_select(val)
            self.destroy()
        else:
            sel = self.lst_dates.curselection()
            idx = sel[0] if sel else 0
            if self.schedule_items:
                self.on_select(self.schedule_items[idx][1])
                self.destroy()

    def apply_all(self):
        if self.mode.get() != "monthly" or not self.schedule_items or not self.on_bulk_insert:
            return
        dates = [dt_str for _, dt_str in self.schedule_items]
        self.on_bulk_insert(dates)
        self.destroy()


class SectionWindow(tk.Toplevel):
    def __init__(self, parent, section_name, store, on_save_callback):
        super().__init__(parent)
        self.section_name = section_name
        self.store = store
        self.on_save_callback = on_save_callback
        self.sec_obj = self.store["sections"][section_name]
        self.sec_type = self.sec_obj.get("type", "table")

        self.title(f"{section_name}")
        self.geometry("1120x680" if self.sec_type == "table" else "760x520")
        self.configure(bg="#f8fafc")

        top = tk.Frame(self, bg="#0f172a", height=56)
        top.pack(fill="x")
        tk.Label(top, text=section_name, font=("Segoe UI", 14, "bold"), bg="#0f172a", fg="white").pack(side="left", padx=18, pady=12)

        if self.sec_type == "table":
            self.pages = self.sec_obj.setdefault("pages", {})
            self.entries = {}
            tk.Button(top, text="+ Yeni Sayfa", font=("Segoe UI", 9, "bold"), bg="#475569", fg="white", bd=0, padx=12, pady=6, command=self.add_page).pack(side="right", padx=14, pady=12)
            tk.Button(top, text="CSV Aktar", font=("Segoe UI", 9, "bold"), bg="#0284c7", fg="white", bd=0, padx=12, pady=6, command=self.export_csv).pack(side="right", padx=4, pady=12)
            tk.Button(top, text="Kaydet", font=("Segoe UI", 9, "bold"), bg="#10b981", fg="white", bd=0, padx=14, pady=6, command=self.save_table).pack(side="right", padx=4, pady=12)

            self.notebook = ttk.Notebook(self)
            self.notebook.pack(fill="both", expand=True, padx=14, pady=14)
            for page_name in sorted(self.pages.keys(), key=lambda x: (int(x.split()[-1]) if x.split()[-1].isdigit() else 999, x)):
                self.add_tab(page_name)
        else:
            tk.Button(top, text="Kaydet", font=("Segoe UI", 9, "bold"), bg="#10b981", fg="white", bd=0, padx=14, pady=6, command=self.save_note).pack(side="right", padx=14, pady=12)
            tk.Label(self, text="Boş Bölüm Not / Serbest Çalışma Alanı", font=("Segoe UI", 10, "bold"), bg="#f8fafc", fg="#334155").pack(anchor="w", padx=16, pady=(14, 6))
            self.txt_note = tk.Text(self, font=("Segoe UI", 11), wrap="word", relief="solid", bd=1)
            self.txt_note.pack(fill="both", expand=True, padx=16, pady=(0, 16))
            self.txt_note.insert("1.0", self.sec_obj.get("content", ""))

    def add_tab(self, page_name):
        frame = tk.Frame(self.notebook, bg="white")
        self.notebook.add(frame, text=page_name)
        canvas = tk.Canvas(frame, bg="white", highlightthickness=0)
        sb = ttk.Scrollbar(frame, orient="vertical", command=canvas.yview)
        grid_frame = tk.Frame(canvas, bg="white")
        grid_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=grid_frame, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        widths = [24, 15, 13, 14, 18, 13, 28]
        tk.Label(grid_frame, text="#", font=("Segoe UI", 9, "bold"), bg="#e2e8f0", width=4, relief="ridge").grid(row=0, column=0, sticky="nsew")
        for c_idx, col in enumerate(COLUMNS):
            tk.Label(grid_frame, text=col, font=("Segoe UI", 9, "bold"), bg="#e2e8f0", width=widths[c_idx], pady=6, relief="ridge").grid(row=0, column=c_idx + 1, sticky="nsew")

        rows_data = self.pages.get(page_name, [])
        page_entries = []
        for r in range(ROWS_PER_PAGE):
            tk.Label(grid_frame, text=str(r + 1), font=("Segoe UI", 9), bg="#f1f5f9", width=4, relief="ridge").grid(row=r + 1, column=0, sticky="nsew")
            row_dict = rows_data[r] if r < len(rows_data) else {}
            row_widgets = []
            for c_idx, col in enumerate(COLUMNS):
                ent = tk.Entry(grid_frame, font=("Segoe UI", 9), width=widths[c_idx], relief="solid", bd=1)
                ent.grid(row=r + 1, column=c_idx + 1, sticky="nsew", ipady=4)
                val = row_dict.get(col, "")
                ent.insert(0, val)
                if col == "Ödeme Tarihi":
                    ent.bind(
                        "<Button-1>",
                        lambda e, w=ent, p=page_name, r_i=r: DatePickerDialog(
                            self,
                            w.get(),
                            lambda ch, widget=w: (widget.delete(0, "end"), widget.insert(0, ch)),
                            on_bulk_insert=lambda dates, pg=p, start_r=r_i: self.insert_dates_into_page(pg, start_r, dates),
                        ),
                    )
                row_widgets.append(ent)
            page_entries.append(row_widgets)
        self.entries[page_name] = page_entries

    def insert_dates_into_page(self, page_name, start_row, dates):
        date_col_idx = COLUMNS.index("Ödeme Tarihi")
        current_page = page_name
        row_idx = start_row

        for dt_str in dates:
            if row_idx >= ROWS_PER_PAGE:
                self.add_page()
                current_page = self.notebook.tab(self.notebook.tabs()[-1], "text")
                row_idx = 0
            widgets = self.entries.get(current_page, [])
            if row_idx < len(widgets):
                ent = widgets[row_idx][date_col_idx]
                ent.delete(0, "end")
                ent.insert(0, dt_str)
            row_idx += 1

    def add_page(self):
        next_num = len(self.pages) + 1
        page_name = f"Sayfa {next_num}"
        while page_name in self.pages:
            next_num += 1
            page_name = f"Sayfa {next_num}"
        self.pages[page_name] = [{c: "" for c in COLUMNS} for _ in range(ROWS_PER_PAGE)]
        self.add_tab(page_name)
        self.notebook.select(self.notebook.tabs()[-1])

    def collect_pages(self):
        for page_name, rows_widgets in self.entries.items():
            self.pages[page_name] = [
                {col: row_widgets[idx].get().strip() for idx, col in enumerate(COLUMNS)}
                for row_widgets in rows_widgets
            ]
        self.sec_obj["pages"] = self.pages

    def save_table(self):
        self.collect_pages()
        save_store(self.store)
        self.on_save_callback()
        messagebox.showinfo("Kaydedildi", f"'{self.section_name}' kaydedildi.", parent=self)

    def save_note(self):
        self.sec_obj["content"] = self.txt_note.get("1.0", "end-1c")
        save_store(self.store)
        self.on_save_callback()
        messagebox.showinfo("Kaydedildi", f"'{self.section_name}' notu kaydedildi.", parent=self)

    def export_csv(self):
        self.collect_pages()
        path = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")], initialfile=f"{self.section_name}.csv")
        if not path:
            return
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f, delimiter=";")
            writer.writerow(["Sayfa", "#"] + COLUMNS)
            for page_name, rows in self.pages.items():
                for idx, row in enumerate(rows):
                    vals = [row.get(c, "") for c in COLUMNS]
                    if any(vals):
                        writer.writerow([page_name, idx + 1] + vals)
        messagebox.showinfo("Tamam", "CSV oluşturuldu.", parent=self)


class MainApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Borçlu Takip Sistemi — Panelim")
        self.root.geometry("1240x760")
        self.root.configure(bg="#f4f6fb")
        self.store = load_store()
        self.prayer_timings = {}

        self.build_layout()
        self.refresh_dashboard()
        self.root.after(400, self.refresh_live_widgets)
        self.root.after(1500, lambda: check_notifications(interactive_permission=True, parent=self.root))

    def build_layout(self):
        sidebar = tk.Frame(self.root, bg="white", width=230, relief="flat")
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)

        tk.Label(sidebar, text="BORÇ TAKİP", font=("Segoe UI", 15, "bold"), bg="white", fg="#4f46e5").pack(anchor="w", padx=22, pady=(24, 2))
        tk.Label(sidebar, text="ANA MENÜ", font=("Segoe UI", 8, "bold"), bg="white", fg="#94a3b8").pack(anchor="w", padx=22, pady=(16, 6))

        nav_items = [
            ("Panelim", self.show_panel),
            ("+ Yeni Bölüm", self.create_section_dialog),
            ("Bildirim Ayarları", open_windows_notification_settings),
            ("Bildirim Kontrolü", lambda: check_notifications(interactive_permission=True, parent=self.root)),
        ]
        for text, cmd in nav_items:
            b = tk.Button(
                sidebar, text=text, font=("Segoe UI", 10, "bold"), bg="#eef2ff" if text == "Panelim" else "white",
                fg="#4f46e5" if text == "Panelim" else "#334155", bd=0, anchor="w", padx=18, pady=10, cursor="hand2", command=cmd
            )
            b.pack(fill="x", padx=10, pady=2)

        main = tk.Frame(self.root, bg="#f4f6fb")
        main.pack(side="right", fill="both", expand=True)

        topbar = tk.Frame(main, bg="#f4f6fb", padx=24, pady=14)
        topbar.pack(fill="x")
        tk.Label(topbar, text="Hoşgeldiniz, Borç & Takip Paneli", font=("Segoe UI", 17, "bold"), bg="#f4f6fb", fg="#0f172a").pack(side="left")

        tk.Button(topbar, text="Yenile", font=("Segoe UI", 9, "bold"), bg="#0f172a", fg="white", bd=0, padx=12, pady=5, command=self.refresh_live_widgets).pack(side="right", padx=(6, 0))
        self.cmb_city = ttk.Combobox(topbar, values=sorted(TURKEY_CITIES.keys()), state="readonly", width=14)
        self.cmb_city.set(self.store.get("city", "Karaman"))
        self.cmb_city.pack(side="right", padx=6)
        self.cmb_city.bind("<<ComboboxSelected>>", self.on_city_change)
        tk.Label(topbar, text="İl:", font=("Segoe UI", 10, "bold"), bg="#f4f6fb", fg="#334155").pack(side="right")

        cards = tk.Frame(main, bg="#f4f6fb", padx=24)
        cards.pack(fill="x")

        self.lbl_borc = self._color_card(cards, "Toplam Borç", "0,00 TL", "Aktif borç toplamı", "#7c3aed", 0, 0)
        self.lbl_tahsil = self._color_card(cards, "Tahsil Edilen", "0,00 TL", "Ödenen kayıt toplamı", "#f97316", 0, 1)
        self.lbl_weather = self._color_card(cards, "Hava Durumu", "Yükleniyor...", self.store.get("city", "Karaman"), "#0284c7", 1, 0)
        self.lbl_prayer = self._color_card(cards, "Namaz Vakitleri", "Yükleniyor...", "Güncel durum", "#ec4899", 1, 1)
        cards.grid_columnconfigure(0, weight=1)
        cards.grid_columnconfigure(1, weight=1)

        league_box = tk.Frame(main, bg="white", padx=16, pady=10, highlightbackground="#e2e8f0", highlightthickness=1)
        league_box.pack(fill="x", padx=24, pady=(14, 8))

        l_top = tk.Frame(league_box, bg="white")
        l_top.pack(fill="x")
        tk.Label(l_top, text="Haftalık Maçlar / En Yakın Takvim:", font=("Segoe UI", 9, "bold"), bg="white", fg="#0f172a").pack(side="left")

        self.league_var = tk.StringVar(value="Süper Lig")
        for lg in ["Süper Lig", "Ziraat Kupası", "CL Ligi", "UEFA Ligi"]:
            tk.Radiobutton(
                l_top, text=lg, variable=self.league_var, value=lg, indicatoron=0,
                font=("Segoe UI", 8, "bold"), padx=10, pady=3, bg="#f1f5f9", selectcolor="#dbeafe",
                command=self.refresh_league
            ).pack(side="left", padx=4)

        self.lbl_matches = tk.Label(league_box, text="Yükleniyor...", font=("Segoe UI", 9), bg="white", fg="#475569", anchor="w")
        self.lbl_matches.pack(fill="x", pady=(6, 0))

        sec_hdr = tk.Frame(main, bg="#f4f6fb", padx=24, pady=(6, 4))
        sec_hdr.pack(fill="x")
        tk.Label(sec_hdr, text="Bölümler", font=("Segoe UI", 13, "bold"), bg="#f4f6fb", fg="#0f172a").pack(side="left")
        tk.Button(sec_hdr, text="+ Yeni Bölüm", font=("Segoe UI", 9, "bold"), bg="#4f46e5", fg="white", bd=0, padx=12, pady=5, command=self.create_section_dialog).pack(side="right")

        self.sections_grid = tk.Frame(main, bg="#f4f6fb", padx=24, pady=6)
        self.sections_grid.pack(fill="both", expand=True)

    def _color_card(self, parent, title, val, sub, color, r, c):
        card = tk.Frame(parent, bg=color, padx=18, pady=14)
        card.grid(row=r, column=c, sticky="nsew", padx=6, pady=6)
        tk.Label(card, text=title, font=("Segoe UI", 10, "bold"), bg=color, fg="white", anchor="w").pack(fill="x")
        lbl_val = tk.Label(card, text=val, font=("Segoe UI", 16, "bold"), bg=color, fg="white", anchor="w")
        lbl_val.pack(fill="x", pady=(4, 2))
        tk.Label(card, text=sub, font=("Segoe UI", 8), bg=color, fg="#f8fafc", anchor="w").pack(fill="x")
        return lbl_val

    def show_panel(self):
        self.refresh_dashboard()

    def on_city_change(self, event=None):
        self.store["city"] = self.cmb_city.get()
        save_store(self.store)
        self.refresh_live_widgets()

    def refresh_live_widgets(self):
        city = self.cmb_city.get()

        def worker():
            w_txt = "Bağlantı yok"
            try:
                w_txt = fetch_weather_tr(city)
            except Exception:
                pass

            p_summary, ogle_note = "Vakit alınamadı", ""
            try:
                timings = fetch_prayer_times_tr(city)
                self.prayer_timings = timings
                p_summary, ogle_note = compute_prayer_status(timings)
            except Exception:
                pass

            try:
                self.root.after(0, lambda: self._apply_live_ui(city, w_txt, p_summary, ogle_note))
            except Exception:
                pass

        threading.Thread(target=worker, daemon=True).start()
        self.refresh_league()

    def _apply_live_ui(self, city, w_txt, p_summary, ogle_note):
        self.lbl_weather.config(text=f"{city}: {w_txt}")
        extra = f" • {ogle_note}" if ogle_note else ""
        self.lbl_prayer.config(text=f"{p_summary}{extra}")

    def refresh_league(self):
        lg = self.league_var.get()

        def worker():
            lines = fetch_league_matches(lg)
            text = "  |  ".join(lines)
            try:
                self.root.after(0, lambda: self.lbl_matches.config(text=text))
            except Exception:
                pass

        threading.Thread(target=worker, daemon=True).start()

    def refresh_dashboard(self):
        total_borc = 0.0
        total_tahsil = 0.0
        for _, sec_obj in self.store["sections"].items():
            if not isinstance(sec_obj, dict) or sec_obj.get("type", "table") != "table":
                continue
            for _, rows in sec_obj.get("pages", {}).items():
                if not isinstance(rows, list):
                    continue
                for row in rows:
                    if not isinstance(row, dict):
                        continue
                    amt = parse_amount_safe(row.get("Tutar (TL)"))
                    if amt <= 0:
                        continue
                    if (row.get("Durum") or "").strip().lower() == "ödendi":
                        total_tahsil += amt
                    else:
                        total_borc += amt

        self.lbl_borc.config(text=format_tl(total_borc))
        self.lbl_tahsil.config(text=format_tl(total_tahsil))

        for w in self.sections_grid.winfo_children():
            w.destroy()

        names = list(self.store["sections"].keys())
        cols = 3
        for idx, name in enumerate(names):
            r, c = divmod(idx, cols)
            sec_obj = self.store["sections"][name]
            sec_type = sec_obj.get("type", "table") if isinstance(sec_obj, dict) else "table"
            badge = "Sütunlu Tablo" if sec_type == "table" else "Boş Alan"

            card = tk.Frame(self.sections_grid, bg="white", padx=14, pady=12, highlightbackground="#cbd5e1", highlightthickness=1)
            card.grid(row=r, column=c, sticky="nsew", padx=6, pady=6)
            self.sections_grid.grid_columnconfigure(c, weight=1)

            tk.Label(card, text=name, font=("Segoe UI", 12, "bold"), bg="white", fg="#0f172a", anchor="w").pack(fill="x")
            tk.Label(card, text=badge, font=("Segoe UI", 8), bg="white", fg="#64748b", anchor="w").pack(fill="x", pady=(2, 8))

            btns = tk.Frame(card, bg="white")
            btns.pack(fill="x")
            tk.Button(btns, text="Aç", font=("Segoe UI", 9, "bold"), bg="#2563eb", fg="white", bd=0, padx=12, pady=4, command=lambda n=name: SectionWindow(self.root, n, self.store, self.refresh_dashboard)).pack(side="left")
            tk.Button(btns, text="Sil", font=("Segoe UI", 9, "bold"), bg="#ef4444", fg="white", bd=0, padx=10, pady=4, command=lambda n=name: self.delete_section(n)).pack(side="right")

    def delete_section(self, name):
        if len(self.store["sections"]) <= 1:
            messagebox.showwarning("Uyarı", "En az bir bölüm kalmalıdır.")
            return
        if messagebox.askyesno("Bölümü Sil", f"'{name}' bölümü silinsin mi?"):
            del self.store["sections"][name]
            save_store(self.store)
            self.refresh_dashboard()

    def create_section_dialog(self):
        win = tk.Toplevel(self.root)
        win.title("Yeni Bölüm Oluştur")
        win.geometry("380x230")
        win.configure(bg="#f8fafc")
        win.transient(self.root)
        win.grab_set()

        tk.Label(win, text="Bölüm Adı:", font=("Segoe UI", 10, "bold"), bg="#f8fafc").pack(anchor="w", padx=16, pady=(16, 4))
        ent = tk.Entry(win, font=("Segoe UI", 10))
        ent.pack(fill="x", padx=16)
        ent.focus_set()

        kind = tk.StringVar(value="table")
        tk.Label(win, text="Bölüm Tipi:", font=("Segoe UI", 10, "bold"), bg="#f8fafc").pack(anchor="w", padx=16, pady=(12, 4))
        tk.Radiobutton(win, text="1. Sütunlu Tablo (20 satırlı sayfalar)", variable=kind, value="table", bg="#f8fafc").pack(anchor="w", padx=20)
        tk.Radiobutton(win, text="2. Boş Bölüm (Serbest not/alan)", variable=kind, value="blank", bg="#f8fafc").pack(anchor="w", padx=20)

        def create():
            name = ent.get().strip()
            if not name:
                return
            if name in self.store["sections"]:
                messagebox.showwarning("Uyarı", "Bu isimde bir bölüm zaten var.", parent=win)
                return
            if kind.get() == "table":
                self.store["sections"][name] = {
                    "type": "table",
                    "pages": {
                        f"Sayfa {i}": [{c: "" for c in COLUMNS} for _ in range(ROWS_PER_PAGE)]
                        for i in range(1, 4)
                    },
                }
            else:
                self.store["sections"][name] = {"type": "blank", "content": ""}
            save_store(self.store)
            self.refresh_dashboard()
            win.destroy()

        tk.Button(win, text="Oluştur", font=("Segoe UI", 9, "bold"), bg="#4f46e5", fg="white", bd=0, padx=16, pady=6, command=create).pack(pady=14)


if __name__ == "__main__":
    if "--check" in sys.argv:
        check_notifications(interactive_permission=False)
    else:
        root = tk.Tk()
        MainApp(root)
        root.mainloop()
