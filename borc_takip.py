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
from plyer import notification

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
    flag_file = "bildirim_izin_soruldu.flag"
    if os.path.exists(flag_file):
        return
    msg = (
        "Bildirimlerin masaüstünde görünmesi için Windows Bildirimleri açık olmalıdır.\n\n"
        "Şimdi Windows Bildirim Ayarları açılsın mı?"
    )
    if messagebox.askyesno("Bildirim İzni", msg, parent=parent):
        open_windows_notification_settings()
    try:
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
    req = urllib.request.Request(url, headers={"User-Agent": "BorcTakipApp/3.1"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8"))


def fetch_weather_tr(city):
    lat, lon = TURKEY_CITIES.get(city, TURKEY_CITIES["Karaman"])
    url = (
        f"https://api.open-meteo.com/v1/forecast?latitude={lat}&longitude={lon}"
        "&current=temperature_2m,weather_code&timezone=Europe/Istanbul"
    )
