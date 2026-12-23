import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import json
import os
import sys
import datetime
import calendar
import csv
import subprocess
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
    # Windows'ta uygulama bazlı toast izni API'si kısıtlı olduğundan, kullanıcıya net kontrol/izin adımı sunar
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


def build_monthly_schedule(day_of_month, months_count=12):
    today = datetime.date.today()
    year, month = today.year, today.month
    ay_adlari = [
        "", "Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran",
        "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"
    ]
    items = []
    for _ in range(months_count):
        last_day = calendar.monthrange(year, month)[1]
        d = min(day_of_month, last_day)
        dt = datetime.date(year, month, d)
        label = f"{year} {ay_adlari[month]} {d}"
        items.append((label, dt.strftime("%d/%m/%Y")))
        month += 1
        if month > 12:
            month = 1
            year += 1
    return items


def load_store():
    default_pages = {
        f"Sayfa {i}": [{c: "" for c in COLUMNS} for _ in range(ROWS_PER_PAGE)]
        for i in range(1, 4)
    }
    default_store = {
        "sections": {
            "Borçlular": default_pages
        }
    }
    if not os.path.exists(DATA_FILE):
        return default_store
    try:
        with open(DATA_FILE, "r", encoding="utf-8") as f:
            raw = json.load(f)
        if isinstance(raw, dict) and "sections" in raw and isinstance(raw["sections"], dict) and raw["sections"]:
            return raw
        # Eski v2.0 formatını (Sayfa 1 -> rows) Borçlular bölümüne taşı
        if isinstance(raw, dict) and raw:
            return {"sections": {"Borçlular": raw}}
    except Exception:
        pass
    return default_store


def save_store(store):
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(store, f, ensure_ascii=False, indent=4)


def check_notifications(interactive_permission=False, parent=None):
    if interactive_permission:
        prompt_notification_permission_if_needed(parent=parent)

    store = load_store()
    sections = store.get("sections", {})
    today = datetime.date.today()
    alerts = []

    for sec_name, pages in sections.items():
        for _, rows in pages.items():
            for row in rows:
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

    if not alerts:
        if parent is not None:
            messagebox.showinfo("Bildirim Kontrolü", "Bugün veya yakın tarihte hatırlatılacak ödeme bulunamadı.", parent=parent)
        return

    mesaj = "\n".join(alerts[:4])
    if len(alerts) > 4:
        mesaj += f"\n...ve {len(alerts) - 4} kayıt daha."

    try:
        notification.notify(
            title="Ödeme Hatırlatıcısı",
            message=mesaj,
            app_name="Borçlu Takip",
            timeout=10,
        )
    except Exception:
        if parent is not None:
            messagebox.showwarning(
                "Bildirim Gönderilemedi",
                "Windows bildirimi tetiklenemedi. Bildirim ayarlarını kontrol edin.\n\n" + mesaj,
                parent=parent,
            )


class DatePickerDialog(tk.Toplevel):
    def __init__(self, parent, current_value, on_select):
        super().__init__(parent)
        self.title("Tarih Seçeneği")
        self.geometry("430x380")
        self.configure(bg="#f8fafc")
        self.resizable(False, False)
        self.on_select = on_select
        self.transient(parent)
        self.grab_set()

        self.mode = tk.StringVar(value="single")

        tk.Label(self, text="Tarih Giriş Yöntemi", font=("Segoe UI", 12, "bold"), bg="#f8fafc", fg="#0f172a").pack(anchor="w", padx=16, pady=(14, 6))

        # 1. Seçenek: Gün/Ay/Yıl
        r1 = tk.Radiobutton(
            self, text="1. Tarih Girme (Gün/Ay/Yıl)", variable=self.mode, value="single",
            font=("Segoe UI", 10, "bold"), bg="#f8fafc", command=self.toggle_mode
        )
        r1.pack(anchor="w", padx=16, pady=(4, 2))

        self.single_frame = tk.Frame(self, bg="white", bd=1, relief="solid", padx=12, pady=10)
        self.single_frame.pack(fill="x", padx=16, pady=(0, 10))
        tk.Label(self.single_frame, text="Tarih (GG/AA/YYYY):", font=("Segoe UI", 9), bg="white").pack(side="left")
        default_single = current_value if ("/" in (current_value or "") or "." in (current_value or "")) else datetime.date.today().strftime("%d/%m/%Y")
        self.ent_single = tk.Entry(self.single_frame, font=("Segoe UI", 10), width=16)
        self.ent_single.pack(side="left", padx=8)
        self.ent_single.insert(0, default_single)

        # 2. Seçenek: Her ayın X'i
        r2 = tk.Radiobutton(
            self, text="2. Her Ay (Örn: Her ayın 15'inde)", variable=self.mode, value="monthly",
            font=("Segoe UI", 10, "bold"), bg="#f8fafc", command=self.toggle_mode
        )
        r2.pack(anchor="w", padx=16, pady=(4, 2))

        self.monthly_frame = tk.Frame(self, bg="white", bd=1, relief="solid", padx=12, pady=10)
        self.monthly_frame.pack(fill="both", expand=True, padx=16, pady=(0, 10))

        top_m = tk.Frame(self.monthly_frame, bg="white")
        top_m.pack(fill="x", pady=(0, 6))
        tk.Label(top_m, text="Ayın günü (1-31):", font=("Segoe UI", 9), bg="white").pack(side="left")
        self.spn_day = tk.Spinbox(top_m, from_=1, to=31, width=5, font=("Segoe UI", 10), command=self.refresh_list)
        self.spn_day.delete(0, "end")
        self.spn_day.insert(0, "15")
        self.spn_day.pack(side="left", padx=6)
        tk.Button(top_m, text="Listele", font=("Segoe UI", 8, "bold"), command=self.refresh_list).pack(side="left")

        self.lst_dates = tk.Listbox(self.monthly_frame, font=("Segoe UI", 9), height=7)
        self.lst_dates.pack(fill="both", expand=True)
        self.schedule_items = []
        self.refresh_list()

        # Alt butonlar
        btns = tk.Frame(self, bg="#f8fafc")
        btns.pack(fill="x", padx=16, pady=(0, 14))
        tk.Button(btns, text="İptal", font=("Segoe UI", 9), padx=12, pady=5, command=self.destroy).pack(side="right", padx=4)
        tk.Button(btns, text="Seç ve Uygula", font=("Segoe UI", 9, "bold"), bg="#2563eb", fg="white", bd=0, padx=14, pady=5, command=self.apply).pack(side="right", padx=4)

        self.toggle_mode()

    def toggle_mode(self):
        if self.mode.get() == "single":
            self.ent_single.config(state="normal")
            self.lst_dates.config(state="disabled")
        else:
            self.ent_single.config(state="disabled")
            self.lst_dates.config(state="normal")

    def refresh_list(self):
        try:
            day_val = int(self.spn_day.get())
            day_val = max(1, min(31, day_val))
        except ValueError:
            day_val = 15
        self.schedule_items = build_monthly_schedule(day_val, months_count=12)
        self.lst_dates.delete(0, "end")
        for label, dt_str in self.schedule_items:
            self.lst_dates.insert("end", f"{label}   ({dt_str})")
        if self.schedule_items:
            self.lst_dates.selection_set(0)

    def apply(self):
        if self.mode.get() == "single":
            val = self.ent_single.get().strip()
            if not parse_date_safe(val):
                messagebox.showwarning("Geçersiz Tarih", "Lütfen GG/AA/YYYY formatında tarih girin (Örn: 15/01/2027).", parent=self)
                return
            self.on_select(val)
            self.destroy()
        else:
            sel = self.lst_dates.curselection()
            idx = sel[0] if sel else 0
            if not self.schedule_items:
                return
            _, dt_str = self.schedule_items[idx]
            self.on_select(dt_str)
            self.destroy()


class SectionWindow(tk.Toplevel):
    def __init__(self, parent, section_name, store, on_save_callback):
        super().__init__(parent)
        self.section_name = section_name
        self.store = store
        self.on_save_callback = on_save_callback
        self.title(f"{section_name} - Tablo")
        self.geometry("1120x680")
        self.configure(bg="#f8fafc")

        self.pages = self.store["sections"][section_name]
        self.entries = {}

        top = tk.Frame(self, bg="#0f172a", height=56)
        top.pack(fill="x")
        tk.Label(top, text=section_name, font=("Segoe UI", 14, "bold"), bg="#0f172a", fg="white").pack(side="left", padx=18, pady=12)

        tk.Button(top, text="+ Yeni Sayfa", font=("Segoe UI", 9, "bold"), bg="#475569", fg="white", bd=0, padx=12, pady=6, command=self.add_page).pack(side="right", padx=14, pady=12)
        tk.Button(top, text="Excel / CSV Aktar", font=("Segoe UI", 9, "bold"), bg="#0284c7", fg="white", bd=0, padx=12, pady=6, command=self.export_csv).pack(side="right", padx=4, pady=12)
        tk.Button(top, text="Kaydet", font=("Segoe UI", 9, "bold"), bg="#10b981", fg="white", bd=0, padx=14, pady=6, command=self.save_section).pack(side="right", padx=4, pady=12)

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=14, pady=14)

        for page_name in sorted(self.pages.keys(), key=lambda x: (int(x.split()[-1]) if x.split()[-1].isdigit() else 999, x)):
            self.add_tab(page_name)

        tk.Label(
            self,
            text="İpucu: 'Ödeme Tarihi' kutusuna tıklayın (Tek Tarih veya Her Ayın X'i). 'Türü' alanına Kiracı yazarsanız ödeme günü bildirim çıkar.",
            font=("Segoe UI", 9),
            bg="#f8fafc",
            fg="#475569",
        ).pack(pady=(0, 10))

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
                self.apply_row_style(ent, col, val)

                if col == "Ödeme Tarihi":
                    ent.bind("<Button-1>", lambda e, widget=ent: self.open_date_picker(widget))
                if col == "Durum":
                    ent.bind("<FocusOut>", lambda e, widget=ent, c=col: self.apply_row_style(widget, c, widget.get()))
                row_widgets.append(ent)
            page_entries.append(row_widgets)
        self.entries[page_name] = page_entries

    def apply_row_style(self, ent, col, val):
        if col == "Durum":
            v = (val or "").strip().lower()
            if v == "ödendi":
                ent.config(bg="#d1fae5", fg="#065f46", font=("Segoe UI", 9, "bold"))
            elif v in ("gecikti", "gecikmiş", "geciken"):
                ent.config(bg="#fee2e2", fg="#991b1b", font=("Segoe UI", 9, "bold"))
            elif v in ("yaklaşıyor", "yaklaşan"):
                ent.config(bg="#fef3c7", fg="#92400e", font=("Segoe UI", 9, "bold"))
            else:
                ent.config(bg="white", fg="#0f172a", font=("Segoe UI", 9))

    def open_date_picker(self, entry_widget):
        DatePickerDialog(self, entry_widget.get(), lambda chosen: (entry_widget.delete(0, "end"), entry_widget.insert(0, chosen)))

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
            collected = []
            for row_widgets in rows_widgets:
                collected.append({col: row_widgets[idx].get().strip() for idx, col in enumerate(COLUMNS)})
            self.pages[page_name] = collected
        self.store["sections"][self.section_name] = self.pages

    def save_section(self):
        self.collect_pages()
        save_store(self.store)
        self.on_save_callback()
        messagebox.showinfo("Kaydedildi", f"'{self.section_name}' bölümündeki veriler kaydedildi.", parent=self)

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
        messagebox.showinfo("Tamam", "CSV dosyası oluşturuldu.", parent=self)


class MainApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Borçlu Takip Sistemi")
        self.root.geometry("920x580")
        self.root.configure(bg="#f1f5f9")
        self.store = load_store()

        # Sadece 2 özet kutusu: Toplam Borç ve Tahsil Edilen
        stats = tk.Frame(root, bg="#f1f5f9", padx=20, pady=20)
        stats.pack(fill="x")

        self.lbl_borc = self._make_stat_card(stats, "Toplam Borç", "#2563eb")
        self.lbl_tahsil = self._make_stat_card(stats, "Tahsil Edilen", "#10b981")

        # Bölüm başlığı ve + Yeni Bölüm butonu
        bar = tk.Frame(root, bg="#f1f5f9", padx=20, pady=6)
        bar.pack(fill="x")
        tk.Label(bar, text="Bölümler", font=("Segoe UI", 13, "bold"), bg="#f1f5f9", fg="#0f172a").pack(side="left")

        tk.Button(bar, text="Bildirim Ayarları", font=("Segoe UI", 9, "bold"), bg="#64748b", fg="white", bd=0, padx=12, pady=6, command=open_windows_notification_settings).pack(side="right", padx=4)
        tk.Button(bar, text="Bildirim Kontrolü", font=("Segoe UI", 9, "bold"), bg="#f59e0b", fg="white", bd=0, padx=12, pady=6, command=lambda: check_notifications(interactive_permission=True, parent=self.root)).pack(side="right", padx=4)
        tk.Button(bar, text="+ Yeni Bölüm", font=("Segoe UI", 9, "bold"), bg="#0f172a", fg="white", bd=0, padx=14, pady=6, command=self.create_section_dialog).pack(side="right", padx=4)

        # Kutucuk kutucuk bölümler alanı
        self.sections_frame = tk.Frame(root, bg="#f1f5f9", padx=20, pady=10)
        self.sections_frame.pack(fill="both", expand=True)

        self.refresh_ui()
        self.root.after(600, lambda: check_notifications(interactive_permission=True, parent=self.root))

    def _make_stat_card(self, parent, title, color):
        card = tk.Frame(parent, bg="white", bd=1, relief="solid", padx=18, pady=14)
        card.pack(side="left", fill="both", expand=True, padx=8)
        tk.Label(card, text=title, font=("Segoe UI", 10, "bold"), bg="white", fg="#64748b", anchor="w").pack(fill="x")
        lbl = tk.Label(card, text="0,00 TL", font=("Segoe UI", 18, "bold"), bg="white", fg=color, anchor="w")
        lbl.pack(fill="x", pady=(6, 0))
        return lbl

    def refresh_ui(self):
        total_borc = 0.0
        total_tahsil = 0.0

        for _, pages in self.store["sections"].items():
            for _, rows in pages.items():
                for row in rows:
                    amt = parse_amount_safe(row.get("Tutar (TL)"))
                    if amt <= 0:
                        continue
                    if (row.get("Durum") or "").strip().lower() == "ödendi":
                        total_tahsil += amt
                    else:
                        total_borc += amt

        self.lbl_borc.config(text=format_tl(total_borc))
        self.lbl_tahsil.config(text=format_tl(total_tahsil))

        for w in self.sections_frame.winfo_children():
            w.destroy()

        names = list(self.store["sections"].keys())
        cols = 3
        for idx, name in enumerate(names):
            r, c = divmod(idx, cols)
            box = tk.Button(
                self.sections_frame,
                text=name,
                font=("Segoe UI", 13, "bold"),
                bg="white",
                fg="#0f172a",
                activebackground="#dbeafe",
                relief="solid",
                bd=1,
                height=4,
                cursor="hand2",
                command=lambda n=name: self.open_section(n),
            )
            box.grid(row=r, column=c, sticky="nsew", padx=8, pady=8)
            self.sections_frame.grid_columnconfigure(c, weight=1)

    def open_section(self, name):
        SectionWindow(self.root, name, self.store, self.refresh_ui)

    def create_section_dialog(self):
        win = tk.Toplevel(self.root)
        win.title("Yeni Bölüm Oluştur")
        win.geometry("340x150")
        win.configure(bg="#f8fafc")
        win.transient(self.root)
        win.grab_set()

        tk.Label(win, text="Bölüm Adı (Örn: Kiracılar, Senetler):", font=("Segoe UI", 10, "bold"), bg="#f8fafc").pack(anchor="w", padx=16, pady=(18, 6))
        ent = tk.Entry(win, font=("Segoe UI", 10))
        ent.pack(fill="x", padx=16)
        ent.focus_set()

        def create():
            name = ent.get().strip()
            if not name:
                return
            if name in self.store["sections"]:
                messagebox.showwarning("Uyarı", "Bu isimde bir bölüm zaten var.", parent=win)
                return
            self.store["sections"][name] = {
                f"Sayfa {i}": [{col: "" for col in COLUMNS} for _ in range(ROWS_PER_PAGE)]
                for i in range(1, 4)
            }
            save_store(self.store)
            self.refresh_ui()
            win.destroy()

        tk.Button(win, text="Oluştur", font=("Segoe UI", 9, "bold"), bg="#2563eb", fg="white", bd=0, padx=16, pady=6, command=create).pack(pady=14)


if __name__ == "__main__":
    if "--check" in sys.argv:
        check_notifications(interactive_permission=False)
    else:
        root = tk.Tk()
        MainApp(root)
        root.mainloop()
