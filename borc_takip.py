import tkinter as tk
from tkinter import ttk, messagebox
import json
import os
import sys
import datetime
from plyer import notification

# Ayarlar ve dosya yolları
DATA_FILE = "veriler.json"
ROWS_PER_PAGE = 20
TOTAL_PAGES = 5  # İstersen artırabilirsin

# --- BİLDİRİM KONTROL FONKSİYONU ---
def check_notifications():
    if not os.path.exists(DATA_FILE):
        return
    try:
        with open(DATA_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
    except Exception:
        return

    today = datetime.date.today()
    alerts = []

    for page_name, rows in data.items():
        for i, row in enumerate(rows):
            isim = row.get("Borçlu Adı", "").strip()
            tutar = row.get("Tutar", "").strip()
            tarih_str = row.get("Ödeme Tarihi (GG.AA.YYYY)", "").strip()
            durum = row.get("Durum", "").strip().lower()

            if not tarih_str or durum == "ödendi":
                continue

            try:
                due_date = datetime.datetime.strptime(tarih_str, "%d.%m.%Y").date()
                diff = (due_date - today).days

                # Tarihe 3 gün veya daha az kaldıysa ya da geçtiyse bildir
                if diff == 0:
                    alerts.append(f"BUGÜN SON GÜN: {isim} ({tutar} TL)")
                elif 0 < diff <= 3:
                    alerts.append(f"{diff} gün kaldı: {isim} ({tutar} TL) - {tarih_str}")
                elif diff < 0:
                    alerts.append(f"GECİKMİŞ ({abs(diff)} gün): {isim} ({tutar} TL)")
            except ValueError:
                continue

    if alerts:
        mesaj = "\n".join(alerts[:4])  # Bildirim sığsın diye ilk 4'ünü göster
        if len(alerts) > 4:
            mesaj += f"\n...ve {len(alerts)-4} kayıt daha."
        notification.notify(
            title="Borçlu Takip Hatırlatıcısı",
            message=mesaj,
            app_name="Borçlu Takip",
            timeout=10
        )

# --- ANA ARAYÜZ ---
class BorcTakipApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Borçlu Takip Uygulaması")
        self.root.geometry("950x680")
        self.root.configure(bg="#f4f6f9")

        self.columns = ["Borçlu Adı", "Telefon", "Tutar", "Ödeme Tarihi (GG.AA.YYYY)", "Durum", "Notlar"]
        self.data = self.load_data()
        self.entries = {}  # {page_name: [[entry_widgets...]]}

        self.create_styles()
        self.create_widgets()

        # Program açıldığında da bildirimleri bir kez kontrol et
        self.root.after(1000, check_notifications)

    def create_styles(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TNotebook", background="#f4f6f9", borderwidth=0)
        style.configure("TNotebook.Tab", font=("Segoe UI", 10, "bold"), padding=[15, 6], background="#e1e5eb", foreground="#333")
        style.map("TNotebook.Tab", background=[("selected", "#2563eb")], foreground=[("selected", "white")])
        style.configure("TButton", font=("Segoe UI", 10, "bold"), padding=8)

    def load_data(self):
        if os.path.exists(DATA_FILE):
            try:
                with open(DATA_FILE, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                pass
        # Varsayılan boş sayfalar
        empty_data = {}
        for p in range(1, TOTAL_PAGES + 1):
            page_name = f"Sayfa {p}"
            empty_data[page_name] = [{col: "" for col in self.columns} for _ in range(ROWS_PER_PAGE)]
        return empty_data

    def save_data(self, show_msg=True):
        for page_name, rows_entries in self.entries.items():
            page_data = []
            for row_widgets in rows_entries:
                row_dict = {col: row_widgets[idx].get() for idx, col in enumerate(self.columns)}
                page_data.append(row_dict)
            self.data[page_name] = page_data

        with open(DATA_FILE, "w", encoding="utf-8") as f:
            json.dump(self.data, f, ensure_ascii=False, indent=4)

        if show_msg:
            messagebox.showinfo("Başarılı", "Tüm sayfalardaki veriler kaydedildi!")

    def create_widgets(self):
        # Üst Başlık Çubuğu
        header = tk.Frame(self.root, bg="#1e293b", height=60)
        header.pack(fill="x")
        title = tk.Label(header, text="Borçlu Takip Sistemi", font=("Segoe UI", 16, "bold"), bg="#1e293b", fg="white")
        title.pack(side="left", padx=20, pady=15)

        btn_save = tk.Button(header, text="Kaydet", font=("Segoe UI", 10, "bold"), bg="#10b981", fg="white", bd=0, padx=15, pady=6, cursor="hand2", command=self.save_data)
        btn_save.pack(side="right", padx=20, pady=12)

        btn_check = tk.Button(header, text="Bildirimleri Kontrol Et", font=("Segoe UI", 10, "bold"), bg="#f59e0b", fg="white", bd=0, padx=15, pady=6, cursor="hand2", command=check_notifications)
        btn_check.pack(side="right", padx=5, pady=12)

        # Sayfa Sekmeleri (Notebook)
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=15, pady=15)

        for p in range(1, TOTAL_PAGES + 1):
            page_name = f"Sayfa {p}"
            frame = tk.Frame(self.notebook, bg="white")
            self.notebook.add(frame, text=page_name)
            self.build_table(frame, page_name)

        # Alt Bilgi
        footer = tk.Label(self.root, text="Tarih formatı: GG.AA.YYYY (Örn: 28.12.2026) | Ödenen kayıtlar için Durum kısmına 'ödendi' yazabilirsiniz.", font=("Segoe UI", 9), bg="#f4f6f9", fg="#64748b")
        footer.pack(pady=(0, 10))

    def build_table(self, parent, page_name):
        # Kaydırılabilir alan
        canvas = tk.Canvas(parent, bg="white", highlightthickness=0)
        scrollbar = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg="white")

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # Başlık Satırı
        tk.Label(scrollable_frame, text="#", font=("Segoe UI", 9, "bold"), bg="#e2e8f0", width=4, pady=6, relief="ridge").grid(row=0, column=0, sticky="nsew")
        col_widths = [20, 14, 12, 22, 12, 25]
        for c_idx, col in enumerate(self.columns):
            tk.Label(scrollable_frame, text=col, font=("Segoe UI", 9, "bold"), bg="#e2e8f0", width=col_widths[c_idx], pady=6, relief="ridge").grid(row=0, column=c_idx+1, sticky="nsew")

        # 20 Satır
        page_entries = []
        saved_rows = self.data.get(page_name, [])
        for r in range(ROWS_PER_PAGE):
            row_widgets = []
            tk.Label(scrollable_frame, text=str(r+1), font=("Segoe UI", 9), bg="#f8fafc", width=4, relief="ridge").grid(row=r+1, column=0, sticky="nsew")
            row_data = saved_rows[r] if r < len(saved_rows) else {}

            for c_idx, col in enumerate(self.columns):
                entry = tk.Entry(scrollable_frame, font=("Segoe UI", 9), width=col_widths[c_idx], relief="solid", bd=1)
                entry.grid(row=r+1, column=c_idx+1, sticky="nsew", padx=0, pady=0, ipady=4)
                entry.insert(0, row_data.get(col, ""))
                row_widgets.append(entry)
            page_entries.append(row_widgets)
        self.entries[page_name] = page_entries

if __name__ == "__main__":
    # Eğer arka planda --check parametresi ile çalıştırılırsa sadece bildirim atar, pencere açmaz
    if "--check" in sys.argv:
        check_notifications()
    else:
        root = tk.Tk()
        app = BorcTakipApp(root)
        root.mainloop()
