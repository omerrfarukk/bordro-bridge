"""Optional local desktop interface, using Python's standard Tkinter."""

import json
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from .core import ConversionError, convert


def main():
    root = tk.Tk()
    root.title("Bordro Bridge")
    root.geometry("780x510")
    root.minsize(740, 490)
    root.configure(bg="#F4F6FA")
    style = ttk.Style(root)
    style.theme_use("clam")
    style.configure("TFrame", background="#F4F6FA")
    style.configure("TLabel", background="#F4F6FA", font=("Segoe UI", 10))
    style.configure("Title.TLabel", font=("Segoe UI", 22, "bold"), foreground="#24364B")
    style.configure("TButton", font=("Segoe UI", 10), padding=8)
    panel = ttk.Frame(root, padding=26)
    panel.pack(fill="both", expand=True)
    panel.columnconfigure(1, weight=1)
    ttk.Label(panel, text="Bordro Bridge", style="Title.TLabel").grid(row=0, column=0, columnspan=3, sticky="w")
    ttk.Label(panel, text="Excel ve CSV bordrolarını ortak bir şablona dönüştürün.").grid(row=1, column=0, columnspan=3, sticky="w", pady=(4, 22))
    source, target, mapping, period = [tk.StringVar() for _ in range(4)]
    locale = tk.StringVar(value="tr")
    header = tk.StringVar(value="1")
    sheet = tk.StringVar()

    def choose_input():
        value = filedialog.askopenfilename(filetypes=[("Excel / CSV", "*.xlsx *.csv")])
        if value:
            source.set(value)
            target.set(str(Path(value).with_name(Path(value).stem + "-standart.xlsx")))

    def choose_output():
        value = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if value:
            target.set(value)

    def choose_mapping():
        value = filedialog.askopenfilename(filetypes=[("JSON eşleme", "*.json")])
        if value:
            mapping.set(value)

    for row, label, variable, chooser in [
        (2, "Kaynak dosya", source, choose_input),
        (3, "Çıktı dosyası", target, choose_output),
        (4, "Eşleme (isteğe bağlı)", mapping, choose_mapping),
    ]:
        ttk.Label(panel, text=label).grid(row=row, column=0, sticky="w", padx=(0, 12), pady=7)
        ttk.Entry(panel, textvariable=variable).grid(row=row, column=1, sticky="ew", padx=(0, 8))
        ttk.Button(panel, text="Seç", command=chooser).grid(row=row, column=2)
    for row, label, variable in [(5, "Eksik dönem (YYYY-AA)", period), (6, "Excel sayfası (boş: ilk)", sheet), (7, "Başlık satırı", header)]:
        ttk.Label(panel, text=label).grid(row=row, column=0, sticky="w", pady=7)
        ttk.Entry(panel, textvariable=variable).grid(row=row, column=1, sticky="ew", padx=(0, 8))
    ttk.Label(panel, text="Tutar biçimi").grid(row=8, column=0, sticky="w", pady=7)
    ttk.Combobox(panel, textvariable=locale, values=["tr", "en"], state="readonly", width=8).grid(row=8, column=1, sticky="w")
    status = tk.StringVar(value="tr: 1.234,56   |   en: 1,234.56   |   Dosyalar yerelde işlenir.")
    ttk.Label(panel, textvariable=status, wraplength=700).grid(row=10, column=0, columnspan=3, sticky="w", pady=(14, 0))
    results = queue.Queue()

    def start():
        if not source.get() or not target.get():
            messagebox.showerror("Eksik dosya", "Kaynak ve çıktı dosyasını seçin.")
            return
        options = dict(sheet=sheet.get() or None, period=period.get() or None, money_locale=locale.get())
        try:
            options["header_row"] = int(header.get())
            options["mapping"] = json.loads(Path(mapping.get()).read_text(encoding="utf-8-sig")) if mapping.get() else None
        except (ValueError, OSError):
            messagebox.showerror("Seçenek hatası", "Başlık satırını ve eşleme dosyasını kontrol edin.")
            return
        # No overwrite in the GUI: choose a fresh output name.
        paths = (source.get(), target.get())
        button.configure(state="disabled")
        status.set("Dönüştürülüyor…")

        def run():
            try:
                results.put((True, convert(*paths, **options)))
            except Exception as error:
                results.put((False, str(error) if type(error) is ConversionError else "Dosya okunamadı; biçimi ve dosya izinlerini kontrol edin."))
        threading.Thread(target=run, daemon=True).start()
        root.after(150, poll)

    def poll():
        try:
            success, value = results.get_nowait()
        except queue.Empty:
            root.after(150, poll)
            return
        button.configure(state="normal")
        if success:
            status.set(f"Aktarılan: {value.valid_rows}   Dışlanan: {value.rejected_rows}   Hata: {value.issue_count}. Excel'deki Hatalar sayfasını inceleyin.")
        else:
            status.set("Dönüştürme tamamlanamadı.")
            messagebox.showerror("Dönüştürme hatası", value)

    button = ttk.Button(panel, text="Excel'e dönüştür", command=start)
    button.grid(row=9, column=0, columnspan=3, sticky="ew", pady=(18, 0))
    root.mainloop()


if __name__ == "__main__":
    main()
