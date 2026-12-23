import os, math, subprocess, tempfile, traceback, tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pypdf import PdfReader, PdfWriter, Transformation, PaperSize

def find_sumatra_exe():
    script_dir = os.path.dirname(os.path.abspath(__file__))
    for root_dir, _, files in os.walk(script_dir):
        for f in files:
            if f.lower().startswith("sumatrapdf") and f.lower().endswith(".exe"):
                return os.path.join(root_dir, f)
    return None

def get_installed_printers():
    try:
        out = subprocess.check_output('powershell -Command "Get-Printer | Select-Object -ExpandProperty Name"', shell=True, text=True)
        printers = [l.strip() for l in out.splitlines() if l.strip()]
        def_p = subprocess.check_output('powershell -Command "(Get-CimInstance Win32_Printer | Where-Object {$_.Default -eq $true}).Name"', shell=True, text=True).strip()
        return printers, (def_p if def_p else (printers[0] if printers else "Default Printer"))
    except Exception:
        return ["Default Printer"], "Default Printer"

def parse_page_range(choice, custom_str, total_pages):
    if choice == "Semua": return list(range(total_pages))
    if choice == "1-3": pages = [0, 1, 2]
    elif choice == "4-6": pages = [3, 4, 5]
    elif choice == "Custom":
        raw = custom_str.strip()
        if not raw: raise ValueError("Isi nomor halaman awal (contoh: 1- atau 7- atau 1-5).")
        pages = []
        for part in [p.strip() for p in raw.split(",") if p.strip()]:
            if "-" in part:
                b = part.split("-")
                if len(b) != 2 or not b[0].strip().isdigit(): raise ValueError(f"Format tidak valid: '{part}'")
                start = int(b[0].strip())
                end_s = b[1].strip()
                end = total_pages if end_s == "" else (int(end_s) if end_s.isdigit() else -1)
                if start < 1 or end < start: raise ValueError(f"Rentang halaman salah: '{part}'")
                pages.extend(range(start - 1, end))
            else:
                if not part.isdigit() or int(part) < 1: raise ValueError(f"Nomor halaman salah: '{part}'")
                pages.append(int(part) - 1)
    else: pages = list(range(total_pages))
    valid = [p for p in pages if 0 <= p < total_pages]
    if not valid: raise ValueError(f"Halaman tidak tersedia (Total PDF: {total_pages} hal).")
    return valid

def get_grid_dimensions(n_up):
    grids = {1: (1, 1), 2: (1, 2), 4: (2, 2), 6: (2, 3), 9: (3, 3), 12: (3, 4), 16: (4, 4)}
    if n_up in grids: return grids[n_up]
    cols = math.ceil(math.sqrt(n_up))
    return (cols, math.ceil(n_up / cols))

def prepare_pdf_for_print(input_path, page_choice, custom_str, orientation, n_up):
    reader = PdfReader(input_path)
    selected_indices = parse_page_range(page_choice, custom_str, len(reader.pages))
    a4_w, a4_h = float(PaperSize.A4.width), float(PaperSize.A4.height)
    page_w, page_h = (a4_h, a4_w) if orientation == "Landscape" else (a4_w, a4_h)
    margin = 18.0
    printable_w, printable_h = page_w - (2 * margin), page_h - (2 * margin)
    cols, rows = (2, 1) if (orientation == "Landscape" and n_up == 2) else get_grid_dimensions(n_up)
    cell_w, cell_h = printable_w / cols, printable_h / rows
    writer = PdfWriter()
    for i in range(0, len(selected_indices), n_up):
        blank_page = writer.add_blank_page(width=page_w, height=page_h)
        for idx, page_num in enumerate(selected_indices[i : i + n_up]):
            src_page = reader.pages[page_num]
            src_w, src_h = float(src_page.mediabox.width), float(src_page.mediabox.height)
            r, c = idx // cols, idx % cols
            scale = min(cell_w / src_w, cell_h / src_h)
            ox = margin + (c * cell_w) + (cell_w - src_w * scale) / 2
            oy = page_h - margin - ((r + 1) * cell_h) + (cell_h - src_h * scale) / 2
            blank_page.merge_transformed_page(src_page, Transformation().scale(sx=scale, sy=scale).translate(tx=ox, ty=oy))
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
    tmp_path = tmp.name
    tmp.close()
    with open(tmp_path, "wb") as f_out:
        writer.write(f_out)
    return tmp_path

def send_to_printer(pdf_path, printer_name, copies):
    sumatra_path = find_sumatra_exe()
    if not sumatra_path: raise FileNotFoundError("File SumatraPDF (.exe) tidak ditemukan di folder script!")
    res = subprocess.run([sumatra_path, "-print-to", printer_name, "-print-settings", f"{copies}x,fit,paper=A4", "-silent", pdf_path], capture_output=True, text=True)
    if res.returncode != 0: raise RuntimeError(f"SumatraPDF error:\n{res.stderr}")

class PDFPrinterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("PDF Print Manager (Multi-File)")
        self.root.geometry("490x600")
        self.root.resizable(False, False)
        self.selected_files = []
        self.copies_var = tk.IntVar(value=1)
        self.page_range_var = tk.StringVar(value="Semua")
        self.custom_var = tk.StringVar(value="1-")
        self.orientation_var = tk.StringVar(value="Potret")
        self.file_order_var = tk.StringVar(value="AtasKeBawah")
        self.n_up_var = tk.IntVar(value=1)
        printers, default_printer = get_installed_printers()
        self.printer_var = tk.StringVar(value=default_printer)
        self.build_ui(printers)

    def build_ui(self, printers):
        pad = {"padx": 12, "pady": 6}
        f_file = ttk.LabelFrame(self.root, text="1. Daftar Dokumen PDF (Bisa Pilih Banyak File)")
        f_file.pack(fill="x", **pad)
        lf = ttk.Frame(f_file)
        lf.pack(fill="x", padx=6, pady=(6, 4))
        sb = ttk.Scrollbar(lf, orient="vertical")
        self.file_listbox = tk.Listbox(lf, height=5, width=56, yscrollcommand=sb.set, selectmode=tk.EXTENDED)
        sb.config(command=self.file_listbox.yview)
        self.file_listbox.pack(side="left", fill="x", expand=True)
        sb.pack(side="right", fill="y")
        bfb = ttk.Frame(f_file)
        bfb.pack(fill="x", padx=6, pady=(2, 6))
        ttk.Button(bfb, text="+ Tambah File PDF...", command=self.add_files).pack(side="left", padx=(0, 6))
        ttk.Button(bfb, text="Hapus Terpilih", command=self.remove_selected).pack(side="left", padx=(0, 6))
        ttk.Button(bfb, text="Kosongkan Semua", command=self.clear_files).pack(side="left")

        f_print = ttk.LabelFrame(self.root, text="2. Pilih Printer")
        f_print.pack(fill="x", **pad)
        ttk.Combobox(f_print, textvariable=self.printer_var, values=printers, state="readonly", width=56).pack(padx=6, pady=8)

        f_opts = ttk.LabelFrame(self.root, text="3. Pengaturan Cetak (Kertas: A4 | Fit Printable Area)")
        f_opts.pack(fill="x", **pad)
        ttk.Label(f_opts, text="Jumlah Salinan:").grid(row=0, column=0, sticky="w", padx=8, pady=6)
        ttk.Spinbox(f_opts, from_=1, to=100, textvariable=self.copies_var, width=10).grid(row=0, column=1, sticky="w", padx=8, pady=6)

        ttk.Label(f_opts, text="Pilihan Halaman:").grid(row=1, column=0, sticky="nw", padx=8, pady=6)
        fp = ttk.Frame(f_opts)
        fp.grid(row=1, column=1, sticky="w", padx=8, pady=4)
        for txt, val in [("Semua", "Semua"), ("1 - 3", "1-3"), ("4 - 6", "4-6")]:
            ttk.Radiobutton(fp, text=txt, variable=self.page_range_var, value=val, command=self.toggle_custom).pack(side="left", padx=(0, 10))

        fc = ttk.Frame(f_opts)
        fc.grid(row=2, column=1, sticky="w", padx=8, pady=4)
        ttk.Radiobutton(fc, text="1 - seterusnya:", variable=self.page_range_var, value="Custom", command=self.toggle_custom).pack(side="left", padx=(0, 6))
        self.ent_custom = ttk.Entry(fc, textvariable=self.custom_var, width=14, state="disabled")
        self.ent_custom.pack(side="left")
        ttk.Label(fc, text="(cth: 1- atau 7-)", foreground="gray").pack(side="left", padx=4)

        ttk.Label(f_opts, text="Tata Letak:").grid(row=3, column=0, sticky="w", padx=8, pady=6)
        fo = ttk.Frame(f_opts)
        fo.grid(row=3, column=1, sticky="w", padx=8, pady=6)
        ttk.Radiobutton(fo, text="Potret (Default)", variable=self.orientation_var, value="Potret").pack(side="left", padx=(0, 10))
        ttk.Radiobutton(fo, text="Landscape", variable=self.orientation_var, value="Landscape").pack(side="left")

        ttk.Label(f_opts, text="Urutan List File:").grid(row=4, column=0, sticky="w", padx=8, pady=6)
        ford = ttk.Frame(f_opts)
        ford.grid(row=4, column=1, sticky="w", padx=8, pady=6)
        ttk.Radiobutton(ford, text="Atas ke Bawah", variable=self.file_order_var, value="AtasKeBawah").pack(side="left", padx=(0, 10))
        ttk.Radiobutton(ford, text="Bawah ke Atas", variable=self.file_order_var, value="BawahKeAtas").pack(side="left")

        ttk.Label(f_opts, text="Halaman per Lembar (1-16):").grid(row=5, column=0, sticky="w", padx=8, pady=6)
        ttk.Spinbox(f_opts, from_=1, to=16, textvariable=self.n_up_var, width=10).grid(row=5, column=1, sticky="w", padx=8, pady=6)
        ttk.Button(self.root, text="CETAK SEMUA FILE SEKARANG", command=self.execute_print).pack(pady=14, ipadx=20, ipady=6)

    def toggle_custom(self):
        if self.page_range_var.get() == "Custom":
            self.ent_custom.config(state="normal")
            self.ent_custom.focus()
            self.ent_custom.icursor(tk.END)
        else:
            self.ent_custom.config(state="disabled")

    def add_files(self):
        for p in filedialog.askopenfilenames(title="Pilih Satu atau Banyak File PDF", filetypes=[("PDF Files", "*.pdf")]):
            if p not in self.selected_files:
                self.selected_files.append(p)
                self.file_listbox.insert(tk.END, os.path.basename(p))

    def remove_selected(self):
        for idx in reversed(list(self.file_listbox.curselection())):
            self.file_listbox.delete(idx)
            del self.selected_files[idx]

    def clear_files(self):
        self.file_listbox.delete(0, tk.END)
        self.selected_files.clear()

    def execute_print(self):
        if not self.selected_files:
            messagebox.showwarning("Peringatan", "Silakan tambahkan minimal satu file PDF!")
            return
        try:
            copies, n_up = int(self.copies_var.get()), int(self.n_up_var.get())
            if copies < 1 or not (1 <= n_up <= 16):
                raise ValueError("Salinan minimal 1 dan halaman per lembar harus antara 1 sampai 16.")
            rev = self.file_order_var.get() == "BawahKeAtas"
            files = list(reversed(self.selected_files)) if rev else list(self.selected_files)
            sukses, gagal = 0, []
            for pdf_path in files:
                nama = os.path.basename(pdf_path)
                try:
                    out_pdf = prepare_pdf_for_print(pdf_path, self.page_range_var.get(), self.custom_var.get(), self.orientation_var.get(), n_up)
                    send_to_printer(out_pdf, self.printer_var.get(), copies)
                    sukses += 1
                except Exception as err:
                    gagal.append(f"- {nama}: {err}")
            hal = self.custom_var.get() if self.page_range_var.get() == "Custom" else self.page_range_var.get()
            msg = f"Selesai {sukses}/{len(self.selected_files)} file ke:\n{self.printer_var.get()}\n\nHalaman: {hal} | Urutan: {'Bawah ke Atas' if rev else 'Atas ke Bawah'}\nSalinan: {copies} | {n_up} hal/lembar"
            if gagal: messagebox.showwarning("Selesai dengan Catatan", msg + "\n\nGagal:\n" + "\n".join(gagal))
            else: messagebox.showinfo("Berhasil", msg)
        except Exception as e:
            traceback.print_exc()
            messagebox.showerror("Error Cetak", f"Terjadi kesalahan:\n{e}")

if __name__ == "__main__":
    root = tk.Tk()
    app = PDFPrinterApp(root)
    root.mainloop()
