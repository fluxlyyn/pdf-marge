import sys
import os
from pypdf import PdfWriter

def gabung_semua_pdf(folder_target, output_file):
    # Ambil semua file berakhiran .pdf (mengabaikan huruf besar/kecil)
    daftar_file = [
        f for f in os.listdir(folder_target)
        if f.lower().endswith(".pdf") and f != os.path.basename(output_file)
    ]
    
    # Urutkan berdasarkan nama file secara alfabetis
    daftar_file.sort()

    if len(daftar_file) < 2:
        print(f"[Info] Ditemukan {len(daftar_file)} file PDF di '{folder_target}'. Minimal butuh 2 file untuk digabungkan.")
        return

    merger = PdfWriter()
    
    for nama_file in daftar_file:
        path_lengkap = os.path.join(folder_target, nama_file)
        merger.append(path_lengkap)
        print(f"Menambahkan: {nama_file}")

    merger.write(output_file)
    merger.close()
    print(f"\nSelesai! {len(daftar_file)} file digabungkan ke: {output_file}")

if __name__ == "__main__":
    # Bisa dijalankan tanpa argumen (pakai folder saat ini & nama default 'hasil_gabungan.pdf')
    # Atau dengan argumen: python merge_folder.py [folder_target] [nama_output.pdf]
    folder = sys.argv[1] if len(sys.argv) > 1 else "."
    output = sys.argv[2] if len(sys.argv) > 2 else "hasil_gabungan.pdf"

    if not os.path.isdir(folder):
        print(f"[Error] Folder tidak ditemukan: {folder}")
        sys.exit(1)

    gabung_semua_pdf(folder, output)
