from pathlib import Path
import pandas as pd
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.graphics import renderPDF
from svglib.svglib import svg2rlg
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import Paragraph, Frame
import zipfile
import fitz  # PyMuPDF untuk menambah logo setelah PDF jadi

# === PATH SETUP ===
excel_path = Path("Nilai.xlsx")
template_svg = Path("Sertifikat.svg")
output_base = Path(r"C:\Users\Hype AMD\Downloads\tutorial\output")
output_base.mkdir(parents=True, exist_ok=True)

# === DATA LOGO (tengah atas, berdampingan & proporsional) ===
page_width, page_height = A4
center_x = page_width / 2 / mm

logos = [
    {"path": "logo1.png", "x": center_x - 40, "y": 288, "width": 45},  # kiri tengah
    {"path": "logo2.png", "x": center_x + 10, "y": 274, "width": 18},   # kanan tengah
]

# === DATA TANDA TANGAN (posisi lebih bawah) ===
ttd_images = [
    {"path": "ttd1.png", "x": 10 * mm, "y": -15 * mm, "width": 55 * mm},
    {"path": "ttd2.png", "x": 85 * mm, "y": -90 * mm, "width": 30 * mm},
    {"path": "ttd3.png", "x": 150 * mm, "y": -20 * mm, "width": 40 * mm},
]

# === PREDIKAT ===
predikat_map = {
    "A": "Mumtaz", "A-": "Jayyid Jiddan",
    "B+": "Jayyid", "B": "Jayyid", "B-": "Jayyid",
    "C+": "Maqbul", "C": "Maqbul", "C-": "Maqbul",
    "D": "Dhoif/Rasib", "E": "Dhoif/Rasib"
}

# === KONVERSI PROGRAM STUDI ===
prodi_map = {
    "TEKKOM": "Teknik Komputer",
    "RPL": "Rekayasa Perangkat Lunak",
    "PMM": "Pendidikan Multimedia",
    "PGSD": "Pendidikan Guru Sekolah Dasar",
    "PGPAUD": "Pendidikan Guru Pendidikan Anak Usia Dini"
}


# === POSISI DASAR ===
base_x = 33 * mm
base_y = 210 * mm

# === TABEL WIDTH ===
col_no = 15 * mm
col_penilaian = 45 * mm
col_kkm = 25 * mm
col_nilai = 45 * mm
row_h = 8 * mm

# === BACA EXCEL ===
sheets = pd.read_excel(excel_path, sheet_name=None)
created_zips = []

for sheet_name, df in sheets.items():
    df.columns = df.columns.str.upper()
    req = ["NIM", "NAMA", "KELAS", "PRODI", "MENTORING", "TGAS", "TAHSIN", "NILAI AKHIR", "PRDIKAT", "KETERANGAN"]
    if not all(c in df.columns for c in req):
        continue

    folder = output_base / sheet_name
    folder.mkdir(exist_ok=True)

    for _, r in df.iterrows():
        nama = str(r["NAMA"]).strip()
        if not nama or nama.lower() == "nan":
            continue
        nim_raw = r["NIM"]
        nim = str(int(nim_raw)) if pd.notna(nim_raw) and str(nim_raw).replace('.', '', 1).isdigit() else str(nim_raw).strip()
        kelas = str(r["KELAS"]).strip()
        prodi_kode = str(r["PRODI"]).strip().upper()
        prodi = prodi_map.get(prodi_kode, prodi_kode)
        mentoring = r["MENTORING"]
        tugas = r["TGAS"]
        tahsin = r["TAHSIN"]
        nilai = r["NILAI AKHIR"]
        pr = str(r["PRDIKAT"]).strip()
        ket = str(r["KETERANGAN"]).strip()
        pr_desc = predikat_map.get(pr, "")

        pdf_path = folder / f"{nim}_{nama}.pdf"
        c = canvas.Canvas(str(pdf_path), pagesize=A4)
        drawing = svg2rlg(str(template_svg))
        renderPDF.draw(drawing, c, 0, 0)

        # === BIODATA ===
        x = base_x
        y = base_y - 10 * mm
        c.setFont("Times-Roman", 12)
        c.drawString(x, y, f"Nama          : {nama}")
        c.drawString(x, y - 7 * mm, f"NIM           : {nim}")
        c.drawString(x, y - 14 * mm, f"Kelas         : {kelas}")
        c.drawString(x, y - 21 * mm, f"Program Studi : {prodi}")

        # === TABEL NILAI ===
        tx = x
        ty = y - 38 * mm
        c.setFont("Times-Roman", 12)
        rows = [("Mentoring", mentoring), ("Tugas", tugas), ("Tahsin", tahsin)]

        # Header
        c.setFillColorRGB(0.9, 0.9, 0.9)
        for idx, w in enumerate([col_no, col_penilaian, col_kkm, col_nilai]):
            c.rect(tx + sum([col_no, col_penilaian, col_kkm, col_nilai][:idx]), ty, w, row_h, fill=1, stroke=1)
        c.setFillColor(colors.black)
        c.drawCentredString(tx + col_no / 2, ty + 2.5 * mm, "No")
        c.drawCentredString(tx + col_no + col_penilaian / 2, ty + 2.5 * mm, "Penilaian")
        c.drawCentredString(tx + col_no + col_penilaian + col_kkm / 2, ty + 2.5 * mm, "KKM")
        c.drawCentredString(tx + col_no + col_penilaian + col_kkm + col_nilai / 2, ty + 2.5 * mm, "Nilai")

        # Baris isi
        for i, (label, val) in enumerate(rows, start=1):
            y1 = ty - i * row_h
            c.rect(tx, y1, col_no, row_h, stroke=1)
            c.rect(tx + col_no, y1, col_penilaian, row_h, stroke=1)
            c.rect(tx + col_no + col_penilaian, y1, col_kkm, row_h, stroke=1)
            c.rect(tx + col_no + col_penilaian + col_kkm, y1, col_nilai, row_h, stroke=1)
            c.drawCentredString(tx + col_no / 2, y1 + 2.5 * mm, str(i))
            c.drawString(tx + col_no + 3 * mm, y1 + 2.5 * mm, label)
            c.drawCentredString(tx + col_no + col_penilaian + col_kkm / 2, y1 + 2.5 * mm, "75")
            c.drawRightString(tx + col_no + col_penilaian + col_kkm + col_nilai - 3 * mm, y1 + 2.5 * mm, str(val))

        # Total dan Predikat
        total_y = ty - (len(rows) + 1) * row_h
        pred_y = total_y - row_h
        c.rect(tx, total_y, col_no + col_penilaian + col_kkm + col_nilai, row_h, stroke=1)
        c.drawString(tx + 3 * mm, total_y + 2.5 * mm, "Nilai Akhir")
        c.drawRightString(tx + col_no + col_penilaian + col_kkm + col_nilai - 3 * mm, total_y + 2.5 * mm, str(nilai))
        c.rect(tx, pred_y, col_no + col_penilaian + col_kkm + col_nilai, row_h, stroke=1)
        c.drawString(tx + 3 * mm, pred_y + 2.5 * mm, f"Predikat : ({pr})  {pr_desc}")

        # === PARAGRAF (otomatis center dan menyesuaikan) ===
        para_y = pred_y - 25 * mm
        style = ParagraphStyle(
            name="CenterParagraph",
            fontName="Times-Roman",
            fontSize=12,
            alignment=1,  # 0=left, 1=center
            leading=14,
        )
        text = (
            f"Berdasarkan hasil Evaluasi kegiatan Tutorial PAI 2024 Peserta dinyatakan <br/>"
            f"<b>{ket.upper()}</b> <br/>"
            f"Semoga ilmu yang diperoleh dapat diamalkan serta menjadi bekal dalam membentuk pribadi yang berakhlak mulia dan Berinegritas."
        )
        p = Paragraph(text, style)
        frame = Frame((A4[0] - 150 * mm) / 2, para_y - 40 * mm, 150 * mm, 60 * mm, showBoundary=0)
        frame.addFromList([p], c)

        # === TTD ===
        for ttd in ttd_images:
            path = Path(ttd["path"])
            if path.exists():
                c.drawImage(str(path), ttd["x"], ttd["y"],
                            width=ttd["width"], preserveAspectRatio=True, mask="auto")

        c.showPage()
        c.save()

        # === TAMBAHKAN LOGO SETELAH PDF JADI (PyMuPDF) ===
        doc = fitz.open(str(pdf_path))
        page = doc[0]
        for logo in logos:
            img_path = Path(logo["path"])
            if img_path.exists():
                rect = fitz.Rect(
                    logo["x"] * mm,
                    A4[1] - logo["y"] * mm,
                    (logo["x"] + logo["width"]) * mm,
                    A4[1] - (logo["y"] - logo["width"]) * mm
                )
                page.insert_image(rect, filename=str(img_path))
        doc.saveIncr()
        doc.close()

    # === ZIP PER SHEET ===
    zip_path = output_base / f"Sertifikat Tutorial PAI 2024 - {sheet_name}.zip"
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as z:
        for f in folder.iterdir():
            z.write(f, arcname=f.name)
    created_zips.append(zip_path)

print("\n✅ Selesai. ZIP tersedia:")
for z in created_zips:
    print(z)
