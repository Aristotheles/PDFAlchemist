"""Farkli dosya turlerini (jpg, png, pdf, txt, doc, docx) tek bir PDF'e
donusturup birlestiren yardimci fonksiyonlar."""

import os
import tempfile

from PIL import Image, ImageOps
from pypdf import PdfReader, PdfWriter
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas

IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tiff", ".webp"}
PDF_EXT = ".pdf"
TXT_EXT = ".txt"
WORD_EXTS = {".doc", ".docx"}

SUPPORTED_EXTS = IMAGE_EXTS | {PDF_EXT, TXT_EXT} | WORD_EXTS


class ConversionError(Exception):
    pass


def _ext(path):
    return os.path.splitext(path)[1].lower()


def image_to_pdf(src_path, out_path):
    """Bir resmi tek sayfalik bir PDF'e cevirir (EXIF donusunu de uygular)."""
    img = Image.open(src_path)
    img = ImageOps.exif_transpose(img)
    if img.mode in ("RGBA", "P", "LA"):
        img = img.convert("RGB")
    img.save(out_path, "PDF", resolution=150.0)


def txt_to_pdf(src_path, out_path):
    """Duz metin dosyasini basit bir PDF'e cevirir (coklu sayfa destekli)."""
    page_w, page_h = A4
    margin = 20 * mm
    line_height = 5 * mm
    max_width = page_w - 2 * margin
    usable_height = page_h - 2 * margin

    c = canvas.Canvas(out_path, pagesize=A4)
    c.setFont("Helvetica", 10)

    with open(src_path, "r", encoding="utf-8", errors="replace") as f:
        raw_lines = f.read().splitlines() or [""]

    def wrap_line(line, font_name, font_size):
        if not line:
            return [""]
        words = line.split(" ")
        wrapped = []
        current = ""
        for word in words:
            candidate = (current + " " + word).strip()
            if c.stringWidth(candidate, font_name, font_size) <= max_width:
                current = candidate
            else:
                if current:
                    wrapped.append(current)
                current = word
        if current:
            wrapped.append(current)
        return wrapped or [""]

    y = page_h - margin
    for raw_line in raw_lines:
        for line in wrap_line(raw_line, "Helvetica", 10):
            if y < margin:
                c.showPage()
                c.setFont("Helvetica", 10)
                y = page_h - margin
            c.drawString(margin, y, line)
            y -= line_height

    c.save()


def word_to_pdf(src_path, out_path):
    """DOC/DOCX dosyasini Microsoft Word COM otomasyonu ile PDF'e cevirir.

    Bilgisayarda Microsoft Word yuklu olmasi gerekir.
    """
    try:
        import pythoncom
        import win32com.client as win32
    except ImportError as exc:
        raise ConversionError(
            "Word (.doc/.docx) donusumu icin 'pywin32' paketi ve "
            "Microsoft Word gereklidir."
        ) from exc

    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        word = win32.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = False
        doc = word.Documents.Open(
            os.path.abspath(src_path), ReadOnly=True, ConfirmConversions=False
        )
        wd_export_format_pdf = 17
        doc.ExportAsFixedFormat(os.path.abspath(out_path), wd_export_format_pdf)
    except Exception as exc:
        raise ConversionError(
            f"'{os.path.basename(src_path)}' dosyasi PDF'e cevrilemedi. "
            "Microsoft Word yuklu ve calisir durumda mi kontrol edin.\n"
            f"Detay: {exc}"
        ) from exc
    finally:
        try:
            if doc is not None:
                doc.Close(False)
        except Exception:
            pass
        try:
            if word is not None:
                word.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()


def convert_to_pdf(src_path, tmp_dir):
    """Verilen dosyayi PDF'e cevirir ve gecici PDF dosyasinin yolunu dondurur.

    Dosya zaten PDF ise oldugu gibi yolunu dondurur.
    """
    ext = _ext(src_path)
    if ext == PDF_EXT:
        return src_path

    base = os.path.splitext(os.path.basename(src_path))[0]
    out_path = os.path.join(tmp_dir, f"{base}_{os.getpid()}_{id(src_path)}.pdf")

    if ext in IMAGE_EXTS:
        image_to_pdf(src_path, out_path)
    elif ext == TXT_EXT:
        txt_to_pdf(src_path, out_path)
    elif ext in WORD_EXTS:
        word_to_pdf(src_path, out_path)
    else:
        raise ConversionError(f"Desteklenmeyen dosya turu: {ext}")

    return out_path


def merge_files(file_paths, output_path, progress_callback=None):
    """Verilen dosya listesini (sirasiyla) tek bir PDF'e birlestirir.

    progress_callback(index, total, filename) -> ilerleme bildirimi icin.
    """
    writer = PdfWriter()
    total = len(file_paths)

    with tempfile.TemporaryDirectory(prefix="pdfmerge_") as tmp_dir:
        for i, src_path in enumerate(file_paths, start=1):
            if progress_callback:
                progress_callback(i, total, os.path.basename(src_path))

            pdf_path = convert_to_pdf(src_path, tmp_dir)
            reader = PdfReader(pdf_path)
            for page in reader.pages:
                writer.add_page(page)

        with open(output_path, "wb") as f:
            writer.write(f)

    return output_path


def get_page_count(pdf_path):
    """Verilen PDF dosyasinin sayfa sayisini dondurur."""
    return len(PdfReader(pdf_path).pages)


def _equal_chunks(total_pages, num_parts):
    """total_pages sayfayi num_parts parcaya olabildigince esit boler.

    (start, end) araliklarindan (end haric) olusan bir liste dondurur.
    """
    num_parts = max(1, min(num_parts, total_pages))
    base_size, remainder = divmod(total_pages, num_parts)
    chunks = []
    start = 0
    for i in range(num_parts):
        size = base_size + (1 if i < remainder else 0)
        end = start + size
        chunks.append((start, end))
        start = end
    return chunks


def split_pdf(
    src_path,
    output_dir,
    pages_per_file=None,
    num_parts=None,
    progress_callback=None,
):
    """Bir PDF'i birden fazla PDF'e boler.

    Ya pages_per_file (her dosyada kac sayfa olacagi) ya da num_parts
    (kac esit parcaya bolunecegi) verilmelidir, ikisi birden degil.

    progress_callback(index, total, filename) -> ilerleme bildirimi icin.
    Uretilen dosya yollarinin listesini dondurur.
    """
    if bool(pages_per_file) == bool(num_parts):
        raise ConversionError(
            "Bolme icin ya sayfa sayisi ya da parca sayisi belirtilmeli."
        )

    reader = PdfReader(src_path)
    total_pages = len(reader.pages)
    if total_pages == 0:
        raise ConversionError("PDF dosyasinda sayfa bulunamadi.")

    if pages_per_file:
        if pages_per_file < 1:
            raise ConversionError("Sayfa sayisi en az 1 olmalidir.")
        chunks = [
            (i, min(i + pages_per_file, total_pages))
            for i in range(0, total_pages, pages_per_file)
        ]
    else:
        if num_parts < 1:
            raise ConversionError("Parca sayisi en az 1 olmalidir.")
        chunks = _equal_chunks(total_pages, num_parts)

    base = os.path.splitext(os.path.basename(src_path))[0]
    output_paths = []
    total_chunks = len(chunks)

    for i, (start, end) in enumerate(chunks, start=1):
        if progress_callback:
            progress_callback(i, total_chunks, f"{base}_part{i}.pdf")

        writer = PdfWriter()
        for page_index in range(start, end):
            writer.add_page(reader.pages[page_index])

        out_path = os.path.join(output_dir, f"{base}_part{i}.pdf")
        with open(out_path, "wb") as f:
            writer.write(f)
        output_paths.append(out_path)

    return output_paths
