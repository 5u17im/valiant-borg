"""
SenseConvert — by Nothing Sense
Conversor Universal de Archivos con OCR nativo de Windows
v4.0
"""

import os
import re
import sys
import html
import time
import subprocess
import tempfile
import threading
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk
import fitz  # PyMuPDF
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.shared import Pt, Inches
from pptx import Presentation
from pptx.util import Inches as PptxInches, Pt as PptxPt


# ═══════════════════════════════════════════════════════════════════════════
#  UTILIDADES DE TEXTO
# ═══════════════════════════════════════════════════════════════════════════

_CTRL_RE = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]')


def clean(text: str) -> str:
    """Elimina caracteres de control no válidos para XML/docx/pptx.
    Conserva tabulaciones (\t), saltos de línea (\n) y retorno de carro (\r).
    """
    if not text:
        return ""
    return _CTRL_RE.sub('', text)


# ═══════════════════════════════════════════════════════════════════════════
#  CONSTANTES
# ═══════════════════════════════════════════════════════════════════════════

APP_NAME = "SenseConvert"
APP_VERSION = "4.0"

INPUT_EXTENSIONS = {
    ".pdf": "PDF", ".docx": "Word", ".pptx": "PowerPoint",
    ".jpg": "Imagen", ".jpeg": "Imagen", ".png": "Imagen",
    ".webp": "Imagen", ".bmp": "Imagen", ".tiff": "Imagen",
}

OUTPUT_OPTIONS = {
    "PDF":        ["Word (.docx)", "PowerPoint (.pptx)", "Imagen JPG", "Imagen PNG"],
    "Word":       ["PDF", "PowerPoint (.pptx)", "Imagen JPG", "Imagen PNG"],
    "PowerPoint": ["PDF", "Word (.docx)", "Imagen JPG", "Imagen PNG", "Página Web (HTML/CSS)"],
    "Imagen":     ["PDF", "Word (.docx)", "PowerPoint (.pptx)", "Imagen JPG", "Imagen PNG", "Imagen WEBP", "Imagen BMP", "Remover Fondo"],
}

OUTPUT_EXT = {
    "PDF": ".pdf", "Word (.docx)": ".docx", "PowerPoint (.pptx)": ".pptx",
    "Imagen JPG": ".jpg", "Imagen PNG": ".png", "Imagen WEBP": ".webp", "Imagen BMP": ".bmp",
    "Remover Fondo": ".png", "Página Web (HTML/CSS)": None,
}

LANG_MAP = {
    "Español": "es", "Inglés": "en", "Francés": "fr",
    "Alemán": "de", "Portugués": "pt", "Italiano": "it",
}


# ═══════════════════════════════════════════════════════════════════════════
#  OCR — Motor nativo de Windows 10/11 (cero instalaciones extras)
# ═══════════════════════════════════════════════════════════════════════════

_PS_OCR_SCRIPT = r'''
param(
    [Parameter(Mandatory=$true)][string]$ImagePath,
    [string]$Language = "es"
)

Add-Type -AssemblyName System.Runtime.WindowsRuntime

$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Foundation, ContentType=WindowsRuntime]
$null = [Windows.Storage.StorageFile, Windows.Foundation, ContentType=WindowsRuntime]

$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and
    $_.GetParameters().Count -eq 1 -and
    $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
})[0]

function Await($WinRtTask, $ResultType) {
    $asTask = $asTaskGeneric.MakeGenericMethod($ResultType)
    $netTask = $asTask.Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    $netTask.Result
}

try {
    $file    = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($ImagePath)) ([Windows.Storage.StorageFile])
    $stream  = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
    $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $bitmap  = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])

    $engine = $null
    $availLangs = [Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages
    foreach ($al in $availLangs) {
        if ($al.LanguageTag -like "$Language*") {
            $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($al)
            break
        }
    }
    if ($null -eq $engine) {
        $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
    }
    if ($null -eq $engine) {
        Write-Output ""
        exit 0
    }

    $result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
    foreach ($line in $result.Lines) {
        Write-Output $line.Text
    }
    $stream.Dispose()
} catch {
    Write-Output ""
}
'''


def windows_ocr(image_path: str, lang: str = "es") -> str:
    """Ejecuta OCR con el motor nativo de Windows 10/11."""
    abs_path = os.path.abspath(image_path)

    with tempfile.NamedTemporaryFile(suffix=".ps1", delete=False, mode="w",
                                     encoding="utf-8-sig") as f:
        f.write(_PS_OCR_SCRIPT)
        script_path = f.name
    try:
        env = os.environ.copy()
        env["PYTHONIOENCODING"] = "utf-8"
        result = subprocess.run(
            ["powershell", "-ExecutionPolicy", "Bypass",
             "-File", script_path,
             "-ImagePath", abs_path,
             "-Language", lang],
            capture_output=True, timeout=120,
            creationflags=subprocess.CREATE_NO_WINDOW,
            encoding="utf-8", errors="replace"
        )
        return clean(result.stdout.strip()) if result.returncode == 0 else ""
    except Exception:
        return ""
    finally:
        try:
            os.unlink(script_path)
        except OSError:
            pass


def ocr_pil_image(img: Image.Image, lang: str = "es") -> str:
    """Aplica OCR a una imagen PIL vía Windows OCR."""
    with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as f:
        tmp = f.name
    try:
        img.save(tmp, "PNG")
        return windows_ocr(tmp, lang)
    finally:
        try:
            os.unlink(tmp)
        except OSError:
            pass


# ═══════════════════════════════════════════════════════════════════════════
#  MOTOR DE CONVERSIÓN
# ═══════════════════════════════════════════════════════════════════════════

class Converter:

    # ── Helpers ───────────────────────────────────────────────────────────

    @staticmethod
    def _read_docx_text(path: str) -> list[str]:
        doc = Document(path)
        return [clean(p.text) for p in doc.paragraphs if p.text.strip()]

    @staticmethod
    def _read_pptx_slides(path: str) -> list[list[str]]:
        prs = Presentation(path)
        result = []
        for slide in prs.slides:
            texts = []
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    texts.append(clean(shape.text.strip()))
            result.append(texts)
        return result

    @staticmethod
    def _render_pdf_page(page, dpi=300) -> Image.Image:
        """Renderiza una página PDF como imagen PIL."""
        zoom = dpi / 72
        mat = fitz.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=mat)
        return Image.frombytes("RGB", [pix.width, pix.height], pix.samples)

    @staticmethod
    def _text_to_pdf_pages(doc, text: str, fontsize=11, fontname="helv"):
        """Inserta texto en páginas PDF con manejo de desbordamiento."""
        rect = fitz.Rect(72, 72, 540, 770)
        lines = text.split("\n")
        lines_per_page = max(1, int((rect.height) / (fontsize * 1.35)))

        for i in range(0, max(len(lines), 1), lines_per_page):
            chunk = "\n".join(lines[i:i + lines_per_page])
            if not chunk.strip() and i > 0:
                continue
            page = doc.new_page(width=612, height=792)
            page.insert_textbox(
                rect, chunk, fontsize=fontsize, fontname=fontname,
                align=fitz.TEXT_ALIGN_LEFT
            )

    # ── PDF → … ──────────────────────────────────────────────────────────

    @staticmethod
    def pdf_to_docx(src, dst, lang="es", dpi=300, mode="layout", cb=None):
        if mode == "layout":
            if cb: cb(1, 2, "Cargando pdf2docx...")
            try:
                from pdf2docx import Converter as PDF2DocxConverter
                cv = PDF2DocxConverter(src)
                if cb: cb(1, 2, "Reconstruyendo diseño...")
                cv.convert(dst)
                cv.close()
                if cb: cb(2, 2, "Listo")
                return
            except Exception as e:
                if cb: cb(1, 2, "Fallo maquetación, extrayendo texto...")
        
        if mode == "intelligent":
            if cb: cb(1, 4, "Abriendo archivo...")
            try:
                pdf = fitz.open(src)
                total = len(pdf)
                has_changes = False

                for i, page in enumerate(pdf):
                    if cb: cb(i + 1, total * 2, f"Analizando página {i+1}/{total} (Inteligente)")

                    # 1. Identificar imágenes de fondo (que cubran la mayor parte de la página)
                    bg_images = []
                    for img_info in page.get_images():
                        xref = img_info[0]
                        rects = page.get_image_rects(xref)
                        for r in rects:
                            if r.width > 0.8 * page.rect.width and r.height > 0.8 * page.rect.height:
                                bg_images.append((xref, r))

                    # 2. Si la página tiene texto nativo considerable (> 50 chars)
                    if len(page.get_text("text").strip()) > 50:
                        if bg_images:
                            for xref, r in bg_images:
                                page.delete_image(xref)
                                has_changes = True
                        continue

                    # 3. Si la página es escaneada (texto <= 50 chars) y tiene imágenes de fondo
                    if bg_images:
                        for xref, r in bg_images:
                            zoom = dpi / 72
                            mat = fitz.Matrix(zoom, zoom)
                            pix = page.get_pixmap(matrix=mat, clip=r)
                            if pix:
                                img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                                ocr_text = ocr_pil_image(img, lang)
                                cleaned_ocr = clean(ocr_text.strip())
                                if len(cleaned_ocr) > 15:
                                    # Insertar texto en la misma posición de la imagen
                                    margin_rect = fitz.Rect(r.x0 + 10, r.y0 + 10, r.x1 - 10, r.y1 - 10)
                                    page.insert_textbox(margin_rect, cleaned_ocr, fontsize=9, fontname="helv")
                                    # Eliminar físicamente la imagen de fondo para evitar solapamientos
                                    page.delete_image(xref)
                                    has_changes = True
                        continue

                    # 4. Si no hay imágenes de fondo, pero hay bloques de imagen más pequeños, procesar por bloques
                    page_dict = page.get_text("dict")
                    blocks = page_dict.get("blocks", [])
                    for block in blocks:
                        if block.get("type") == 1:
                            bbox = block.get("bbox", [0, 0, 0, 0])
                            rect = fitz.Rect(bbox) & page.rect
                            if not rect.is_empty and rect.width > 15 and rect.height > 15:
                                # Renderizar/recortar el bloque de imagen
                                zoom = dpi / 72
                                mat = fitz.Matrix(zoom, zoom)
                                pix = page.get_pixmap(matrix=mat, clip=rect)
                                if pix:
                                    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                                    ocr_text = ocr_pil_image(img, lang)
                                    cleaned_ocr = clean(ocr_text.strip())

                                    # Si el texto de OCR tiene longitud considerable, cubrimos la imagen e insertamos el texto
                                    if len(cleaned_ocr) > 15:
                                        has_changes = True
                                        page.draw_rect(rect, color=(1, 1, 1), fill=(1, 1, 1))
                                        margin_rect = fitz.Rect(rect.x0 + 2, rect.y0 + 2, rect.x1 - 2, rect.y1 - 2)
                                        page.insert_textbox(margin_rect, cleaned_ocr, fontsize=9, fontname="helv")

                if has_changes:
                    if cb: cb(total + 1, total * 2, "Guardando PDF optimizado...")
                    with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as f:
                        tmp_pdf_path = f.name
                    try:
                        pdf.save(tmp_pdf_path)
                        pdf.close()

                        if cb: cb(total * 2 - 1, total * 2, "Reconstruyendo maquetación (pdf2docx)...")
                        from pdf2docx import Converter as PDF2DocxConverter
                        cv = PDF2DocxConverter(tmp_pdf_path)
                        cv.convert(dst)
                        cv.close()
                        if cb: cb(total * 2, total * 2, "Listo")
                        return
                    finally:
                        try: os.unlink(tmp_pdf_path)
                        except OSError: pass
                else:
                    pdf.close()
                    # No hay imágenes con texto para OCR, usar pdf2docx directamente
                    if cb: cb(1, 2, "Cargando pdf2docx...")
                    from pdf2docx import Converter as PDF2DocxConverter
                    cv = PDF2DocxConverter(src)
                    if cb: cb(1, 2, "Reconstruyendo maquetación...")
                    cv.convert(dst)
                    cv.close()
                    if cb: cb(2, 2, "Listo")
                    return

            except Exception as e:
                # Si falla, se hace fallback al modo OCR normal
                if cb: cb(1, 2, f"Error en maquetación: {str(e)[:40]}... Usando OCR")

        # Fallback / Modo OCR
        pdf = fitz.open(src)
        total = len(pdf)
        word = Document()
        style = word.styles["Normal"]
        style.font.name, style.font.size = "Calibri", Pt(11)

        for i, page in enumerate(pdf):
            if cb: cb(i + 1, total, "Extrayendo texto (OCR)")

            text = clean(page.get_text("text").strip())

            if not text or len(text) < 15:
                img = Converter._render_pdf_page(page, dpi)
                ocr_text = ocr_pil_image(img, lang)
                if ocr_text:
                    text = ocr_text

            if text:
                for block in text.split("\n\n"):
                    block = block.strip()
                    if block:
                        p = word.add_paragraph(clean(block))
                        p.paragraph_format.space_after = Pt(4)
            else:
                word.add_paragraph("[Página sin texto detectado]")

            if i + 1 < total:
                word.add_page_break()

        pdf.close()
        word.save(dst)

    @staticmethod
    def pdf_to_pptx(src, dst, lang="es", dpi=300, mode="fidelity", cb=None):
        if mode == "fidelity":
            pdf = fitz.open(src)
            total = len(pdf)
            prs = Presentation()
            
            if total > 0:
                first_page = pdf[0]
                pw, ph = first_page.rect.width, first_page.rect.height
                ratio = pw / ph
                prs.slide_height = PptxInches(7.5)
                prs.slide_width = PptxInches(7.5 * ratio)
            else:
                prs.slide_width, prs.slide_height = PptxInches(10), PptxInches(7.5)
                
            blank = prs.slide_layouts[6]

            for i, page in enumerate(pdf):
                if cb: cb(i + 1, total, f"Procesando página {i+1} de {total}")
                img = Converter._render_pdf_page(page, dpi)
                with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as f:
                    tmp = f.name
                try:
                    img.save(tmp, "PNG")
                    slide = prs.slides.add_slide(blank)
                    slide.shapes.add_picture(tmp, PptxInches(0), PptxInches(0),
                                            width=prs.slide_width, height=prs.slide_height)
                finally:
                    try: os.unlink(tmp)
                    except OSError: pass
            pdf.close()
            prs.save(dst)
            return

        # Modo Texto (Anterior)
        pdf = fitz.open(src)
        total = len(pdf)
        prs = Presentation()
        prs.slide_width, prs.slide_height = PptxInches(10), PptxInches(7.5)
        blank = prs.slide_layouts[6]

        for i, page in enumerate(pdf):
            if cb: cb(i + 1, total, "Convirtiendo página")

            text = clean(page.get_text("text").strip())
            if not text or len(text) < 15:
                img = Converter._render_pdf_page(page, dpi)
                ocr_text = ocr_pil_image(img, lang)
                if ocr_text:
                    text = ocr_text

            slide = prs.slides.add_slide(blank)
            txBox = slide.shapes.add_textbox(
                PptxInches(0.5), PptxInches(0.5),
                PptxInches(9), PptxInches(6.5)
            )
            tf = txBox.text_frame
            tf.word_wrap = True

            text = clean(text) if text else "[Sin texto detectado]"
            lines = text.split("\n")
            for j, line in enumerate(lines):
                if j == 0:
                    tf.text = line
                else:
                    tf.add_paragraph().text = line

        pdf.close()
        prs.save(dst)

    @staticmethod
    def pdf_to_images(src, dst_folder, fmt="jpg", dpi=300, cb=None):
        pdf = fitz.open(src)
        total = len(pdf)
        os.makedirs(dst_folder, exist_ok=True)
        paths = []

        for i, page in enumerate(pdf):
            if cb: cb(i + 1, total, "Renderizando página")
            img = Converter._render_pdf_page(page, dpi)
            fname = f"pagina_{i + 1:03d}.{fmt}"
            out = os.path.join(dst_folder, fname)
            if fmt == "jpg":
                img.save(out, "JPEG", quality=95)
            else:
                img.save(out, "PNG")
            paths.append(out)

        pdf.close()
        return paths

    # ── Word → … ─────────────────────────────────────────────────────────

    @staticmethod
    def docx_to_pdf(src, dst, cb=None):
        paragraphs = Converter._read_docx_text(src)
        if cb: cb(1, 1, "Creando PDF")

        doc = fitz.open()
        full = "\n\n".join(paragraphs) if paragraphs else "[Documento vacío]"
        Converter._text_to_pdf_pages(doc, clean(full))

        if len(doc) == 0:
            doc.new_page(width=612, height=792)

        doc.save(dst)
        doc.close()

    @staticmethod
    def docx_to_pptx(src, dst, cb=None):
        paragraphs = Converter._read_docx_text(src)
        if cb: cb(1, 1, "Creando presentación")

        prs = Presentation()
        prs.slide_width, prs.slide_height = PptxInches(10), PptxInches(7.5)
        blank = prs.slide_layouts[6]

        chunk_size = 8
        if not paragraphs:
            paragraphs = ["[Documento vacío]"]

        for i in range(0, len(paragraphs), chunk_size):
            chunk = paragraphs[i:i + chunk_size]
            slide = prs.slides.add_slide(blank)
            txBox = slide.shapes.add_textbox(
                PptxInches(0.5), PptxInches(0.5),
                PptxInches(9), PptxInches(6.5)
            )
            tf = txBox.text_frame
            tf.word_wrap = True
            for j, t in enumerate(chunk):
                if j == 0:
                    tf.text = clean(t)
                else:
                    tf.add_paragraph().text = clean(t)

        prs.save(dst)

    @staticmethod
    def docx_to_images(src, dst_folder, fmt="jpg", dpi=300, cb=None):
        os.makedirs(dst_folder, exist_ok=True)
        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as f:
            tmp = f.name
        try:
            Converter.docx_to_pdf(src, tmp)
            return Converter.pdf_to_images(tmp, dst_folder, fmt, dpi, cb)
        finally:
            try: os.unlink(tmp)
            except OSError: pass

    # ── PowerPoint → … ───────────────────────────────────────────────────

    @staticmethod
    def pptx_to_pdf(src, dst, cb=None):
        slides = Converter._read_pptx_slides(src)
        total = len(slides)

        doc = fitz.open()
        rect = fitz.Rect(72, 72, 540, 770)

        for i, texts in enumerate(slides):
            if cb: cb(i + 1, total, "Convirtiendo slide")
            page = doc.new_page(width=612, height=792)
            content = clean("\n\n".join(texts)) if texts else "[Slide vacío]"
            page.insert_textbox(rect, content, fontsize=12, fontname="helv",
                                align=fitz.TEXT_ALIGN_LEFT)

        if len(doc) == 0:
            doc.new_page(width=612, height=792)

        doc.save(dst)
        doc.close()

    @staticmethod
    def pptx_to_docx(src, dst, cb=None):
        slides = Converter._read_pptx_slides(src)
        total = len(slides)

        word = Document()
        style = word.styles["Normal"]
        style.font.name, style.font.size = "Calibri", Pt(11)

        for i, texts in enumerate(slides):
            if cb: cb(i + 1, total, "Extrayendo texto")
            h = word.add_paragraph(f"Slide {i + 1}")
            h.style = word.styles["Heading 2"]
            for t in texts:
                word.add_paragraph(clean(t)).paragraph_format.space_after = Pt(4)
            if not texts:
                word.add_paragraph("[Slide vacío]")
            if i + 1 < total:
                word.add_page_break()

        word.save(dst)

    @staticmethod
    def pptx_to_images(src, dst_folder, fmt="jpg", dpi=300, cb=None):
        os.makedirs(dst_folder, exist_ok=True)
        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as f:
            tmp = f.name
        try:
            Converter.pptx_to_pdf(src, tmp)
            return Converter.pdf_to_images(tmp, dst_folder, fmt, dpi, cb)
        finally:
            try: os.unlink(tmp)
            except OSError: pass

    # ── Imagen → … ───────────────────────────────────────────────────────

    @staticmethod
    def image_to_pdf(src, dst, cb=None):
        if cb: cb(1, 1, "Creando PDF")
        img = Image.open(src)
        if img.mode in ("RGBA", "LA", "P"):
            bg = Image.new("RGB", img.size, (255, 255, 255))
            if img.mode == "P":
                img = img.convert("RGBA")
            bg.paste(img, mask=img.split()[-1] if "A" in img.mode else None)
            img = bg
        elif img.mode != "RGB":
            img = img.convert("RGB")
        img.save(dst, "PDF", resolution=150)

    @staticmethod
    def image_to_docx(src, dst, lang="es", cb=None):
        if cb: cb(1, 1, "Aplicando OCR")

        text = windows_ocr(os.path.abspath(src), lang)
        text = clean(text)

        word = Document()
        style = word.styles["Normal"]
        style.font.name, style.font.size = "Calibri", Pt(11)

        if text:
            for para in text.split("\n\n"):
                para = para.strip()
                if para:
                    word.add_paragraph(clean(para))
        else:
            word.add_paragraph("[No se detectó texto. Imagen original insertada:]")
            try:
                word.add_picture(src, width=Inches(5.5))
            except Exception:
                word.add_paragraph("[No se pudo insertar la imagen]")

        word.save(dst)

    @staticmethod
    def image_to_pptx(src, dst, lang="es", cb=None):
        if cb: cb(1, 1, "Aplicando OCR")

        text = windows_ocr(os.path.abspath(src), lang)
        text = clean(text)

        prs = Presentation()
        prs.slide_width, prs.slide_height = PptxInches(10), PptxInches(7.5)
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        if text:
            txBox = slide.shapes.add_textbox(
                PptxInches(0.5), PptxInches(0.5),
                PptxInches(9), PptxInches(6.5)
            )
            tf = txBox.text_frame
            tf.word_wrap = True
            lines = text.split("\n")
            for j, line in enumerate(lines):
                if j == 0:
                    tf.text = clean(line)
                else:
                    tf.add_paragraph().text = clean(line)
        else:
            try:
                slide.shapes.add_picture(
                    src, PptxInches(0.5), PptxInches(0.5),
                    PptxInches(9), PptxInches(6.5)
                )
            except Exception:
                pass

        prs.save(dst)

    @staticmethod
    def image_convert(src, dst, cb=None):
        if cb: cb(1, 1, "Convirtiendo imagen")
        img = Image.open(src)
        ext = Path(dst).suffix.lower()
        if ext in (".jpg", ".jpeg"):
            if img.mode in ("RGBA", "LA", "P"):
                bg = Image.new("RGB", img.size, (255, 255, 255))
                if img.mode == "P":
                    img = img.convert("RGBA")
                bg.paste(img, mask=img.split()[-1] if "A" in img.mode else None)
                img = bg
            elif img.mode != "RGB":
                img = img.convert("RGB")
            img.save(dst, "JPEG", quality=95)
        else:
            img.save(dst, "PNG")

    # ── Herramientas PDF (Estilo ILovePDF) ───────────────────────────────

    @staticmethod
    def merge_pdfs(src_paths, dst, cb=None):
        out_pdf = fitz.open()
        total = len(src_paths)
        for i, path in enumerate(src_paths):
            if cb: cb(i + 1, total, f"Fusionando: {os.path.basename(path)}")
            with fitz.open(path) as src_pdf:
                out_pdf.insert_pdf(src_pdf)
        out_pdf.save(dst)
        out_pdf.close()

    @staticmethod
    def split_pdf(src, dst_path_or_dir, page_range=None, cb=None):
        if not page_range or page_range.strip() == "":
            os.makedirs(dst_path_or_dir, exist_ok=True)
            with fitz.open(src) as src_pdf:
                total = len(src_pdf)
                for i in range(total):
                    if cb: cb(i + 1, total, f"Guardando página {i+1}")
                    out_pdf = fitz.open()
                    out_pdf.insert_pdf(src_pdf, from_page=i, to_page=i)
                    out_pdf.save(os.path.join(dst_path_or_dir, f"pagina_{i+1}.pdf"))
                    out_pdf.close()
        else:
            dst_dir = os.path.dirname(dst_path_or_dir)
            if dst_dir:
                os.makedirs(dst_dir, exist_ok=True)
            with fitz.open(src) as src_pdf:
                total = len(src_pdf)
                parts = page_range.split(",")
                pages = []
                for part in parts:
                    part = part.strip()
                    if "-" in part:
                        start, end = part.split("-")
                        start_idx = int(start.strip()) - 1
                        end_idx = int(end.strip()) - 1
                        pages.extend(range(start_idx, end_idx + 1))
                    else:
                        pages.append(int(part.strip()) - 1)
                
                pages = [p for p in pages if 0 <= p < total]
                if not pages:
                    raise ValueError("El rango de páginas ingresado no es válido.")
                
                out_pdf = fitz.open()
                for idx, p in enumerate(pages):
                    if cb: cb(idx + 1, len(pages), f"Copiando página {p+1}")
                    out_pdf.insert_pdf(src_pdf, from_page=p, to_page=p)
                out_pdf.save(dst_path_or_dir)
                out_pdf.close()

    @staticmethod
    def compress_pdf(src, dst, cb=None):
        if cb: cb(1, 2, "Optimizando objetos y comprimiendo...")
        doc = fitz.open(src)
        doc.save(dst, garbage=4, deflate=True, clean=True)
        doc.close()
        if cb: cb(2, 2, "Listo")

    @staticmethod
    def rotate_pdf(src, dst, angle, cb=None):
        doc = fitz.open(src)
        total = len(doc)
        for i, page in enumerate(doc):
            if cb: cb(i + 1, total, f"Rotando página {i+1}")
            page.set_rotation((page.rotation + angle) % 360)
        doc.save(dst)
        doc.close()

    @staticmethod
    def protect_pdf(src, dst, password, cb=None):
        if not password:
            raise ValueError("La contraseña no puede estar vacía.")
        doc = fitz.open(src)
        if cb: cb(1, 2, "Cifrando documento...")
        doc.save(dst, user_password=password, owner_password=password, encryption=fitz.PDF_ENCRYPT_AES_256)
        doc.close()
        if cb: cb(2, 2, "Listo")

    @staticmethod
    def unlock_pdf(src, dst, password, cb=None):
        doc = fitz.open(src)
        if doc.is_encrypted:
            if not password:
                raise ValueError("Este archivo está protegido y requiere contraseña.")
            success = doc.authenticate(password)
            if not success:
                raise ValueError("Contraseña incorrecta.")
        if cb: cb(1, 2, "Desencriptando y guardando...")
        doc.save(dst)
        doc.close()
        if cb: cb(2, 2, "Listo")

    @staticmethod
    def watermark_pdf(src, dst, text, font_size=36, opacity=0.3, cb=None):
        if not text:
            raise ValueError("El texto de la marca de agua no puede estar vacío.")
        doc = fitz.open(src)
        total = len(doc)
        for i, page in enumerate(doc):
            if cb: cb(i + 1, total, f"Marcando página {i+1} de {total}")
            
            rect = page.rect
            shape = page.new_shape()
            box = fitz.Rect(rect.width * 0.1, rect.height * 0.4, rect.width * 0.9, rect.height * 0.6)
            shape.insert_textbox(
                box, text,
                fontsize=font_size,
                fontname="helv",
                color=(0.5, 0.5, 0.5),
                align=fitz.TEXT_ALIGN_CENTER,
                fill_opacity=opacity,
                stroke_opacity=opacity,
                rotate=0
            )
            shape.commit()
        doc.save(dst)
        doc.close()

    @staticmethod
    def number_pages_pdf(src, dst, position="bottom-right", format_str="Pág. {n} de {total}", cb=None):
        doc = fitz.open(src)
        total = len(doc)
        for i, page in enumerate(doc):
            if cb: cb(i + 1, total, f"Numerando página {i+1}")
            
            text = format_str.replace("{n}", str(i + 1)).replace("{total}", str(total))
            rect = page.rect
            width, height = rect.width, rect.height
            margin = 36
            
            if position == "bottom-right":
                point = fitz.Point(width - margin - 80, height - margin)
            elif position == "bottom-center":
                point = fitz.Point(width / 2 - 30, height - margin)
            elif position == "bottom-left":
                point = fitz.Point(margin, height - margin)
            elif position == "top-right":
                point = fitz.Point(width - margin - 80, margin + 15)
            elif position == "top-center":
                point = fitz.Point(width / 2 - 30, margin + 15)
            else: # top-left
                point = fitz.Point(margin, margin + 15)
                
            page.insert_text(
                point, text,
                fontsize=9,
                fontname="helv",
                color=(0.3, 0.3, 0.3),
                fill_opacity=0.8
            )
        doc.save(dst)
        doc.close()

    @staticmethod
    def sign_pdf(src, dst, sig_image_path, page_str="1", position="bottom-right", width=120.0, cb=None):
        if not sig_image_path or not os.path.exists(sig_image_path):
            raise ValueError("La imagen de firma no es válida o no existe.")
            
        doc = fitz.open(src)
        total = len(doc)
        
        target_pages = []
        page_str = page_str.strip().lower()
        if page_str == "todas":
            target_pages = list(range(total))
        else:
            try:
                val = int(page_str)
                if val < 0:
                    idx = total + val
                else:
                    idx = val - 1
                if 0 <= idx < total:
                    target_pages = [idx]
                else:
                    raise ValueError(f"Número de página fuera de rango (1 a {total}).")
            except ValueError:
                if "-" in page_str:
                    parts = page_str.split("-")
                    p1 = int(parts[0]) - 1
                    p2 = int(parts[1])
                    target_pages = list(range(max(0, p1), min(total, p2)))
                else:
                    raise ValueError("Formato de página no válido. Usa un número (ej: 1, -1), rango (ej: 1-3) o 'todas'.")

        if not target_pages:
            raise ValueError("No se especificaron páginas válidas.")

        img = Image.open(sig_image_path)
        img_w, img_h = img.size
        aspect_ratio = img_h / img_w
        height = width * aspect_ratio

        for idx in target_pages:
            page = doc[idx]
            if cb: cb(idx + 1, total, f"Firmando página {idx+1}")
            
            rect = page.rect
            margin = 36
            
            if position.startswith("custom:"):
                try:
                    parts = position.split(":")[1].split(",")
                    x0 = float(parts[0])
                    y0 = float(parts[1])
                except Exception:
                    x0 = margin
                    y0 = margin
            elif position == "bottom-right":
                x0 = rect.width - margin - width
                y0 = rect.height - margin - height
            elif position == "bottom-center":
                x0 = (rect.width - width) / 2
                y0 = rect.height - margin - height
            elif position == "bottom-left":
                x0 = margin
                y0 = rect.height - margin - height
            elif position == "top-right":
                x0 = rect.width - margin - width
                y0 = margin
            elif position == "top-center":
                x0 = (rect.width - width) / 2
                y0 = margin
            elif position == "top-left":
                x0 = margin
                y0 = margin
            else: # center
                x0 = (rect.width - width) / 2
                y0 = (rect.height - height) / 2
                
            img_rect = fitz.Rect(x0, y0, x0 + width, y0 + height)
            page.insert_image(img_rect, filename=sig_image_path)
            
        doc.save(dst)
        doc.close()

    @staticmethod
    def delete_pages_pdf(src, dst, delete_str, cb=None):
        if not delete_str.strip():
            raise ValueError("Debes ingresar las páginas a eliminar.")
            
        doc = fitz.open(src)
        total = len(doc)
        
        pages_to_delete = set()
        for part in delete_str.split(","):
            part = part.strip()
            if not part:
                continue
            if "-" in part:
                try:
                    p_start, p_end = map(int, part.split("-"))
                    for p in range(p_start, p_end + 1):
                        pages_to_delete.add(p - 1)
                except ValueError:
                    raise ValueError(f"Rango de página no válido: {part}")
            else:
                try:
                    pages_to_delete.add(int(part) - 1)
                except ValueError:
                    raise ValueError(f"Número de página no válido: {part}")
                    
        pages_to_keep = [p for p in range(total) if p not in pages_to_delete]
        if not pages_to_keep:
            raise ValueError("No puedes eliminar todas las páginas del documento. Debe quedar al menos una.")
            
        # Filter valid indices
        pages_to_keep = [p for p in pages_to_keep if 0 <= p < total]
        if not pages_to_keep:
            raise ValueError("Las páginas especificadas están fuera de rango.")
            
        if cb: cb(1, 2, "Filtrando páginas...")
        doc.select(pages_to_keep)
        if cb: cb(1, 2, "Guardando archivo...")
        doc.save(dst)
        doc.close()
        if cb: cb(2, 2, "Listo")

    @staticmethod
    def extract_images_pdf(src, dst_folder, cb=None):
        doc = fitz.open(src)
        total = len(doc)
        os.makedirs(dst_folder, exist_ok=True)
        img_idx = 1
        
        for i, page in enumerate(doc):
            if cb: cb(i + 1, total, f"Procesando página {i+1} de {total}")
            img_list = page.get_images()
            for img_info in img_list:
                xref = img_info[0]
                try:
                    base_image = doc.extract_image(xref)
                    image_bytes = base_image["image"]
                    image_ext = base_image["ext"]
                    
                    out_name = f"imagen_p{i+1}_{img_idx}.{image_ext}"
                    out_path = os.path.join(dst_folder, out_name)
                    with open(out_path, "wb") as f:
                        f.write(image_bytes)
                    img_idx += 1
                except Exception:
                    pass
        doc.close()
        if cb: cb(total, total, "Listo")

    @staticmethod
    def remove_background(src, dst, tolerance=30, cb=None):
        if cb: cb(1, 2, "Cargando imagen...")
        img = Image.open(src).convert("RGBA")
        width, height = img.size
        
        # Obtener los colores de las esquinas para detectar el fondo automáticamente
        corners = [
            img.getpixel((0, 0)),
            img.getpixel((width - 1, 0)),
            img.getpixel((0, height - 1)),
            img.getpixel((width - 1, height - 1))
        ]
        
        # Encontrar el color de fondo más común
        from collections import Counter
        # Redondear colores para agrupar tonos similares
        rounded_corners = [(c[0]//10*10, c[1]//10*10, c[2]//10*10) for c in corners]
        most_common = Counter(rounded_corners).most_common(1)[0][0]
        
        # Color promedio de las esquinas que coinciden con el más común
        target_colors = []
        for c in corners:
            if abs(c[0] - most_common[0]) <= tolerance and abs(c[1] - most_common[1]) <= tolerance and abs(c[2] - most_common[2]) <= tolerance:
                target_colors.append(c)
        
        if not target_colors:
            target_colors = [corners[0]]
            
        avg_color = (
            int(sum(c[0] for c in target_colors) / len(target_colors)),
            int(sum(c[1] for c in target_colors) / len(target_colors)),
            int(sum(c[2] for c in target_colors) / len(target_colors))
        )
        
        if cb: cb(1, 2, "Removiendo fondo...")
        
        # Reemplazar píxeles similares al color de fondo con transparente
        data = img.getdata()
        new_data = []
        for item in data:
            diff = (
                (item[0] - avg_color[0]) ** 2 +
                (item[1] - avg_color[1]) ** 2 +
                (item[2] - avg_color[2]) ** 2
            ) ** 0.5
            if diff <= tolerance:
                new_data.append((255, 255, 255, 0))  # Transparente
            else:
                new_data.append(item)
                
        img.putdata(new_data)
        
        # Recortar márgenes transparentes automáticamente (autocrop)
        bbox = img.getbbox()
        if bbox:
            img = img.crop(bbox)
            
        # Asegurarse de que el destino termine en .png
        if not dst.lower().endswith(".png"):
            dst = str(Path(dst).with_suffix(".png"))
            
        img.save(dst, "PNG")
        if cb: cb(2, 2, "Listo")
        return dst

    @staticmethod
    def pptx_to_web(src, dst_folder, cb=None):
        if cb: cb(1, 4, "Cargando presentación PPTX...")
        prs = Presentation(src)
        total = len(prs.slides)
        
        os.makedirs(dst_folder, exist_ok=True)
        img_folder = os.path.join(dst_folder, "images")
        os.makedirs(img_folder, exist_ok=True)
        
        # Tamaño de las diapositivas
        slide_w_emu = prs.slide_width
        slide_h_emu = prs.slide_height
        
        # Inicializar HTML de las slides
        slides_html = []
        image_idx = 1
        
        for idx, slide in enumerate(prs.slides):
            if cb: cb(idx + 1, total + 2, f"Procesando diapositiva {idx+1}/{total}...")
            
            slide_elements = []
            
            # Procesar cada shape en la diapositiva
            for shape in slide.shapes:
                left = (shape.left / slide_w_emu) * 100 if shape.left else 0
                top = (shape.top / slide_h_emu) * 100 if shape.top else 0
                width = (shape.width / slide_w_emu) * 100 if shape.width else 100
                height = (shape.height / slide_h_emu) * 100 if shape.height else 100
                
                style_pos = f"position: absolute; left: {left:.2f}%; top: {top:.2f}%; width: {width:.2f}%; height: {height:.2f}%;"
                
                if shape.has_text_frame:
                    paragraphs_html = []
                    for p in shape.text_frame.paragraphs:
                        text = p.text.strip()
                        if not text:
                            continue
                        
                        font_size = "1.1rem"
                        if p.font.size:
                            font_size = f"{p.font.size.pt / 16:.2f}rem"
                            
                        color_hex = "#ffffff"
                        if p.font.color and p.font.color.type == 1:
                            rgb = p.font.color.rgb
                            color_hex = f"#{rgb[0]:02x}{rgb[1]:02x}{rgb[2]:02x}"
                            
                        align = "left"
                        if p.alignment:
                            align = str(p.alignment).split()[-1].lower()
                            if align not in ("left", "center", "right", "justify"):
                                align = "left"
                                
                        bold = "font-weight: bold;" if p.font.bold else ""
                        italic = "font-style: italic;" if p.font.italic else ""
                        
                        p_style = f"font-size: {font_size}; color: {color_hex}; text-align: {align}; {bold} {italic}"
                        paragraphs_html.append(f"<p style='{p_style}; margin: 0 0 0.4em 0;'>{html.escape(text)}</p>")
                        
                    if paragraphs_html:
                        inner_content = "".join(paragraphs_html)
                        slide_elements.append(
                            f"<div style='{style_pos} overflow: hidden; display: flex; flex-direction: column; justify-content: center;'>{inner_content}</div>"
                        )
                
                elif shape.shape_type == 13: # PICTURE
                    try:
                        image = shape.image
                        image_bytes = image.blob
                        ext = image.ext or "png"
                        img_filename = f"img_slide{idx+1}_{image_idx}.{ext}"
                        img_path = os.path.join(img_folder, img_filename)
                        with open(img_path, "wb") as f:
                            f.write(image_bytes)
                        image_idx += 1
                        
                        slide_elements.append(
                            f"<img src='images/{img_filename}' style='{style_pos} object-fit: contain;' />"
                        )
                    except Exception:
                        pass
            
            slide_content = "\n  ".join(slide_elements)
            slides_html.append(
                f"<div class='slide' id='slide-{idx+1}'>\n  {slide_content}\n</div>"
            )
            
        if cb: cb(total + 1, total + 2, "Generando archivos HTML, CSS y JS...")
        
        slides_nav = "\n".join([f"<button class='nav-dot' onclick='goToSlide({i+1})' title='Slide {i+1}'></button>" for i in range(total)])
        slides_list = "\n".join(slides_html)
        
        html_template = f"""<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Presentación — {html.escape(Path(src).stem)}</title>
    <link rel="stylesheet" href="style.css">
</head>
<body>
    <div class="app-container">
        <div class="presentation-wrapper">
            <div class="slides-container">
                {slides_list}
            </div>
            
            <div class="controls-bar">
                <button class="ctrl-btn" onclick="prevSlide()">◀ Anterior</button>
                <span class="slide-indicator"><span id="current-slide">1</span> / {total}</span>
                <button class="ctrl-btn" onclick="nextSlide()">Siguiente ▶</button>
                <button class="ctrl-btn toggle-fs" onclick="toggleFullscreen()">Fullscreen</button>
            </div>
        </div>

        <div class="sidebar">
            <h3>Diapositivas</h3>
            <div class="nav-dots-container">
                {slides_nav}
            </div>
        </div>
    </div>

    <script src="script.js"></script>
</body>
</html>
"""
        with open(os.path.join(dst_folder, "index.html"), "w", encoding="utf-8") as f:
            f.write(html_template)
            
        css_content = """/* CSS Stylesheet for PPTX Web Viewer */
:root {
    --bg-dark: #0a0a18;
    --card-dark: #12122a;
    --accent: #00d4aa;
    --text-light: #e6e6f2;
    --text-muted: #7878a0;
    --border: #22224a;
}

* {
    box-sizing: border-box;
    margin: 0;
    padding: 0;
}

body {
    background-color: var(--bg-dark);
    color: var(--text-light);
    font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    overflow: hidden;
    height: 100vh;
}

.app-container {
    display: flex;
    width: 100%;
    height: 100vh;
}

.presentation-wrapper {
    flex: 1;
    display: flex;
    flex-direction: column;
    justify-content: center;
    align-items: center;
    padding: 20px;
    position: relative;
}

.slides-container {
    width: 100%;
    max-width: 960px;
    aspect-ratio: 16/9;
    background-color: #1a1a3a;
    border: 1px solid var(--border);
    border-radius: 12px;
    position: relative;
    overflow: hidden;
    box-shadow: 0 10px 30px rgba(0,0,0,0.5);
}

.slide {
    position: absolute;
    top: 0;
    left: 0;
    width: 100%;
    height: 100%;
    display: none;
    padding: 4%;
    box-sizing: border-box;
}

.slide.active {
    display: block;
    animation: fadeIn 0.4s ease-in-out;
}

@keyframes fadeIn {
    from { opacity: 0; transform: scale(0.98); }
    to { opacity: 1; transform: scale(1); }
}

.controls-bar {
    display: flex;
    align-items: center;
    gap: 15px;
    margin-top: 15px;
    background-color: var(--card-dark);
    padding: 10px 20px;
    border-radius: 10px;
    border: 1px solid var(--border);
}

.ctrl-btn {
    background-color: rgba(255,255,255,0.05);
    border: none;
    color: var(--text-light);
    padding: 8px 16px;
    border-radius: 6px;
    cursor: pointer;
    font-weight: bold;
    transition: background 0.2s, color 0.2s;
}

.ctrl-btn:hover {
    background-color: var(--accent);
    color: var(--bg-dark);
}

.slide-indicator {
    font-weight: bold;
    color: var(--text-muted);
}

.sidebar {
    width: 240px;
    background-color: var(--card-dark);
    border-left: 1px solid var(--border);
    padding: 20px;
    display: flex;
    flex-direction: column;
    gap: 15px;
    overflow-y: auto;
}

.sidebar h3 {
    font-size: 1.1rem;
    color: var(--text-light);
    border-bottom: 1px solid var(--border);
    padding-bottom: 10px;
}

.nav-dots-container {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 10px;
}

.nav-dot {
    aspect-ratio: 1;
    background-color: #1a1a3a;
    border: 1px solid var(--border);
    border-radius: 6px;
    cursor: pointer;
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 0.8rem;
    color: var(--text-muted);
    transition: all 0.2s;
}

.nav-dot::after {
    content: attr(title);
    font-size: 9px;
}

.nav-dot:hover, .nav-dot.active {
    background-color: var(--accent);
    color: var(--bg-dark);
    border-color: var(--accent);
}
"""
        with open(os.path.join(dst_folder, "style.css"), "w", encoding="utf-8") as f:
            f.write(css_content)
            
        js_content = f"""// PPTX Slideshow Script
let currentSlideIdx = 1;
const totalSlides = {totalSlides};

function showSlide(index) {{
    if (index < 1) index = 1;
    if (index > totalSlides) index = totalSlides;
    
    currentSlideIdx = index;
    
    const slides = document.querySelectorAll('.slide');
    slides.forEach(slide => slide.classList.remove('active'));
    
    const activeSlide = document.getElementById('slide-' + index);
    if (activeSlide) activeSlide.classList.add('active');
    
    document.getElementById('current-slide').innerText = index;
    
    const dots = document.querySelectorAll('.nav-dot');
    dots.forEach((dot, idx) => {{
        if (idx + 1 === index) {{
            dot.classList.add('active');
        }} else {{
            dot.classList.remove('active');
        }}
    }});
}}

function nextSlide() {{
    if (currentSlideIdx < totalSlides) {{
        showSlide(currentSlideIdx + 1);
    }}
}}

function prevSlide() {{
    if (currentSlideIdx > 1) {{
        showSlide(currentSlideIdx - 1);
    }}
}}

function goToSlide(index) {{
    showSlide(index);
}}

function toggleFullscreen() {{
    const elem = document.querySelector('.slides-container');
    if (!document.fullscreenElement) {{
        elem.requestFullscreen().catch(err => {{
            alert(`Error trying to enable fullscreen: ${{err.message}}`);
        }});
    }} else {{
        document.exitFullscreen();
    }}
}}

document.addEventListener('keydown', (e) => {{
    if (e.key === 'ArrowRight' || e.key === ' ') {{
        nextSlide();
    }} else if (e.key === 'ArrowLeft') {{
        prevSlide();
    }}
}});

document.addEventListener('DOMContentLoaded', () => {{
    showSlide(1);
}});
"""
        with open(os.path.join(dst_folder, "script.js"), "w", encoding="utf-8") as f:
            f.write(js_content)
            
        if cb: cb(total + 2, total + 2, "Listo")


# ═══════════════════════════════════════════════════════════════════════════
#  PALETA DE COLORES
# ═══════════════════════════════════════════════════════════════════════════

class C:
    BG         = "#0a0a18"
    CARD       = "#12122a"
    CARD_H     = "#1a1a3a"
    ACCENT     = "#00d4aa"
    ACCENT_D   = "#009b7d"
    TEXT       = "#e6e6f2"
    TEXT2      = "#7878a0"
    BORDER     = "#22224a"
    RED        = "#ff4466"
    GREEN      = "#00d4aa"


# ═══════════════════════════════════════════════════════════════════════════
#  INTERFAZ GRÁFICA
# ═══════════════════════════════════════════════════════════════════════════

class SignatureWindow(ctk.CTkToplevel):
    def __init__(self, parent, pdf_path, sig_image_path, callback):
        super().__init__(parent)
        self.parent = parent
        self.pdf_path = pdf_path
        self.sig_image_path = sig_image_path
        self.callback = callback
        
        self.title("📍 Colocar Firma Visualmente")
        self.geometry("800x750")
        self.configure(fg_color=C.BG)
        self.transient(parent)
        self.grab_set()
        
        self.doc = fitz.open(pdf_path)
        self.total_pages = len(self.doc)
        self.current_page_idx = 0
        
        self.zoom_factor = 1.0
        self.aspect_ratio = 0.5
        self.sig_width_pt = 120.0
        self.sig_x_pt = 100.0
        self.sig_y_pt = 100.0
        
        if sig_image_path and os.path.exists(sig_image_path):
            try:
                with Image.open(sig_image_path) as img:
                    self.aspect_ratio = img.height / img.width
            except Exception:
                pass
                
        self._build_ui()
        self._render_page()
        
    def _build_ui(self):
        top_bar = ctk.CTkFrame(self, fg_color=C.CARD, corner_radius=10, border_width=1, border_color=C.BORDER)
        top_bar.pack(fill="x", padx=15, pady=10)
        
        ctk.CTkLabel(top_bar, text="Página:", font=ctk.CTkFont("Segoe UI", 12, "bold"), text_color=C.TEXT).pack(side="left", padx=(15, 5))
        
        self.page_var = ctk.StringVar(value="1")
        page_menu = ctk.CTkOptionMenu(
            top_bar, variable=self.page_var,
            values=[str(i+1) for i in range(self.total_pages)],
            command=self._on_page_change,
            fg_color=C.CARD_H, button_color=C.ACCENT_D,
            dropdown_fg_color=C.CARD, dropdown_hover_color=C.CARD_H,
            corner_radius=8, width=70, height=26
        )
        page_menu.pack(side="left", padx=5)
        
        ctk.CTkLabel(top_bar, text=f"de {self.total_pages}", font=ctk.CTkFont("Segoe UI", 12), text_color=C.TEXT2).pack(side="left", padx=(5, 15))
        
        ctk.CTkLabel(top_bar, text="Ancho de Firma (pt):", font=ctk.CTkFont("Segoe UI", 12, "bold"), text_color=C.TEXT).pack(side="left", padx=(30, 5))
        
        self.width_var = ctk.DoubleVar(value=120)
        width_slider = ctk.CTkSlider(
            top_bar, from_=40, to=300, variable=self.width_var,
            command=self._on_width_change,
            button_color=C.ACCENT, button_hover_color=C.ACCENT_D,
            fg_color=C.CARD_H, height=14, width=150
        )
        width_slider.pack(side="left", padx=5)
        
        self.width_label = ctk.CTkLabel(top_bar, text="120 pt", font=ctk.CTkFont("Segoe UI", 12), text_color=C.TEXT2)
        self.width_label.pack(side="left", padx=(5, 15))
        
        self.canvas_frame = ctk.CTkFrame(self, fg_color=C.CARD, corner_radius=12, border_width=1, border_color=C.BORDER)
        self.canvas_frame.pack(fill="both", expand=True, padx=15, pady=(0, 10))
        
        self.canvas = ctk.CTkCanvas(self.canvas_frame, bg="#1a1a3a", highlightthickness=0)
        self.canvas.pack(fill="both", expand=True, padx=5, pady=5)
        
        self.canvas.bind("<Button-1>", self._on_click)
        self.canvas.bind("<B1-Motion>", self._on_drag)
        self.canvas.bind("<ButtonRelease-1>", self._on_release)
        
        bottom_bar = ctk.CTkFrame(self, fg_color="transparent")
        bottom_bar.pack(fill="x", padx=15, pady=10)
        
        self.coord_label = ctk.CTkLabel(bottom_bar, text="Haz clic en la página para ubicar la firma", font=ctk.CTkFont("Segoe UI", 12), text_color=C.TEXT2)
        self.coord_label.pack(side="left", padx=10)
        
        ctk.CTkButton(
            bottom_bar, text="Cancelar",
            font=ctk.CTkFont("Segoe UI", 12, "bold"),
            fg_color=C.CARD_H, hover_color=C.RED, text_color=C.TEXT,
            corner_radius=8, height=32, width=100,
            command=self.destroy
        ).pack(side="right", padx=5)
        
        ctk.CTkButton(
            bottom_bar, text="Confirmar Ubicación",
            font=ctk.CTkFont("Segoe UI", 12, "bold"),
            fg_color=C.ACCENT, hover_color=C.ACCENT_D, text_color=C.BG,
            corner_radius=8, height=32, width=160,
            command=self._confirm
        ).pack(side="right", padx=5)
        
    def _render_page(self):
        page = self.doc[self.current_page_idx]
        self.pdf_w = page.rect.width
        self.pdf_h = page.rect.height
        
        self.fit_h = 550.0
        self.scale = self.fit_h / self.pdf_h
        self.disp_w = int(self.pdf_w * self.scale)
        self.disp_h = int(self.fit_h)
        
        self.canvas.config(width=self.disp_w, height=self.disp_h)
        
        zoom = self.scale
        mat = fitz.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=mat)
        self.page_image = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        
        from PIL import ImageTk
        self.tk_page_image = ImageTk.PhotoImage(self.page_image)
        
        self.canvas.delete("all")
        self.canvas.create_image(0, 0, anchor="nw", image=self.tk_page_image)
        
        self.tk_sig_image = None
        if self.sig_image_path and os.path.exists(self.sig_image_path):
            try:
                sig_img = Image.open(self.sig_image_path).convert("RGBA")
                disp_sig_w = int(self.sig_width_pt * self.scale)
                disp_sig_h = int(disp_sig_w * self.aspect_ratio)
                sig_img = sig_img.resize((max(10, disp_sig_w), max(10, disp_sig_h)), Image.Resampling.LANCEWOOD)
                self.tk_sig_image = ImageTk.PhotoImage(sig_img)
            except Exception:
                pass
                
        self._draw_signature_rect()
        
    def _draw_signature_rect(self):
        self.canvas.delete("sig_rect")
        self.canvas.delete("sig_image")
        
        x = self.sig_x_pt * self.scale
        y = self.sig_y_pt * self.scale
        w = self.sig_width_pt * self.scale
        h = w * self.aspect_ratio
        
        if self.tk_sig_image:
            self.canvas.create_image(x, y, anchor="nw", image=self.tk_sig_image, tags="sig_image")
            self.canvas.create_rectangle(x, y, x + w, y + h, outline="#00d4aa", dash=(4, 4), width=1.5, tags="sig_rect")
        else:
            self.canvas.create_rectangle(x, y, x + w, y + h, fill="#00d4aa", outline="#009b7d", width=2, tags="sig_rect")
            self.canvas.create_text(x + w/2, y + h/2, text="FIRMA", fill="#0a0a18", font=("Segoe UI", 10, "bold"), tags="sig_rect")
            
        self.coord_label.configure(text=f"Posición PDF: Pág. {self.current_page_idx+1} · X: {self.sig_x_pt:.1f} pt · Y: {self.sig_y_pt:.1f} pt · Ancho: {self.sig_width_pt:.0f} pt")

    def _on_page_change(self, val):
        self.current_page_idx = int(val) - 1
        self._render_page()
        
    def _on_width_change(self, val):
        self.sig_width_pt = float(val)
        self.width_label.configure(text=f"{int(self.sig_width_pt)} pt")
        if self.sig_image_path and os.path.exists(self.sig_image_path):
            try:
                sig_img = Image.open(self.sig_image_path).convert("RGBA")
                disp_sig_w = int(self.sig_width_pt * self.scale)
                disp_sig_h = int(disp_sig_w * self.aspect_ratio)
                sig_img = sig_img.resize((max(10, disp_sig_w), max(10, disp_sig_h)), Image.Resampling.LANCEWOOD)
                from PIL import ImageTk
                self.tk_sig_image = ImageTk.PhotoImage(sig_img)
            except Exception:
                pass
        self._draw_signature_rect()
        
    def _on_click(self, event):
        cx, cy = event.x, event.y
        disp_sig_w = self.sig_width_pt * self.scale
        disp_sig_h = disp_sig_w * self.aspect_ratio
        
        self.sig_x_pt = max(0.0, min(self.pdf_w - self.sig_width_pt, (cx - disp_sig_w/2) / self.scale))
        self.sig_y_pt = max(0.0, min(self.pdf_h - (self.sig_width_pt * self.aspect_ratio), (cy - disp_sig_h/2) / self.scale))
        self._draw_signature_rect()
        self.drag_start_x = cx
        self.drag_start_y = cy
        
    def _on_drag(self, event):
        cx, cy = event.x, event.y
        disp_sig_w = self.sig_width_pt * self.scale
        disp_sig_h = disp_sig_w * self.aspect_ratio
        
        self.sig_x_pt = max(0.0, min(self.pdf_w - self.sig_width_pt, (cx - disp_sig_w/2) / self.scale))
        self.sig_y_pt = max(0.0, min(self.pdf_h - (self.sig_width_pt * self.aspect_ratio), (cy - disp_sig_h/2) / self.scale))
        self._draw_signature_rect()
        
    def _on_release(self, event):
        pass
        
    def _confirm(self):
        page_num = self.current_page_idx + 1
        x = self.sig_x_pt
        y = self.sig_y_pt
        width = self.sig_width_pt
        self.doc.close()
        self.callback(page_num, x, y, width)
        self.destroy()


class App(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title(f"{APP_NAME}  ·  Nothing Sense")
        self.geometry("660x680")
        self.minsize(600, 620)
        self.configure(fg_color=C.BG)

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("dark-blue")

        self.input_path: str | None = None
        self.input_type: str | None = None
        self.is_processing = False

        # Variables para Herramientas PDF
        self.tool_input_path: str | None = None
        self.merge_files: list[str] = []

        self._build()

    def _build(self):
        # Contenedor raíz
        root = ctk.CTkFrame(self, fg_color="transparent")
        root.pack(fill="both", expand=True, padx=30, pady=(15, 10))

        # ── Header ───────────────────────────────────────────────────────
        hdr = ctk.CTkFrame(root, fg_color="transparent")
        hdr.pack(fill="x", pady=(0, 4))
        ctk.CTkLabel(hdr, text="◈  NOTHING SENSE",
                     font=ctk.CTkFont("Segoe UI", 11, "bold"),
                     text_color=C.ACCENT).pack(side="left")
        ctk.CTkLabel(hdr, text=f"v{APP_VERSION}",
                     font=ctk.CTkFont("Segoe UI", 10),
                     text_color=C.TEXT2).pack(side="right")

        # ── Título ───────────────────────────────────────────────────────
        ctk.CTkLabel(root, text=APP_NAME,
                     font=ctk.CTkFont("Segoe UI", 24, "bold"),
                     text_color=C.TEXT).pack(anchor="w", pady=(2, 0))
        ctk.CTkLabel(root, text="Conversor y Utilidades PDF todo en uno",
                     font=ctk.CTkFont("Segoe UI", 12),
                     text_color=C.TEXT2).pack(anchor="w", pady=(0, 10))

        # ── Pestañas (Tabview) ───────────────────────────────────────────
        self.tabview = ctk.CTkTabview(
            root, fg_color="transparent",
            segmented_button_fg_color=C.CARD,
            segmented_button_selected_color=C.ACCENT,
            segmented_button_selected_hover_color=C.ACCENT_D,
            segmented_button_unselected_color=C.CARD_H,
            segmented_button_unselected_hover_color=C.CARD,
            text_color=C.TEXT
        )
        self.tabview.pack(fill="both", expand=True, pady=(0, 10))
        
        self.tab_convert = self.tabview.add("Conversor")
        self.tab_tools = self.tabview.add("Herramientas PDF")
        self.tab_viewer = self.tabview.add("Visor")

        self._build_convert_tab(self.tab_convert)
        self._build_tools_tab(self.tab_tools)
        self._build_viewer_tab(self.tab_viewer)

        # ── Progreso y Estado (Fuera del Tabview, siempre visible abajo) ──
        pf = ctk.CTkFrame(root, fg_color="transparent")
        pf.pack(fill="x", side="bottom", pady=(10, 0))
        self.progress = ctk.CTkProgressBar(pf, fg_color=C.CARD,
                                            progress_color=C.ACCENT,
                                            corner_radius=6, height=8)
        self.progress.pack(fill="x")
        self.progress.set(0)
        self.status = ctk.CTkLabel(pf, text="Listo", font=ctk.CTkFont("Segoe UI", 12),
                                    text_color=C.TEXT2)
        self.status.pack(anchor="w", pady=(4, 0))

        # Footer
        ctk.CTkLabel(root,
                     text=f"© 2026 Nothing Sense  ·  OCR y Utilidades Nativa de Windows",
                     font=ctk.CTkFont("Segoe UI", 9),
                     text_color=C.TEXT2).pack(side="bottom", pady=(5, 5))

    # ═══════════════════════════════════════════════════════════════════════════
    #  PESTAÑA: CONVERSOR UNIVERSAL
    # ═══════════════════════════════════════════════════════════════════════════

    def _build_convert_tab(self, parent):
        # Selector de archivo
        self.file_card = ctk.CTkFrame(parent, fg_color=C.CARD, corner_radius=14,
                                       border_width=1, border_color=C.BORDER,
                                       height=100)
        self.file_card.pack(fill="x", pady=(5, 10))
        self.file_card.pack_propagate(False)

        fc = ctk.CTkFrame(self.file_card, fg_color="transparent")
        fc.place(relx=0.5, rely=0.5, anchor="center")

        self.file_icon = ctk.CTkLabel(fc, text="📁", font=ctk.CTkFont(size=26))
        self.file_icon.pack()
        self.file_label = ctk.CTkLabel(fc, text="Selecciona un archivo (clic aquí para buscar)",
                                        font=ctk.CTkFont("Segoe UI", 13),
                                        text_color=C.TEXT2)
        self.file_label.pack(pady=(2, 6))

        # Vincular clics en toda la tarjeta para abrir el selector
        for widget in [self.file_card, fc, self.file_icon, self.file_label]:
            widget.bind("<Button-1>", lambda e: self._pick_file())
            widget.configure(cursor="hand2")

        # Opciones
        opts_card = ctk.CTkFrame(parent, fg_color=C.CARD, corner_radius=14,
                                  border_width=1, border_color=C.BORDER)
        opts_card.pack(fill="x", pady=(0, 10))
        opts = ctk.CTkFrame(opts_card, fg_color="transparent")
        opts.pack(fill="x", padx=18, pady=12)

        def _opt_row(parent, label, var, values):
            row = ctk.CTkFrame(parent, fg_color="transparent")
            row.pack(fill="x", pady=(0, 6))
            ctk.CTkLabel(row, text=label, font=ctk.CTkFont("Segoe UI", 13),
                          text_color=C.TEXT).pack(side="left")
            menu = ctk.CTkOptionMenu(
                row, variable=var, values=values,
                fg_color=C.CARD_H, button_color=C.ACCENT_D,
                button_hover_color=C.ACCENT,
                dropdown_fg_color=C.CARD, dropdown_hover_color=C.CARD_H,
                corner_radius=8, width=180, height=28,
                font=ctk.CTkFont("Segoe UI", 12)
            )
            menu.pack(side="right")
            return row, menu

        self.out_var = ctk.StringVar(value="—")
        self.out_var.trace_add("write", self._update_convert_options)
        self.out_row, self.out_menu = _opt_row(opts, "Convertir a", self.out_var, ["—"])

        # Fila adicional para Modo PDF a Word
        self.pdf_mode_var = ctk.StringVar(value="Conservar Diseño (Layout)")
        self.pdf_mode_row, _ = _opt_row(
            opts, "Modo PDF a Word", self.pdf_mode_var,
            ["Conservar Diseño (Layout)", "Sólo Texto (con OCR)", "Diseño Inteligente (Beta)"]
        )
        self.pdf_mode_row.pack_forget() # Oculto por defecto

        self.lang_var = ctk.StringVar(value="Español")
        self.lang_row, _ = _opt_row(opts, "Idioma OCR", self.lang_var, list(LANG_MAP.keys()))

        self.dpi_var = ctk.StringVar(value="300")
        self.dpi_row, _ = _opt_row(opts, "Calidad (DPI)", self.dpi_var, ["150", "200", "300", "400"])

        # Botón
        self.btn = ctk.CTkButton(parent, text="⚡  CONVERTIR ARCHIVO",
                                  font=ctk.CTkFont("Segoe UI", 14, "bold"),
                                  fg_color=C.ACCENT, text_color=C.BG,
                                  hover_color=C.ACCENT_D,
                                  corner_radius=10, height=42,
                                  command=self._start)
        self.btn.pack(fill="x", pady=(5, 0))

        # Panel de Historial de conversiones
        self.hist_card = ctk.CTkFrame(parent, fg_color=C.CARD, corner_radius=14,
                                       border_width=1, border_color=C.BORDER)
        self.hist_card.pack(fill="both", expand=True, pady=(10, 0))
        
        ctk.CTkLabel(self.hist_card, text="📜  Conversiones Recientes",
                      font=ctk.CTkFont("Segoe UI", 12, "bold"),
                      text_color=C.TEXT).pack(anchor="w", padx=15, pady=(8, 4))
        
        self.hist_scroll = ctk.CTkScrollableFrame(self.hist_card, fg_color="transparent", height=85)
        self.hist_scroll.pack(fill="both", expand=True, padx=10, pady=(0, 8))
        
        self.history = []
        self._update_history_ui()

    # ═══════════════════════════════════════════════════════════════════════════
    #  PESTAÑA: HERRAMIENTAS PDF (ILovePDF)
    # ═══════════════════════════════════════════════════════════════════════════

    def _build_tools_tab(self, parent):
        # Selector de herramienta superior
        tool_sel = ctk.CTkFrame(parent, fg_color="transparent")
        tool_sel.pack(fill="x", pady=(5, 10))
        ctk.CTkLabel(tool_sel, text="Seleccionar herramienta:",
                     font=ctk.CTkFont("Segoe UI", 13, "bold"),
                     text_color=C.TEXT).pack(side="left")
        
        self.tool_var = ctk.StringVar(value="Combinar PDFs")
        self.tool_var.trace_add("write", lambda *args: self._on_tool_change(self.tool_var.get()))
        
        tools_list = [
            "Combinar PDFs", "Dividir PDF", "Comprimir PDF", 
            "Rotar PDF", "Proteger PDF", "Desproteger PDF", 
            "Marca de Agua", "Numerar Páginas", "Firmar PDF",
            "Eliminar Páginas", "Extraer Imágenes"
        ]
        ctk.CTkOptionMenu(
            tool_sel, variable=self.tool_var, values=tools_list,
            fg_color=C.CARD, button_color=C.ACCENT_D,
            button_hover_color=C.ACCENT,
            dropdown_fg_color=C.CARD, dropdown_hover_color=C.CARD_H,
            corner_radius=8, width=220, height=30,
            font=ctk.CTkFont("Segoe UI", 12, "bold")
        ).pack(side="right")

        # Selector de Archivo(s) para Herramientas
        self.tool_file_card = ctk.CTkFrame(parent, fg_color=C.CARD, corner_radius=14,
                                            border_width=1, border_color=C.BORDER,
                                            height=140)
        self.tool_file_card.pack(fill="x", pady=(0, 10))
        
        tfc = ctk.CTkFrame(self.tool_file_card, fg_color="transparent")
        tfc.pack(fill="both", expand=True, padx=15, pady=10)
        
        self.tool_file_label = ctk.CTkLabel(tfc, text="Seleccionar archivos PDF para combinar",
                                             font=ctk.CTkFont("Segoe UI", 12, "bold"),
                                             text_color=C.TEXT2)
        self.tool_file_label.pack()
        
        btn_row = ctk.CTkFrame(tfc, fg_color="transparent")
        btn_row.pack(pady=4)
        
        self.tool_add_btn = ctk.CTkButton(btn_row, text="Añadir PDFs",
                                           font=ctk.CTkFont("Segoe UI", 11, "bold"),
                                           fg_color=C.ACCENT, text_color=C.BG,
                                           hover_color=C.ACCENT_D,
                                           corner_radius=6, height=26, width=120,
                                           command=self._pick_tool_files)
        self.tool_add_btn.pack(side="left", padx=5)
        
        self.tool_clear_btn = ctk.CTkButton(btn_row, text="Limpiar",
                                             font=ctk.CTkFont("Segoe UI", 11, "bold"),
                                             fg_color=C.CARD_H, text_color=C.TEXT,
                                             hover_color=C.RED,
                                             corner_radius=6, height=26, width=80,
                                             command=self._clear_tool_files)
        self.tool_clear_btn.pack(side="left", padx=5)

        # Contenedor para vista de un solo archivo (desactivado para Combinar)
        self.tool_single_file_label = ctk.CTkLabel(tfc, text="Ningún archivo seleccionado",
                                                    font=ctk.CTkFont("Segoe UI", 12),
                                                    text_color=C.TEXT2)

        # Vincular clics en toda la tarjeta para abrir el selector
        for widget in [self.tool_file_card, tfc, self.tool_file_label, self.tool_single_file_label]:
            widget.bind("<Button-1>", lambda e: self._pick_tool_files())
            widget.configure(cursor="hand2")
        # Contenedor para fusionar (Scroll)
        self.tool_merge_scroll = ctk.CTkScrollableFrame(tfc, fg_color=C.CARD_H,
                                                         corner_radius=8, height=55)
        self.tool_merge_scroll.pack(fill="both", expand=True, pady=(6, 0))

        # Panel de Opciones dinámicas para Herramientas
        self.tool_opts_card = ctk.CTkFrame(parent, fg_color=C.CARD, corner_radius=14,
                                            border_width=1, border_color=C.BORDER)
        self.tool_opts_card.pack(fill="x", pady=(0, 10))
        
        self.tool_options_frame = ctk.CTkFrame(self.tool_opts_card, fg_color="transparent")
        self.tool_options_frame.pack(fill="x", padx=18, pady=12)

        # Definir los subframes de opciones para cada herramienta
        self.tool_frames = {}
        self._build_tool_option_frames()

        # Botón de ejecución
        self.tool_btn = ctk.CTkButton(parent, text="⚡  EJECUTAR HERRAMIENTA",
                                       font=ctk.CTkFont("Segoe UI", 14, "bold"),
                                       fg_color=C.ACCENT, text_color=C.BG,
                                       hover_color=C.ACCENT_D,
                                       corner_radius=10, height=42,
                                       command=self._start_tool)
        self.tool_btn.pack(fill="x", pady=(2, 0))
        
        # Inicialización
        self._on_tool_change("Combinar PDFs")

    def _build_tool_option_frames(self):
        def _row(parent, label):
            row = ctk.CTkFrame(parent, fg_color="transparent")
            row.pack(fill="x", pady=4)
            ctk.CTkLabel(row, text=label, font=ctk.CTkFont("Segoe UI", 12),
                          text_color=C.TEXT).pack(side="left")
            return row

        # 1. Combinar
        f_merge = ctk.CTkFrame(self.tool_options_frame, fg_color="transparent")
        ctk.CTkLabel(f_merge, text="Los PDFs seleccionados se unirán en el orden de la lista.",
                     font=ctk.CTkFont("Segoe UI", 12), text_color=C.TEXT2).pack(anchor="w")
        self.tool_frames["Combinar PDFs"] = f_merge

        # 2. Dividir
        f_split = ctk.CTkFrame(self.tool_options_frame, fg_color="transparent")
        self.split_mode_var = ctk.StringVar(value="Separar páginas")
        r_row = _row(f_split, "Método:")
        ctk.CTkRadioButton(r_row, text="Separar todas las páginas", variable=self.split_mode_var,
                           value="Separar páginas", font=ctk.CTkFont("Segoe UI", 11),
                           fg_color=C.ACCENT, hover_color=C.ACCENT_D,
                           command=self._update_split_ui).pack(side="left", padx=10)
        ctk.CTkRadioButton(r_row, text="Extraer rango de páginas", variable=self.split_mode_var,
                           value="Extraer rango", font=ctk.CTkFont("Segoe UI", 11),
                           fg_color=C.ACCENT, hover_color=C.ACCENT_D,
                           command=self._update_split_ui).pack(side="left", padx=10)
        
        self.split_range_row = _row(f_split, "Rango de páginas:")
        self.split_range_entry = ctk.CTkEntry(self.split_range_row, placeholder_text="ej. 1-3, 5, 8-10",
                                               fg_color=C.CARD_H, border_color=C.BORDER,
                                               corner_radius=8, width=180, height=28)
        self.split_range_entry.pack(side="right")
        self.tool_frames["Dividir PDF"] = f_split

        # 3. Comprimir
        f_compress = ctk.CTkFrame(self.tool_options_frame, fg_color="transparent")
        ctk.CTkLabel(f_compress, text="Optimiza la estructura interna del PDF para reducir el tamaño del archivo.",
                     font=ctk.CTkFont("Segoe UI", 12), text_color=C.TEXT2).pack(anchor="w")
        self.tool_frames["Comprimir PDF"] = f_compress

        # 4. Rotar
        f_rotate = ctk.CTkFrame(self.tool_options_frame, fg_color="transparent")
        self.rotate_angle_var = ctk.StringVar(value="90° a la derecha")
        rot_row = _row(f_rotate, "Ángulo de rotación:")
        ctk.CTkOptionMenu(rot_row, variable=self.rotate_angle_var,
                           values=["90° a la derecha", "180°", "270° a la izquierda"],
                           fg_color=C.CARD_H, button_color=C.ACCENT_D,
                           corner_radius=8, width=180, height=28).pack(side="right")
        self.tool_frames["Rotar PDF"] = f_rotate

        # 5. Proteger
        f_protect = ctk.CTkFrame(self.tool_options_frame, fg_color="transparent")
        prot_row = _row(f_protect, "Establecer contraseña:")
        self.protect_password_entry = ctk.CTkEntry(prot_row, show="*", fg_color=C.CARD_H,
                                                    border_color=C.BORDER, corner_radius=8,
                                                    width=180, height=28)
        self.protect_password_entry.pack(side="right")
        self.tool_frames["Proteger PDF"] = f_protect

        # 6. Desproteger
        f_unlock = ctk.CTkFrame(self.tool_options_frame, fg_color="transparent")
        unl_row = _row(f_unlock, "Contraseña actual del PDF:")
        self.unlock_password_entry = ctk.CTkEntry(unl_row, show="*", fg_color=C.CARD_H,
                                                   border_color=C.BORDER, corner_radius=8,
                                                   width=180, height=28)
        self.unlock_password_entry.pack(side="right")
        self.tool_frames["Desproteger PDF"] = f_unlock

        # 7. Marca de Agua
        f_watermark = ctk.CTkFrame(self.tool_options_frame, fg_color="transparent")
        w_row1 = _row(f_watermark, "Texto de la marca:")
        self.watermark_text_entry = ctk.CTkEntry(w_row1, placeholder_text="CONFIDENCIAL",
                                                  fg_color=C.CARD_H, border_color=C.BORDER,
                                                  corner_radius=8, width=180, height=28)
        self.watermark_text_entry.pack(side="right")
        
        w_row2 = _row(f_watermark, "Opacidad:")
        self.watermark_opacity_var = ctk.StringVar(value="30%")
        ctk.CTkOptionMenu(w_row2, variable=self.watermark_opacity_var,
                           values=["10%", "20%", "30%", "40%", "50%", "70%"],
                           fg_color=C.CARD_H, button_color=C.ACCENT_D,
                           corner_radius=8, width=180, height=28).pack(side="right")

        w_row3 = _row(f_watermark, "Tamaño letra:")
        self.watermark_size_var = ctk.StringVar(value="36")
        ctk.CTkOptionMenu(w_row3, variable=self.watermark_size_var,
                           values=["24", "30", "36", "44", "54", "72"],
                           fg_color=C.CARD_H, button_color=C.ACCENT_D,
                           corner_radius=8, width=180, height=28).pack(side="right")
        self.tool_frames["Marca de Agua"] = f_watermark

        # 8. Numerar Páginas
        f_number = ctk.CTkFrame(self.tool_options_frame, fg_color="transparent")
        n_row1 = _row(f_number, "Posición:")
        self.number_position_var = ctk.StringVar(value="Abajo Derecha")
        ctk.CTkOptionMenu(n_row1, variable=self.number_position_var,
                           values=["Abajo Derecha", "Abajo Centro", "Abajo Izquierda", 
                                   "Arriba Derecha", "Arriba Centro", "Arriba Izquierda"],
                           fg_color=C.CARD_H, button_color=C.ACCENT_D,
                           corner_radius=8, width=180, height=28).pack(side="right")
        
        n_row2 = _row(f_number, "Formato:")
        self.number_format_entry = ctk.CTkEntry(n_row2, fg_color=C.CARD_H, border_color=C.BORDER,
                                                 corner_radius=8, width=180, height=28)
        self.number_format_entry.insert(0, "Pág. {n} de {total}")
        self.number_format_entry.pack(side="right")
        self.tool_frames["Numerar Páginas"] = f_number

        # 9. Firmar PDF
        f_sign = ctk.CTkFrame(self.tool_options_frame, fg_color="transparent")
        
        # Tipo de firma (Imagen o Texto)
        s_mode_row = _row(f_sign, "Tipo de Firma:")
        self.sign_mode_var = ctk.StringVar(value="Imagen")
        
        def _toggle_sign_mode(*args):
            mode = self.sign_mode_var.get()
            if mode == "Imagen":
                s_row_img.pack(fill="x", pady=4)
                s_row_txt.pack_forget()
            else:
                s_row_img.pack_forget()
                s_row_txt.pack(fill="x", pady=4)
                
        self.sign_mode_menu = ctk.CTkOptionMenu(
            s_mode_row, variable=self.sign_mode_var,
            values=["Imagen", "Texto"],
            command=_toggle_sign_mode,
            fg_color=C.CARD_H, button_color=C.ACCENT_D,
            corner_radius=8, width=180, height=28
        )
        self.sign_mode_menu.pack(side="right")
        
        # Fila para cargar imagen de firma
        s_row_img = _row(f_sign, "Imagen de la firma:")
        self.sign_img_var = ctk.StringVar(value="Ninguna seleccionada")
        self.sign_lbl = ctk.CTkLabel(s_row_img, textvariable=self.sign_img_var, font=ctk.CTkFont("Segoe UI", 11), text_color=C.TEXT2)
        self.sign_lbl.pack(side="left", padx=(10, 0))
        
        def _pick_sign_img():
            path = filedialog.askopenfilename(
                title="Seleccionar imagen de la firma",
                filetypes=[("Imágenes", "*.png;*.jpg;*.jpeg")]
            )
            if path:
                self.sign_img_path = path
                self.sign_img_var.set(os.path.basename(path))
            
        self.sign_img_path = None
        ctk.CTkButton(s_row_img, text="Seleccionar...",
                       font=ctk.CTkFont("Segoe UI", 11, "bold"),
                       fg_color=C.ACCENT, text_color=C.BG,
                       hover_color=C.ACCENT_D,
                       corner_radius=6, height=26, width=100,
                       command=_pick_sign_img).pack(side="right")
                       
        # Fila para escribir firma de texto
        s_row_txt = _row(f_sign, "Texto de la firma:")
        self.sign_text_entry = ctk.CTkEntry(s_row_txt, placeholder_text="Escribe tu nombre aquí",
                                             fg_color=C.CARD_H, border_color=C.BORDER,
                                             corner_radius=8, width=180, height=28)
        self.sign_text_entry.pack(side="right")
        s_row_txt.pack_forget() # Ocultar inicialmente
        
        s_row2 = _row(f_sign, "Posición:")
        self.sign_pos_var = ctk.StringVar(value="Abajo Derecha")
        
        def _open_visual_placer():
            if not self.tool_input_path:
                messagebox.showwarning("Aviso", "Selecciona primero un archivo PDF de origen.")
                return
            if not self._prepare_text_signature():
                return
            win = SignatureWindow(self, self.tool_input_path, self.sign_img_path, self._on_visual_signature_selected)
            
        btn_visual = ctk.CTkButton(
            s_row2, text="📍 Ubicación Visual...",
            font=ctk.CTkFont("Segoe UI", 11, "bold"),
            fg_color=C.ACCENT, text_color=C.BG,
            hover_color=C.ACCENT_D,
            corner_radius=6, height=26, width=120,
            command=_open_visual_placer
        )
        btn_visual.pack(side="right", padx=(5, 0))
        
        self.sign_pos_menu = ctk.CTkOptionMenu(
            s_row2, variable=self.sign_pos_var,
            values=["Abajo Derecha", "Abajo Centro", "Abajo Izquierda", 
                    "Arriba Derecha", "Arriba Centro", "Arriba Izquierda", "Centro"],
            fg_color=C.CARD_H, button_color=C.ACCENT_D,
            corner_radius=8, width=140, height=28
        )
        self.sign_pos_menu.pack(side="right")
        
        s_row3 = _row(f_sign, "Página:")
        self.sign_page_entry = ctk.CTkEntry(s_row3, fg_color=C.CARD_H, border_color=C.BORDER,
                                             corner_radius=8, width=180, height=28)
        self.sign_page_entry.insert(0, "1")
        self.sign_page_entry.pack(side="right")

        s_row4 = _row(f_sign, "Ancho de la firma (pt):")
        self.sign_width_entry = ctk.CTkEntry(s_row4, fg_color=C.CARD_H, border_color=C.BORDER,
                                              corner_radius=8, width=180, height=28)
        self.sign_width_entry.insert(0, "120")
        self.sign_width_entry.pack(side="right")

        self.tool_frames["Firmar PDF"] = f_sign

        # 10. Eliminar Páginas
        f_delete = ctk.CTkFrame(self.tool_options_frame, fg_color="transparent")
        del_row = _row(f_delete, "Páginas a eliminar:")
        self.delete_pages_entry = ctk.CTkEntry(del_row, placeholder_text="ej. 2, 4-6",
                                                fg_color=C.CARD_H, border_color=C.BORDER,
                                                corner_radius=8, width=180, height=28)
        self.delete_pages_entry.pack(side="right")
        self.tool_frames["Eliminar Páginas"] = f_delete

        # 11. Extraer Imágenes
        f_extract = ctk.CTkFrame(self.tool_options_frame, fg_color="transparent")
        ctk.CTkLabel(f_extract, text="Extrae todas las imágenes contenidas en el PDF y las guarda en la carpeta seleccionada.",
                     font=ctk.CTkFont("Segoe UI", 12), text_color=C.TEXT2).pack(anchor="w")
        self.tool_frames["Extraer Imágenes"] = f_extract

    def _update_split_ui(self):
        if self.split_mode_var.get() == "Separar páginas":
            self.split_range_row.pack_forget()
        else:
            self.split_range_row.pack(fill="x", pady=4)

    def _prepare_text_signature(self) -> bool:
        """Genera una firma temporal en base al texto y guarda su ruta en self.sign_img_path."""
        if self.sign_mode_var.get() == "Texto":
            text = self.sign_text_entry.get().strip()
            if not text:
                messagebox.showwarning("Aviso", "Por favor, escribe el texto de la firma.")
                return False
            
            try:
                path = self._render_text_signature(text)
                self.sign_img_path = path
                return True
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo generar la firma de texto: {e}")
                return False
        else:
            if not self.sign_img_path or not os.path.exists(self.sign_img_path):
                messagebox.showwarning("Aviso", "Por favor, selecciona una imagen de firma primero.")
                return False
            return True

    def _render_text_signature(self, text: str) -> str:
        """Renderiza la firma de texto con una fuente cursiva y la guarda como PNG temporal."""
        if hasattr(self, "temp_sig_path") and self.temp_sig_path and os.path.exists(self.temp_sig_path):
            try:
                os.remove(self.temp_sig_path)
            except Exception:
                pass
                
        # Buscar fuente manuscrita instalada en Windows
        font_candidates = [
            "segoesc.ttf",      # Segoe Script
            "lhandw.ttf",       # Lucida Handwriting
            "Inkfree.ttf",      # Ink Free
            "comic.ttf",        # Comic Sans
            "arial.ttf"
        ]
        font_dir = os.path.join(os.environ.get("SystemRoot", "C:\\Windows"), "Fonts")
        font = None
        for name in font_candidates:
            p = os.path.join(font_dir, name)
            if os.path.exists(p):
                try:
                    font = ImageFont.truetype(p, 64)
                    break
                except Exception:
                    pass
        if not font:
            font = ImageFont.load_default()
            
        try:
            bbox = font.getbbox(text)
            text_w = bbox[2] - bbox[0]
            text_h = bbox[3] - bbox[1]
            offset_x = bbox[0]
            offset_y = bbox[1]
        except AttributeError:
            text_w, text_h = font.getsize(text)
            offset_x, offset_y = 0, 0
            
        padding_x = 15
        padding_y = 10
        img_w = max(50, text_w + padding_x * 2)
        img_h = max(30, text_h + padding_y * 2)
        
        img = Image.new("RGBA", (img_w, img_h), (255, 255, 255, 0))
        draw = ImageDraw.Draw(img)
        
        # Color azul de bolígrafo de firma tradicional (#0c2461)
        draw.text((padding_x - offset_x, padding_y - offset_y), text, fill=(12, 36, 97, 255), font=font)
        
        temp_dir = tempfile.gettempdir()
        temp_path = os.path.join(temp_dir, f"temp_sig_{os.getpid()}_{int(time.time())}.png")
        img.save(temp_path, "PNG")
        self.temp_sig_path = temp_path
        return temp_path

    def _on_visual_signature_selected(self, page_num, x, y, width):
        self.sign_page_entry.delete(0, "end")
        self.sign_page_entry.insert(0, str(page_num))
        
        self.sign_width_entry.delete(0, "end")
        self.sign_width_entry.insert(0, f"{int(width)}")
        
        pos_str = f"custom:{x:.2f},{y:.2f}"
        current_values = self.sign_pos_menu.cget("values")
        if pos_str not in current_values:
            new_values = list(current_values) + [pos_str]
            self.sign_pos_menu.configure(values=new_values)
        self.sign_pos_var.set(pos_str)

    def _build_viewer_tab(self, parent):
        self.view_pdf = None
        self.view_page_idx = 0
        self.view_zoom = 1.0
        self.view_file_path = None
        self.view_file_type = None
        
        ctrl_bar = ctk.CTkFrame(parent, fg_color="transparent")
        ctrl_bar.pack(fill="x", pady=(5, 10))
        
        ctk.CTkButton(
            ctrl_bar, text="📂 Abrir Archivo",
            font=ctk.CTkFont("Segoe UI", 11, "bold"),
            fg_color=C.ACCENT, hover_color=C.ACCENT_D, text_color=C.BG,
            corner_radius=8, height=30, width=120,
            command=self._pick_viewer_file
        ).pack(side="left")
        
        self.view_nav_frame = ctk.CTkFrame(ctrl_bar, fg_color="transparent")
        self.view_nav_frame.pack(side="left", padx=15)
        
        self.view_prev_btn = ctk.CTkButton(
            self.view_nav_frame, text="◀",
            font=ctk.CTkFont(size=11, weight="bold"),
            fg_color=C.CARD, hover_color=C.CARD_H, text_color=C.TEXT,
            corner_radius=6, height=26, width=32,
            command=self._viewer_prev_page
        )
        self.view_prev_btn.pack(side="left")
        
        self.view_page_label = ctk.CTkLabel(
            self.view_nav_frame, text="Página 0 de 0",
            font=ctk.CTkFont("Segoe UI", 12), text_color=C.TEXT
        )
        self.view_page_label.pack(side="left", padx=10)
        
        self.view_next_btn = ctk.CTkButton(
            self.view_nav_frame, text="▶",
            font=ctk.CTkFont(size=11, weight="bold"),
            fg_color=C.CARD, hover_color=C.CARD_H, text_color=C.TEXT,
            corner_radius=6, height=26, width=32,
            command=self._viewer_next_page
        )
        self.view_next_btn.pack(side="left")
        
        self.view_zoom_frame = ctk.CTkFrame(ctrl_bar, fg_color="transparent")
        self.view_zoom_frame.pack(side="left", padx=10)
        
        ctk.CTkButton(
            self.view_zoom_frame, text="🔍-",
            font=ctk.CTkFont(size=10, weight="bold"),
            fg_color=C.CARD, hover_color=C.CARD_H, text_color=C.TEXT,
            corner_radius=6, height=26, width=32,
            command=self._viewer_zoom_out
        ).pack(side="left")
        
        self.view_zoom_label = ctk.CTkLabel(
            self.view_zoom_frame, text="100%",
            font=ctk.CTkFont("Segoe UI", 11), text_color=C.TEXT2
        )
        self.view_zoom_label.pack(side="left", padx=8)
        
        ctk.CTkButton(
            self.view_zoom_frame, text="🔍+",
            font=ctk.CTkFont(size=10, weight="bold"),
            fg_color=C.CARD, hover_color=C.CARD_H, text_color=C.TEXT,
            corner_radius=6, height=26, width=32,
            command=self._viewer_zoom_in
        ).pack(side="left")
        
        self.view_search_frame = ctk.CTkFrame(ctrl_bar, fg_color="transparent")
        self.view_search_frame.pack(side="right")
        
        self.view_search_entry = ctk.CTkEntry(
            self.view_search_frame, placeholder_text="Buscar texto...",
            fg_color=C.CARD, border_color=C.BORDER,
            corner_radius=8, width=160, height=28
        )
        self.view_search_entry.pack(side="left", padx=5)
        self.view_search_entry.bind("<Return>", lambda e: self._render_viewer_page())
        
        ctk.CTkButton(
            self.view_search_frame, text="Buscar",
            font=ctk.CTkFont("Segoe UI", 11, "bold"),
            fg_color=C.CARD_H, hover_color=C.ACCENT, text_color=C.TEXT,
            corner_radius=8, height=28, width=70,
            command=self._render_viewer_page
        ).pack(side="left")

        self.viewer_content_card = ctk.CTkFrame(parent, fg_color=C.CARD, corner_radius=14,
                                                 border_width=1, border_color=C.BORDER)
        self.viewer_content_card.pack(fill="both", expand=True)
        
        self.viewer_welcome_label = ctk.CTkLabel(
            self.viewer_content_card, text="Carga un archivo para comenzar a visualizarlo\nFormatos soportados: PDF, Imagen (PNG, JPG, WEBP, BMP, TIFF) y Texto (.txt, .log, etc.)",
            font=ctk.CTkFont("Segoe UI", 13), text_color=C.TEXT2
        )
        self.viewer_welcome_label.place(relx=0.5, rely=0.5, anchor="center")
        
        self.viewer_scroll = ctk.CTkScrollableFrame(self.viewer_content_card, fg_color="transparent")
        
        self.viewer_display_label = ctk.CTkLabel(self.viewer_scroll, text="")
        self.viewer_display_label.pack(expand=True, pady=10)
        
        self.viewer_text_box = ctk.CTkTextbox(
            self.viewer_content_card, fg_color="transparent",
            text_color=C.TEXT, font=ctk.CTkFont("Consolas", 12),
            wrap="word", state="disabled"
        )
        
        self.view_nav_frame.pack_forget()
        self.view_zoom_frame.pack_forget()
        self.view_search_frame.pack_forget()

    def _pick_viewer_file(self):
        path = filedialog.askopenfilename(
            title="Seleccionar archivo para visualizar",
            filetypes=[
                ("Todos los soportados", "*.pdf;*.jpg;*.jpeg;*.png;*.webp;*.bmp;*.tiff;*.txt;*.log;*.py;*.ini;*.json"),
                ("PDF", "*.pdf"),
                ("Imágenes", "*.jpg;*.jpeg;*.png;*.webp;*.bmp;*.tiff"),
                ("Archivos de texto", "*.txt;*.log;*.py;*.ini;*.json;*.md")
            ]
        )
        if not path:
            return
        self._load_viewer_file(path)
        
    def _load_viewer_file(self, path):
        if self.view_pdf:
            self.view_pdf.close()
            self.view_pdf = None
            
        self.view_file_path = path
        self.view_page_idx = 0
        self.view_zoom = 1.0
        self.view_zoom_label.configure(text="100%")
        self.view_search_entry.delete(0, "end")
        
        self.viewer_welcome_label.place_forget()
        self.viewer_scroll.pack_forget()
        self.viewer_text_box.pack_forget()
        
        self.view_nav_frame.pack_forget()
        self.view_zoom_frame.pack_forget()
        self.view_search_frame.pack_forget()
        
        ext = Path(path).suffix.lower()
        if ext == ".pdf":
            self.view_file_type = "PDF"
            try:
                self.view_pdf = fitz.open(path)
                self.view_nav_frame.pack(side="left", padx=15)
                self.view_zoom_frame.pack(side="left", padx=10)
                self.view_search_frame.pack(side="right")
                self.viewer_scroll.pack(fill="both", expand=True, padx=5, pady=5)
                self._render_viewer_page()
            except Exception as e:
                messagebox.showerror("Error al abrir PDF", f"No se pudo cargar el archivo PDF:\n{e}")
                self._reset_viewer()
                
        elif ext in (".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tiff"):
            self.view_file_type = "Imagen"
            self.view_zoom_frame.pack(side="left", padx=10)
            self.viewer_scroll.pack(fill="both", expand=True, padx=5, pady=5)
            self._render_viewer_image()
            
        else:
            self.view_file_type = "Texto"
            self.viewer_text_box.pack(fill="both", expand=True, padx=10, pady=10)
            try:
                with open(path, "r", encoding="utf-8", errors="ignore") as f:
                    content = f.read()
                self.viewer_text_box.configure(state="normal")
                self.viewer_text_box.delete("0.0", "end")
                self.viewer_text_box.insert("0.0", content)
                self.viewer_text_box.configure(state="disabled")
            except Exception as e:
                messagebox.showerror("Error al abrir archivo", f"No se pudo leer el archivo de texto:\n{e}")
                self._reset_viewer()

    def _reset_viewer(self):
        self.viewer_welcome_label.place(relx=0.5, rely=0.5, anchor="center")
        self.viewer_scroll.pack_forget()
        self.viewer_text_box.pack_forget()
        self.view_nav_frame.pack_forget()
        self.view_zoom_frame.pack_forget()
        self.view_search_frame.pack_forget()
        self.view_file_path = None
        self.view_file_type = None

    def _render_viewer_page(self):
        if not self.view_pdf:
            return
            
        page = self.view_pdf[self.view_page_idx]
        
        term = self.view_search_entry.get().strip()
        highlighted_rects = []
        if term:
            rects = page.search_for(term)
            for r in rects:
                annot = page.add_highlight_annot(r)
                highlighted_rects.append(annot)
                
        zoom = self.view_zoom * (108 / 72)
        mat = fitz.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=mat)
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        
        for annot in highlighted_rects:
            page.delete_annot(annot)
            
        logical_w = pix.width / zoom * self.view_zoom
        logical_h = pix.height / zoom * self.view_zoom
        self.view_img = ctk.CTkImage(light_image=img, size=(logical_w, logical_h))
        
        self.viewer_display_label.configure(image=self.view_img, text="")
        self.view_page_label.configure(text=f"Pág. {self.view_page_idx+1} de {len(self.view_pdf)}")
        
        self.view_prev_btn.configure(state="normal" if self.view_page_idx > 0 else "disabled")
        self.view_next_btn.configure(state="normal" if self.view_page_idx < len(self.view_pdf) - 1 else "disabled")

    def _render_viewer_image(self):
        if not self.view_file_path:
            return
            
        try:
            img = Image.open(self.view_file_path)
            w, h = img.size
            zoom_w = int(w * self.view_zoom)
            zoom_h = int(h * self.view_zoom)
            
            if zoom_w > 4000 or zoom_h > 4000:
                zoom_w = 4000
                zoom_h = int(4000 * (h/w))
                
            self.view_img = ctk.CTkImage(light_image=img, size=(zoom_w, zoom_h))
            self.viewer_display_label.configure(image=self.view_img, text="")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo cargar la imagen:\n{e}")
            self._reset_viewer()

    def _viewer_prev_page(self):
        if self.view_page_idx > 0:
            self.view_page_idx -= 1
            self._render_viewer_page()
            
    def _viewer_next_page(self):
        if self.view_pdf and self.view_page_idx < len(self.view_pdf) - 1:
            self.view_page_idx += 1
            self._render_viewer_page()
            
    def _viewer_zoom_in(self):
        if self.view_zoom < 3.0:
            self.view_zoom += 0.2
            self.view_zoom_label.configure(text=f"{int(self.view_zoom*100)}%")
            if self.view_file_type == "PDF":
                self._render_viewer_page()
            elif self.view_file_type == "Imagen":
                self._render_viewer_image()
                
    def _viewer_zoom_out(self):
        if self.view_zoom > 0.4:
            self.view_zoom -= 0.2
            self.view_zoom_label.configure(text=f"{int(self.view_zoom*100)}%")
            if self.view_file_type == "PDF":
                self._render_viewer_page()
            elif self.view_file_type == "Imagen":
                self._render_viewer_image()

    # ── Manejo de Archivos para Herramientas ─────────────────────────────

    def _pick_tool_files(self):
        tool = self.tool_var.get()
        if tool == "Combinar PDFs":
            paths = filedialog.askopenfilenames(
                title="Seleccionar archivos PDF para combinar",
                filetypes=[("PDF", "*.pdf")]
            )
            if not paths:
                return
            for p in paths:
                if p not in self.merge_files:
                    self.merge_files.append(p)
            self._update_merge_list()
        else:
            path = filedialog.askopenfilename(
                title="Seleccionar archivo PDF de origen",
                filetypes=[("PDF", "*.pdf")]
            )
            if not path:
                return
            self.tool_input_path = path
            name = Path(path).name
            if len(name) > 48:
                name = name[:45] + "…"
            self.tool_single_file_label.configure(
                text=f"📄 {name}",
                text_color=C.TEXT
            )
            self.tool_file_card.configure(border_color=C.ACCENT)

    def _clear_tool_files(self):
        tool = self.tool_var.get()
        if tool == "Combinar PDFs":
            self.merge_files.clear()
            self._update_merge_list()
        else:
            self.tool_input_path = None
            self.tool_single_file_label.configure(
                text="Ningún archivo seleccionado",
                text_color=C.TEXT2
            )
            self.tool_file_card.configure(border_color=C.BORDER)

    def _update_merge_list(self):
        # Limpiar scrollframe
        for widget in self.tool_merge_scroll.winfo_children():
            widget.destroy()
        
        if not self.merge_files:
            ctk.CTkLabel(self.tool_merge_scroll, text="Lista vacía",
                         font=ctk.CTkFont("Segoe UI", 11),
                         text_color=C.TEXT2).pack(anchor="w", padx=10, pady=2)
            self.tool_file_card.configure(border_color=C.BORDER)
            return

        self.tool_file_card.configure(border_color=C.ACCENT)
        for idx, path in enumerate(self.merge_files):
            row = ctk.CTkFrame(self.tool_merge_scroll, fg_color="transparent")
            row.pack(fill="x", pady=1)
            
            name = Path(path).name
            if len(name) > 52:
                name = name[:49] + "…"
            
            ctk.CTkLabel(row, text=f"{idx+1}.  {name}",
                         font=ctk.CTkFont("Segoe UI", 11),
                         text_color=C.TEXT).pack(side="left", padx=5)
            
            # Botón eliminar individual
            btn_del = ctk.CTkButton(row, text="✕", fg_color="transparent",
                                     hover_color=C.RED, text_color=C.TEXT2,
                                     width=20, height=20, corner_radius=4,
                                     font=ctk.CTkFont(size=9, weight="bold"),
                                     command=lambda p=path: self._remove_merge_file(p))
            btn_del.pack(side="right", padx=5)

    def _remove_merge_file(self, path):
        if path in self.merge_files:
            self.merge_files.remove(path)
            self._update_merge_list()

    def _on_tool_change(self, choice):
        # Ocultar todos
        for f in self.tool_frames.values():
            f.pack_forget()
        
        # Mostrar activo
        if choice in self.tool_frames:
            self.tool_frames[choice].pack(fill="x", pady=2)
        
        # Reconfigurar UI de archivos
        if choice == "Combinar PDFs":
            self.tool_file_label.configure(text="Seleccionar archivos PDF para combinar")
            self.tool_add_btn.configure(text="Añadir PDFs")
            self.tool_clear_btn.pack(side="left", padx=5)
            self.tool_single_file_label.pack_forget()
            self.tool_merge_scroll.pack(fill="both", expand=True, pady=(6, 0))
            self._update_merge_list()
        else:
            self.tool_file_label.configure(text="Seleccionar archivo PDF de origen")
            self.tool_add_btn.configure(text="Seleccionar PDF")
            self.tool_clear_btn.pack_forget()
            self.tool_merge_scroll.pack_forget()
            self.tool_single_file_label.pack(pady=(10, 0))
            if self.tool_input_path:
                name = Path(self.tool_input_path).name
                if len(name) > 48:
                    name = name[:45] + "…"
                self.tool_single_file_label.configure(
                    text=f"📄 {name}",
                    text_color=C.TEXT
                )
                self.tool_file_card.configure(border_color=C.ACCENT)
            else:
                self.tool_single_file_label.configure(
                    text="Ningún archivo seleccionado",
                    text_color=C.TEXT2
                )
                self.tool_file_card.configure(border_color=C.BORDER)

        if choice == "Dividir PDF":
            self._update_split_ui()

    # ── Ejecución de Herramientas ─────────────────────────────────────────

    def _start_tool(self):
        if self.is_processing:
            return
        
        tool = self.tool_var.get()
        
        if tool == "Combinar PDFs":
            if len(self.merge_files) < 2:
                messagebox.showwarning("Aviso", "Selecciona al menos 2 archivos PDF para fusionar.")
                return
        else:
            if not self.tool_input_path:
                messagebox.showwarning("Aviso", "Selecciona un archivo PDF de origen.")
                return

        # Obtener ruta de destino
        if (tool == "Dividir PDF" and self.split_mode_var.get() == "Separar páginas") or tool == "Extraer Imágenes":
            folder = filedialog.askdirectory(title="Seleccionar carpeta de destino")
            if not folder:
                return
            out_path = folder
        else:
            default_name = ""
            if tool == "Combinar PDFs":
                default_name = "fusionado.pdf"
            else:
                stem = Path(self.tool_input_path).stem
                suffix = {
                    "Dividir PDF": "_dividido.pdf",
                    "Comprimir PDF": "_comprimido.pdf",
                    "Rotar PDF": "_rotado.pdf",
                    "Proteger PDF": "_protegido.pdf",
                    "Desproteger PDF": "_desprotegido.pdf",
                    "Marca de Agua": "_marca.pdf",
                    "Numerar Páginas": "_numerado.pdf",
                    "Firmar PDF": "_firmado.pdf",
                    "Eliminar Páginas": "_modificado.pdf"
                }.get(tool, ".pdf")
                default_name = stem + suffix
            
            out_path = filedialog.asksaveasfilename(
                title="Guardar archivo resultante",
                defaultextension=".pdf",
                initialfile=default_name,
                filetypes=[("PDF", f"*{default_name[-4:]}")]
            )
            if not out_path:
                return

        self.is_processing = True
        self.tool_btn.configure(state="disabled", text="Procesando…")
        self.btn.configure(state="disabled")
        self.progress.set(0)
        self.status.configure(text="Iniciando herramienta…", text_color=C.TEXT2)

        threading.Thread(
            target=self._run_tool,
            args=(tool, out_path),
            daemon=True
        ).start()

    def _run_tool(self, tool, dst):
        try:
            cb = self._cb
            if tool == "Combinar PDFs":
                Converter.merge_pdfs(self.merge_files, dst, cb)
            elif tool == "Dividir PDF":
                mode = self.split_mode_var.get()
                val = self.split_range_entry.get().strip() if mode == "Extraer rango" else None
                Converter.split_pdf(self.tool_input_path, dst, val, cb)
            elif tool == "Comprimir PDF":
                Converter.compress_pdf(self.tool_input_path, dst, cb)
            elif tool == "Rotar PDF":
                angle_str = self.rotate_angle_var.get()
                angle = 90 if "90" in angle_str else (180 if "180" in angle_str else 270)
                Converter.rotate_pdf(self.tool_input_path, dst, angle, cb)
            elif tool == "Proteger PDF":
                pw = self.protect_password_entry.get().strip()
                Converter.protect_pdf(self.tool_input_path, dst, pw, cb)
            elif tool == "Desproteger PDF":
                pw = self.unlock_password_entry.get().strip()
                Converter.unlock_pdf(self.tool_input_path, dst, pw, cb)
            elif tool == "Marca de Agua":
                text = self.watermark_text_entry.get().strip()
                opacity_pct = self.watermark_opacity_var.get()
                opacity = float(opacity_pct.replace("%", "")) / 100.0
                size = int(self.watermark_size_var.get())
                Converter.watermark_pdf(self.tool_input_path, dst, text, font_size=size, opacity=opacity, cb=cb)
            elif tool == "Numerar Páginas":
                pos_map = {
                    "Abajo Derecha": "bottom-right",
                    "Abajo Centro": "bottom-center",
                    "Abajo Izquierda": "bottom-left",
                    "Arriba Derecha": "top-right",
                    "Arriba Centro": "top-center",
                    "Arriba Izquierda": "top-left"
                }
                pos = pos_map.get(self.number_position_var.get(), "bottom-right")
                fmt = self.number_format_entry.get().strip()
                Converter.number_pages_pdf(self.tool_input_path, dst, position=pos, format_str=fmt, cb=cb)
            elif tool == "Firmar PDF":
                if not self._prepare_text_signature():
                    return
                pos_map = {
                    "Abajo Derecha": "bottom-right",
                    "Abajo Centro": "bottom-center",
                    "Abajo Izquierda": "bottom-left",
                    "Arriba Derecha": "top-right",
                    "Arriba Centro": "top-center",
                    "Arriba Izquierda": "top-left",
                    "Centro": "center"
                }
                pos = pos_map.get(self.sign_pos_var.get(), "bottom-right")
                page_str = self.sign_page_entry.get().strip()
                width_str = self.sign_width_entry.get().strip()
                try:
                    width = float(width_str)
                except ValueError:
                    width = 120.0
                Converter.sign_pdf(self.tool_input_path, dst, self.sign_img_path, page_str=page_str, position=pos, width=width, cb=cb)
            elif tool == "Eliminar Páginas":
                pages_str = self.delete_pages_entry.get().strip()
                if not pages_str:
                    raise ValueError("Debes especificar las páginas a eliminar (ej. 1, 3-5).")
                Converter.delete_pages_pdf(self.tool_input_path, dst, pages_str, cb)
            elif tool == "Extraer Imágenes":
                Converter.extract_images_pdf(self.tool_input_path, dst, cb)

            self._done_tool(dst)
        except Exception as e:
            self._fail_tool(str(e))

    def _done_tool(self, path):
        def _do():
            self.is_processing = False
            self.progress.set(1.0)
            self.status.configure(text="✓  Operación completada con éxito",
                                  text_color=C.GREEN)
            self.tool_btn.configure(state="normal", text="⚡  EJECUTAR HERRAMIENTA")
            self.btn.configure(state="normal")
            if self.tool_var.get() == "Combinar PDFs":
                src_desc = f"{len(self.merge_files)} PDFs"
            else:
                src_desc = self.tool_input_path
            self._add_to_history(src_desc, path)
            messagebox.showinfo("Listo", f"Guardado con éxito en:\n{path}")
        self.after(0, _do)

    def _fail_tool(self, msg):
        def _do():
            self.is_processing = False
            self.progress.set(0)
            self.status.configure(text=f"✗  {msg[:90]}", text_color=C.RED)
            self.tool_btn.configure(state="normal", text="⚡  EJECUTAR HERRAMIENTA")
            self.btn.configure(state="normal")
            messagebox.showerror("Error en herramienta", msg)
        self.after(0, _do)

    # ── Selección en Conversor ───────────────────────────────────────────

    def _pick_file(self):
        path = filedialog.askopenfilename(
            title="Seleccionar archivo para convertir",
            filetypes=[
                ("Todos", "*.pdf;*.docx;*.pptx;*.jpg;*.jpeg;*.png"),
                ("PDF", "*.pdf"), ("Word", "*.docx"),
                ("PowerPoint", "*.pptx"), ("Imágenes", "*.jpg;*.jpeg;*.png"),
            ]
        )
        if not path:
            return

        ext = Path(path).suffix.lower()
        if ext not in INPUT_EXTENSIONS:
            messagebox.showerror("Error", f"Formato '{ext}' no soportado.")
            return

        self.input_path = path
        self.input_type = INPUT_EXTENSIONS[ext]

        name = Path(path).name
        if len(name) > 48:
            name = name[:45] + "…"

        icons = {"PDF": "📕", "Word": "📘", "PowerPoint": "📙", "Imagen": "🖼️"}
        self.file_icon.configure(text=icons.get(self.input_type, "📄"))
        self.file_label.configure(text=name, text_color=C.TEXT)
        self.file_card.configure(border_color=C.ACCENT)

        options = OUTPUT_OPTIONS.get(self.input_type, [])
        self.out_menu.configure(values=options)
        if options:
            self.out_var.set(options[0])

        self.status.configure(text=f"✓ Archivo {self.input_type} cargado",
                               text_color=C.GREEN)
        self.progress.set(0)
        self._update_convert_options()

    def _update_convert_options(self, *args):
        if not self.input_path:
            return
        
        in_type = self.input_type
        out_choice = self.out_var.get()
        oc = out_choice.lower()

        # Ocultar y volver a mostrar en orden fijo para evitar saltos de layout
        self.out_row.pack_forget()
        self.pdf_mode_row.pack_forget()
        self.lang_row.pack_forget()
        self.dpi_row.pack_forget()

        # Repack
        self.out_row.pack(fill="x", pady=(0, 6))
        if in_type == "PDF" and ("word" in oc or "docx" in oc):
            self.pdf_mode_row.pack(fill="x", pady=(0, 6))
        self.lang_row.pack(fill="x", pady=(0, 6))
        self.dpi_row.pack(fill="x", pady=(0, 6))

    def _add_to_history(self, src, dst):
        name_src = Path(src).name if os.path.exists(src) else src
        name_dst = Path(dst).name if os.path.exists(dst) else dst
        if os.path.isdir(dst):
            folder = dst
            name_dst = "Carpeta"
        else:
            folder = str(Path(dst).parent)

        if len(name_src) > 24: name_src = name_src[:22] + "…"
        if len(name_dst) > 24: name_dst = name_dst[:22] + "…"
        
        item = {
            "text": f"{name_src}  ➔  {name_dst}",
            "folder": folder
        }
        if not self.history or self.history[0]["text"] != item["text"]:
            self.history.insert(0, item)
            if len(self.history) > 5:
                self.history.pop()
            self._update_history_ui()

    def _update_history_ui(self):
        for widget in self.hist_scroll.winfo_children():
            widget.destroy()
        
        if not self.history:
            ctk.CTkLabel(self.hist_scroll, text="No hay conversiones recientes.",
                         font=ctk.CTkFont("Segoe UI", 11),
                         text_color=C.TEXT2).pack(anchor="w", padx=15, pady=10)
            return
            
        for item in self.history:
            row = ctk.CTkFrame(self.hist_scroll, fg_color="transparent")
            row.pack(fill="x", pady=2)
            
            ctk.CTkLabel(row, text=item["text"],
                         font=ctk.CTkFont("Segoe UI", 11),
                         text_color=C.TEXT).pack(side="left", padx=5)
            
            def _open(folder=item["folder"]):
                try:
                    os.startfile(folder)
                except Exception as e:
                    messagebox.showerror("Error", f"No se pudo abrir la carpeta: {e}")
                    
            btn_open = ctk.CTkButton(row, text="📁 Abrir Carpeta",
                                     font=ctk.CTkFont("Segoe UI", 10, "bold"),
                                     fg_color=C.CARD_H, text_color=C.TEXT,
                                     hover_color=C.ACCENT,
                                     corner_radius=6, height=20, width=90,
                                     command=_open)
            btn_open.pack(side="right", padx=5)

    # ── Ejecución de Conversión ──────────────────────────────────────────

    def _start(self):
        if self.is_processing:
            return
        if not self.input_path:
            messagebox.showwarning("Aviso", "Selecciona un archivo primero.")
            return

        out_choice = self.out_var.get()
        if out_choice == "—":
            messagebox.showwarning("Aviso", "Selecciona un formato de salida.")
            return

        out_ext = OUTPUT_EXT.get(out_choice)
        is_folder = (out_choice == "Página Web (HTML/CSS)" or 
                     (out_choice in ("Imagen JPG", "Imagen PNG") and self.input_type in ("PDF", "Word", "PowerPoint")))

        if out_choice == "Otra imagen":
            src_ext = Path(self.input_path).suffix.lower()
            out_ext = ".png" if src_ext in (".jpg", ".jpeg") else ".jpg"

        if is_folder:
            folder = filedialog.askdirectory(title="Carpeta de destino")
            if not folder:
                return
            out_path = folder
        else:
            default = Path(self.input_path).stem + (out_ext or ".jpg")
            out_path = filedialog.asksaveasfilename(
                title="Guardar como", defaultextension=out_ext,
                initialfile=default,
                filetypes=[(out_choice, f"*{out_ext or '.jpg'}")]
            )
            if not out_path:
                return

        self.is_processing = True
        self.btn.configure(state="disabled", text="Procesando…")
        self.tool_btn.configure(state="disabled")
        self.progress.set(0)
        self.status.configure(text="Iniciando…", text_color=C.TEXT2)

        lang = LANG_MAP.get(self.lang_var.get(), "es")
        dpi = int(self.dpi_var.get())
        fmt = "jpg" if "JPG" in out_choice or out_ext == ".jpg" else "png"

        threading.Thread(
            target=self._run,
            args=(self.input_path, out_path, self.input_type,
                  out_choice, lang, dpi, fmt),
            daemon=True
        ).start()

    def _run(self, src, dst, in_type, out_choice, lang, dpi, fmt):
        try:
            cb = self._cb
            oc = out_choice.lower()

            if in_type == "PDF":
                if "word" in oc or "docx" in oc:
                    val = self.pdf_mode_var.get().lower()
                    if "inteligente" in val:
                        mode = "intelligent"
                    elif "diseño" in val:
                        mode = "layout"
                    else:
                        mode = "ocr"
                    Converter.pdf_to_docx(src, dst, lang, dpi, mode, cb)
                elif "power" in oc or "pptx" in oc:
                    Converter.pdf_to_pptx(src, dst, lang, dpi, "fidelity", cb)
                else:
                    Converter.pdf_to_images(src, dst, fmt, dpi, cb)

            elif in_type == "Word":
                if out_choice == "PDF":
                    Converter.docx_to_pdf(src, dst, cb)
                elif "power" in oc or "pptx" in oc:
                    Converter.docx_to_pptx(src, dst, cb)
                else:
                    Converter.docx_to_images(src, dst, fmt, dpi, cb)

            elif in_type == "PowerPoint":
                if out_choice == "PDF":
                    Converter.pptx_to_pdf(src, dst, cb)
                elif "word" in oc or "docx" in oc:
                    Converter.pptx_to_docx(src, dst, cb)
                elif "web" in oc:
                    stem = Path(src).stem
                    dst_folder = os.path.join(dst, f"{stem}_web")
                    Converter.pptx_to_web(src, dst_folder, cb)
                    dst = dst_folder
                else:
                    Converter.pptx_to_images(src, dst, fmt, dpi, cb)

            elif in_type == "Imagen":
                if out_choice == "PDF":
                    Converter.image_to_pdf(src, dst, cb)
                elif "word" in oc or "docx" in oc:
                    Converter.image_to_docx(src, dst, lang, cb)
                elif "power" in oc or "pptx" in oc:
                    Converter.image_to_pptx(src, dst, lang, cb)
                elif "fondo" in oc:
                    dst = Converter.remove_background(src, dst, tolerance=30, cb=cb)
                else:
                    Converter.image_convert(src, dst, cb)

            self._done(dst)
        except Exception as e:
            self._fail(str(e))

    def _cb(self, cur, tot, msg):
        p = cur / max(tot, 1)
        self.after(0, lambda: self.progress.set(p))
        self.after(0, lambda: self.status.configure(
            text=f"{msg}  ·  {cur}/{tot}", text_color=C.TEXT2))

    def _done(self, path):
        def _do():
            self.is_processing = False
            self.progress.set(1.0)
            self.status.configure(text="✓  Conversión completada",
                                  text_color=C.GREEN)
            self.btn.configure(state="normal", text="⚡  CONVERTIR ARCHIVO")
            self.tool_btn.configure(state="normal")
            self._add_to_history(self.input_path, path)
            messagebox.showinfo("Listo", f"Guardado en:\n{path}")
        self.after(0, _do)

    def _fail(self, msg):
        def _do():
            self.is_processing = False
            self.progress.set(0)
            self.status.configure(text=f"✗  {msg[:90]}", text_color=C.RED)
            self.btn.configure(state="normal", text="⚡  CONVERTIR ARCHIVO")
            self.tool_btn.configure(state="normal")
            messagebox.showerror("Error", msg)
        self.after(0, _do)


# ═══════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    app = App()
    app.mainloop()
