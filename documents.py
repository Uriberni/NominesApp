"""Identify the payroll layout and isolate only visible page content."""

from pathlib import Path
import shutil
import subprocess
import secrets
import pymupdf as pdf
from identity import ReviewError, match


def read_id(page, mode):
    rect = page.rect
    clip = pdf.Rect(rect.width * .525, rect.height * .097,
                    rect.width * .625, rect.height * .113)
    text = "" if mode == "ocr" else page.get_text("text", clip=clip).strip()
    if not text and mode in ("auto", "ocr"):
        pix = page.get_pixmap(clip=clip, dpi=400, colorspace=pdf.csGRAY)
        program = Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe")
        if not program.is_file():
            program = shutil.which("tesseract")
        if not program:
            raise ReviewError("Falta Tesseract OCR.")
        result = subprocess.run(
            [str(program), "stdin", "stdout", "-l", "spa", "--psm", "7"],
            input=pix.tobytes("png"), capture_output=True, check=True, timeout=30,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        text = result.stdout.decode("utf-8").strip()
    return match(text)


def identify(source, mapping, mode):
    groups = {}
    if source.needs_pass or not source.is_pdf or not len(source):
        raise ReviewError("Cal un PDF llegible.")
    for page in source:
        try:
            key = read_id(page, mode)
            if key not in mapping:
                raise ReviewError("Sense coincidència al full.")
        except ReviewError as exc:
            raise ReviewError(f"Pàgina {page.number + 1} · {exc}") from exc
        except Exception:
            raise ReviewError(f"Pàgina {page.number + 1} · Revisa el PDF o les dades OCR.") from None
        groups.setdefault(key, []).append(page.number)
    return groups


def encrypt_pages(source, pages, password):
    # Rendering removes hidden text, embedded attachments and other source pages.
    with pdf.open() as out:
        for index in pages:
            page = source[index]
            pix = page.get_pixmap(dpi=200, alpha=False)
            target = out.new_page(width=page.rect.width, height=page.rect.height)
            target.insert_image(target.rect, pixmap=pix)
        data = out.tobytes(encryption=pdf.PDF_ENCRYPT_AES_256,
                           user_pw=password, owner_pw=secrets.token_urlsafe(24),
                           deflate=True, garbage=4, permissions=pdf.PDF_PERM_PRINT)
    verify(data, password, len(pages))
    return data


def verify(data, password, count):
    with pdf.open(stream=data, filetype="pdf") as doc:
        if not doc.needs_pass or not doc.authenticate(password) or len(doc) != count:
            raise ReviewError("No s'ha pogut verificar el xifratge.")
