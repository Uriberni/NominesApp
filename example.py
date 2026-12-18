"""Create a tiny, fictional payroll batch. No SMTP configuration is needed."""

from pathlib import Path
import pymupdf as pdf
from openpyxl import Workbook


def example(folder, scanned=False):
    folder.mkdir(exist_ok=True, parents=True)
    source, workbook = folder / "sample.pdf", folder / "contacts.xlsx"
    if source.exists() or workbook.exists():
        raise FileExistsError("Choose an empty example folder.")
    codes = ["00000000T", "00000001R", "00000000T"]
    if scanned:
        codes = ["87654321X", "87654323N", "87654321X"]
    book = Workbook()
    book.active.append(["DNI", "Email"])
    for i, code in enumerate(codes[:2], 1):
        book.active.append([code, f"sample{i}@example.invalid"])
    book.save(workbook)
    with pdf.open() as doc:
        for i, code in enumerate(codes, 1):
            page = doc.new_page(width=600, height=850)
            page.insert_text((318, 93), code, fontsize=9, fontname="cour")
            page.insert_text((65, 165), f"Synthetic page {i} / Training only", fontsize=18)
        if scanned:
            with pdf.open() as images:
                for page in doc:
                    target = images.new_page(width=600, height=850)
                    target.insert_image(target.rect, pixmap=page.get_pixmap(dpi=240))
                images.save(source, deflate=True)
        else:
            doc.save(source)
    return source, workbook, folder


if __name__ == "__main__":
    example(Path("sample"))
