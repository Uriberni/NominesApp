"""Only files from a successfully prepared, reviewed batch may be sent."""

from dataclasses import dataclass, field
from hashlib import sha256
from pathlib import Path
import secrets
from tempfile import TemporaryDirectory

import pymupdf as pdf
import delivery
from documents import identify, encrypt_pages, verify
from identity import contacts, ReviewError


@dataclass(frozen=True)
class Item:
    name: str
    pages: tuple
    digest: bytes
    email: str = field(repr=False)
    password: str = field(repr=False)


@dataclass
class Batch:
    folder: Path
    items: tuple
    inputs: tuple = field(repr=False)
    attempted: bool = False
    accepted: int = 0


def fingerprint(path):
    digest = sha256()
    with Path(path).open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.digest()


def prepare(source, workbook, output, mode="auto"):
    inputs = tuple((path, fingerprint(path)) for path in (source, workbook))
    mapping = contacts(workbook)
    folder = Path(output) / ("batch-" + secrets.token_hex(8))
    items = []
    with pdf.open(source) as document:
        groups = identify(document, mapping, mode)
        with TemporaryDirectory(dir=output) as temp:
            for index, (key, pages) in enumerate(groups.items(), 1):
                password = secrets.token_urlsafe(18)
                data = encrypt_pages(document, pages, password)
                name = f"document-{index:03d}.pdf"
                target = Path(temp) / name
                target.write_bytes(data)
                saved = target.read_bytes()
                verify(saved, password, len(pages))
                items.append(Item(name, tuple(p + 1 for p in pages),
                                  sha256(saved).digest(), mapping[key], password))
            if any(fingerprint(path) != digest for path, digest in inputs):
                raise ReviewError("Han canviat les dades durant el procés.")
            Path(temp).rename(folder)
    return Batch(folder, tuple(items), inputs)


def deliver(batch, cfg, subject, body, month, *, confirmed=False):
    if not confirmed or not batch or not batch.items or batch.attempted:
        raise ReviewError("Cal un lot nou i confirmat.")
    if not subject.strip() or not body.strip() or month not in range(1, 13):
        raise ReviewError("Revisa el mes, l'assumpte i el missatge.")
    if any(fingerprint(path) != digest for path, digest in batch.inputs):
        raise ReviewError("Ha canviat un fitxer d'entrada. Genera un lot nou.")
    if any(item.password in subject or item.password in body for item in batch.items):
        raise ReviewError("No incloguis claus al correu.")
    messages = []
    # Check every attachment before contacting SMTP. Send the verified bytes.
    for item in batch.items:
        data = (batch.folder / item.name).read_bytes()
        if sha256(data).digest() != item.digest:
            raise ReviewError("Ha canviat un document. Genera un lot nou.")
        verify(data, item.password, len(item.pages))
        messages.append(delivery.message(cfg, item.email, subject, body, data, month))
    batch.attempted = True
    with delivery.connection(cfg) as smtp:
        for msg in messages:
            if smtp.send_message(msg):
                raise ReviewError("El servidor ha rebutjat un destinatari.")
            batch.accepted += 1
