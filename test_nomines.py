import os
import unittest
from unittest.mock import patch
from tempfile import TemporaryDirectory
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
import pymupdf as pdf
from openpyxl import load_workbook
from PySide6.QtWidgets import QApplication
from batch import prepare, deliver
from delivery import connection
from example import example
from identity import match, contacts, ReviewError
from principal_smtp import NominesApp

CFG = dict(smtp_host="example.invalid", smtp_user="demo", smtp_pass="test-only",
           from_email="sender@example.invalid")


class Tests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.paths = example(Path(temp.name))
        self.root = self.paths[2]
        guard = patch("socket.create_connection", side_effect=AssertionError("network disabled"))
        guard.start()
        self.addCleanup(guard.stop)

    def test_bad_or_ambiguous(self):
        for text in ("00000000A", "00000000T 00000001R", "", "000000001"):
            with self.assertRaises(ReviewError):
                match(text)
        self.assertEqual(match("X0000000T"), "X0000000T")

    def test_duplicate_excel(self):
        for row in (["00000000T", "new@example.invalid"], ["00000002W", "sample1@example.invalid"],
                    ["00000002W", "a@example.invalid,b@example.invalid"]):
            book = load_workbook(self.paths[1])
            book.active.append(row)
            path = self.root / "bad.xlsx"
            book.save(path)
            with self.assertRaises(ReviewError):
                contacts(path)

    def test_encryption_and_grouping(self):
        batch = prepare(*self.paths)
        self.assertEqual([x.pages for x in batch.items], [(1, 3), (2,)])
        for item in batch.items:
            with pdf.open(batch.folder / item.name) as doc:
                self.assertTrue(doc.needs_pass)
                self.assertFalse(doc.authenticate("00000000T"))
                self.assertTrue(doc.authenticate(item.password))
                self.assertIn("AES", doc.metadata["encryption"])
                self.assertEqual(len(doc), len(item.pages))

    def test_unprotected_output_blocked(self):
        with patch("batch.encrypt_pages", return_value=self.paths[0].read_bytes()):
            with self.assertRaises(ReviewError):
                prepare(*self.paths)
        self.assertFalse(list(self.root.glob("batch-*")))

    def test_failure_after_first_item(self):
        from documents import encrypt_pages
        def fail(source, pages, key):
            if pages == [1]:
                raise RuntimeError()
            return encrypt_pages(source, pages, key)
        with patch("batch.encrypt_pages", side_effect=fail), self.assertRaises(RuntimeError):
            prepare(*self.paths)
        self.assertEqual(set(self.root.iterdir()), set(self.paths[:2]))

    def test_manifest_and_no_replay(self):
        batch = prepare(*self.paths)
        (batch.folder / "stale.pdf").write_bytes(b"old")
        with patch("delivery.smtplib.SMTP") as factory:
            client = factory.return_value
            client.send_message.return_value = {}
            with self.assertRaises(ReviewError):
                deliver(batch, CFG, "Test", "Test", 4)
            factory.assert_not_called()
            deliver(batch, CFG, "Test", "Test", 4, confirmed=True)
            self.assertEqual(batch.accepted, 2)
            self.assertEqual(client.send_message.call_count, 2)
            for item, call in zip(batch.items, client.send_message.call_args_list):
                msg = call.args[0]
                self.assertEqual(str(msg["To"]), item.email)
                data = next(msg.iter_attachments()).get_payload(decode=True)
                self.assertEqual(data, (batch.folder / item.name).read_bytes())
            with self.assertRaises(ReviewError):
                deliver(batch, CFG, "Test", "Test", 4, confirmed=True)

    def test_changed_last_file_stops_all(self):
        batch = prepare(*self.paths)
        (batch.folder / batch.items[-1].name).write_bytes(b"changed")
        with patch("delivery.connection") as server, self.assertRaises(ReviewError):
            deliver(batch, CFG, "Test", "Test", 3, confirmed=True)
        server.assert_not_called()

    def test_tls_required(self):
        with patch("delivery.smtplib.SMTP") as factory:
            with self.assertRaises(ReviewError), connection(dict(CFG, use_starttls=False)):
                pass
            factory.assert_not_called()
            client = factory.return_value
            client.starttls.side_effect = OSError()
            with self.assertRaises(OSError), connection(CFG):
                pass
            client.login.assert_not_called()

    def test_implicit_tls(self):
        with patch("delivery.smtplib.SMTP_SSL") as factory:
            with connection(dict(CFG, smtp_port=465)) as client:
                client.login.assert_called_once()
                client.starttls.assert_not_called()
            factory.assert_called_once()

    def test_invalid_reload_clears_batch(self):
        ui = NominesApp()
        ui.paths = dict(zip(("pdf", "xlsx", "out"), self.paths))
        ui.generate()
        self.assertIsNotNone(ui.batch)
        self.assertFalse(ui.send.isEnabled())
        ui.paths["xlsx"] = self.root / "missing.xlsx"
        with patch.object(ui, "discard_ok", return_value=True):
            ui.generate()
        self.assertIsNone(ui.batch)
        self.assertFalse(ui.send.isEnabled())
        ui.close()

    @unittest.skipUnless(os.getenv("RUN_OCR_TESTS") == "1", "Requires Spanish Tesseract")
    def test_scanned_pages(self):
        paths = example(self.root / "scans", scanned=True)
        batch = prepare(*paths, mode="ocr")
        self.assertEqual([x.pages for x in batch.items], [(1, 3), (2,)])
        self.assertEqual(batch.items[0].email, "sample1@example.invalid")

    def test_partial_delivery_stops_and_cannot_replay(self):
        batch = prepare(*self.paths)
        with patch("delivery.smtplib.SMTP") as factory:
            client = factory.return_value
            client.send_message.side_effect = [{}, OSError()]
            with self.assertRaises(OSError):
                deliver(batch, CFG, "Test", "Test", 4, confirmed=True)
            self.assertEqual(batch.accepted, 1)
            with self.assertRaises(ReviewError):
                deliver(batch, CFG, "Test", "Test", 4, confirmed=True)
            self.assertEqual(client.send_message.call_count, 2)

    def test_input_changes_and_password_in_message_blocked(self):
        batch = prepare(*self.paths)
        with patch("delivery.connection") as server:
            with self.assertRaises(ReviewError):
                deliver(batch, CFG, "Test", batch.items[0].password, 4, confirmed=True)
            self.paths[1].write_bytes(b"changed")
            with self.assertRaises(ReviewError):
                deliver(batch, CFG, "Test", "Test", 4, confirmed=True)
            server.assert_not_called()
