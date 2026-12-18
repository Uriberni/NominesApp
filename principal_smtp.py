"""NominesApp desktop client. No automatic delivery."""

import sys
from pathlib import Path
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QApplication, QCheckBox, QComboBox, QDialog, QFileDialog, QHBoxLayout,
    QHeaderView, QLabel, QLineEdit, QMessageBox, QPushButton, QTableWidget,
    QTableWidgetItem, QTextEdit, QVBoxLayout, QWidget,
)
import delivery
from batch import prepare, deliver
from identity import ReviewError


class NominesApp(QWidget):
    def __init__(self):
        super().__init__()
        self.batch = None
        self.paths = {}
        self.setWindowTitle("NominesApp")
        self.resize(930, 670)
        self.setStyleSheet("""
            QWidget {font:14px 'Segoe UI'; color:#163347; background:#f4f7f9}
            QLabel#title {font:bold 26px 'Segoe UI'}
            QLabel#tag {font:bold 12px 'Segoe UI';color:#087365;letter-spacing:2px}
            QLineEdit,QComboBox,QTextEdit,QPushButton,QTableWidget {
              background:white;border:1px solid #c9d6de;border-radius:6px;padding:7px}
            QPushButton:hover {background:#dcf4ef}
            QPushButton#primary {background:#096d65;color:white;font-weight:bold}
            QPushButton:disabled {background:#e2e8ec;color:#6b7981}
            QHeaderView::section {background:#e3edf2;padding:8px;border:0}
        """)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(26, 22, 26, 22)
        layout.setSpacing(12)

        def line():
            row = QHBoxLayout()
            layout.addLayout(row)
            return row

        def label(text, name):
            widget = QLabel(text)
            widget.setObjectName(name)
            layout.addWidget(widget)

        label("NOMINESAPP    /    REVISIÓ LOCAL", "tag")
        label("Preparació de nòmines", "title")
        files = line()
        for key, title in [("pdf", "1. PDF de nòmines"), ("xlsx", "2. Excel de contactes"),
                           ("out", "3. Carpeta de sortida")]:
            button = QPushButton(title)
            button.clicked.connect(lambda checked=False, k=key, b=button: self.choose(k, b))
            files.addWidget(button)
        controls = line()
        self.mode = QComboBox()
        for title, key in [("Text i OCR de suport", "auto"), ("Només text", "text"), ("Només OCR", "ocr")]:
            self.mode.addItem(title, key)
        self.last_mode = 0
        self.mode.currentIndexChanged.connect(self.change_mode)
        controls.addWidget(self.mode)
        self.month = QComboBox()
        self.month.addItems(["Mes"] + [f"{i:02}" for i in range(1, 13)])
        controls.addWidget(self.month)
        generate = QPushButton("Genera i verifica els PDF")
        generate.setObjectName("primary")
        generate.clicked.connect(self.generate)
        controls.addWidget(generate)
        self.status = QLabel("Selecciona els tres fitxers o carpetes per començar.")
        self.status.setTextFormat(Qt.TextFormat.PlainText)
        self.status.setWordWrap(True)
        layout.addWidget(self.status)
        self.table = QTableWidget(0, 4)
        self.table.setHorizontalHeaderLabels(["Document", "Pàgines originals", "Destinatari", "Clau del PDF"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self.table.verticalHeader().hide()
        self.table.verticalHeader().setDefaultSectionSize(42)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        layout.addWidget(self.table)
        layout.addWidget(QLabel("Les claus només són disponibles en aquesta sessió. Comparteix-les per un canal separat."))
        self.subject = QLineEdit()
        self.subject.setPlaceholderText("Assumpte")
        self.body = QTextEdit()
        self.body.setAcceptRichText(False)
        self.body.setPlaceholderText("Missatge sense claus ni identificadors")
        self.body.setMaximumHeight(85)
        layout.addWidget(self.subject)
        layout.addWidget(self.body)
        row = line()
        self.confirm = QCheckBox("He revisat les pàgines i els destinataris i he desat les claus.")
        self.send = QPushButton("Envia per SMTP")
        self.send.clicked.connect(self.send_batch)
        row.addWidget(self.confirm)
        row.addWidget(self.send)
        self.confirm.toggled.connect(self.ready)
        for signal in (self.month.currentIndexChanged, self.subject.textChanged, self.body.textChanged):
            signal.connect(self.reset_confirmation)
        self.invalidate()

    def change_mode(self, index):
        if self.discard_ok():
            self.last_mode = index
            self.invalidate()
        else:
            self.mode.blockSignals(True)
            self.mode.setCurrentIndex(self.last_mode)
            self.mode.blockSignals(False)

    def ready(self):
        self.send.setEnabled(bool(self.batch and not self.batch.attempted and self.confirm.isChecked()
                                  and self.month.currentIndex() and self.subject.text().strip()
                                  and self.body.toPlainText().strip()))

    def reset_confirmation(self):
        self.confirm.setChecked(False)
        self.ready()

    def discard_ok(self):
        return not self.batch or QMessageBox.question(
            self, "Descarta el lot?", "Perdràs l'accés a les claus. Les has desat?",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No) == QMessageBox.Yes

    def closeEvent(self, event):
        if not self.discard_ok():
            event.ignore()

    def invalidate(self):
        self.table.setRowCount(0)
        self.batch = None
        self.confirm.setEnabled(False)
        self.reset_confirmation()
        self.status.setText("Selecciona PDF, Excel i carpeta. Genera el lot abans d'enviar.")

    def choose(self, key, button):
        if key == "out":
            path = QFileDialog.getExistingDirectory(self, "Carpeta de sortida")
        else:
            path, _ = QFileDialog.getOpenFileName(self, "Selecciona", "", f"*.{key}")
        if path and self.discard_ok():
            self.invalidate()
            self.paths[key] = Path(path)
            button.setText(Path(path).name[:32])

    def generate(self):
        if len(self.paths) != 3 or not self.discard_ok():
            return
        self.invalidate()
        try:
            self.batch = prepare(self.paths["pdf"], self.paths["xlsx"], self.paths["out"],
                                 self.mode.currentData())
        except ReviewError as exc:
            self.status.setText(str(exc))
            return
        except Exception:
            self.status.setText("Lot bloquejat. Revisa els fitxers, el xifratge i els permisos.")
            return
        self.table.setRowCount(len(self.batch.items))
        for i, item in enumerate(self.batch.items):
            for col, value in enumerate((item.name, ", ".join(map(str, item.pages)), item.email)):
                self.table.setItem(i, col, QTableWidgetItem(value))
            button = QPushButton("Mostra la clau")
            button.clicked.connect(lambda checked=False, n=i: self.show_key(n))
            self.table.setCellWidget(i, 3, button)
        self.status.setText(f"{len(self.batch.items)} PDF verificats a {self.batch.folder.name}. Cap correu enviat.")
        self.confirm.setEnabled(True)

    def show_key(self, index):
        item = self.batch.items[index]
        dialog = QDialog(self)
        dialog.setWindowTitle(item.name)
        layout = QVBoxLayout(dialog)
        display = QLineEdit(item.password)
        display.setReadOnly(True)
        display.setMinimumWidth(310)
        layout.addWidget(display)
        dialog.exec()
        display.clear()
        dialog.deleteLater()

    def send_batch(self):
        if not self.send.isEnabled():
            return
        batch = self.batch
        if any(item.email.lower().endswith(".invalid") for item in batch.items):
            self.status.setText("Lot de demostració. No es pot enviar.")
            return
        question = f"Envia {len(batch.items)} correus reals del mes {self.month.currentText()}?"
        if QMessageBox.question(self, "Confirma l'enviament", question,
                                QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        self.reset_confirmation()
        try:
            deliver(batch, delivery.config(), self.subject.text(), self.body.toPlainText(),
                    self.month.currentIndex(), confirmed=True)
            self.status.setText(f"El servidor ha acceptat {batch.accepted} missatges.")
        except ReviewError as exc:
            self.status.setText(f"{exc} Acceptats: {batch.accepted}.")
        except Exception:
            self.status.setText(f"Enviament aturat. Acceptats: {batch.accepted}. Revisa el servidor abans de repetir.")
        self.confirm.setEnabled(not batch.attempted)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = NominesApp()
    window.show()
    sys.exit(app.exec())
