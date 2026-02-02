import sys
import os

from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.enum.section import WD_ORIENTATION

from PyQt6.QtWidgets import (
    QWidget, QLabel, QPushButton, QLineEdit, QFileDialog,
    QMessageBox, QVBoxLayout, QHBoxLayout, QCheckBox,
    QRadioButton, QGroupBox, QApplication
)

from PyQt6.QtCore import Qt

def cm_to_inches(cm):
    return cm / 2.54

def save_document(doc, file_number, split_documents, output_dir):
    name = (
        f"output{file_number}.docx"
        if split_documents else "output.docx"
    )
    path = os.path.join(output_dir, name)
    doc.save(path)


def set_margins(section, margin_type):
    margin_cm = 2.5 if margin_type == "normalne" else 1.27
    margin = Inches(cm_to_inches(margin_cm))
    section.left_margin = margin
    section.right_margin = margin
    section.top_margin = margin
    section.bottom_margin = margin


def create_documents_with_images(
    directory, output_dir, split_documents, max_images_per_doc,
    image_width_cm, image_height_cm, caption_text,
    margin_type="normalne", numbering=True, use_table=False
):
    images = sorted(
        f for f in os.listdir(directory)
        if f.lower().endswith((".png", ".jpg", ".jpeg"))
    )

    if not images:
        raise RuntimeError("Nie znaleziono obrazów w folderze.")

    total = 0
    per_doc = 0
    file_number = 1

    def new_document():
        d = Document()
        sec = d.sections[0]
        sec.orientation = WD_ORIENTATION.PORTRAIT
        sec.page_width = Inches(8.27)
        sec.page_height = Inches(11.69)
        set_margins(sec, margin_type)
        return d

    doc = new_document()
    table = None

    if use_table:
        table = doc.add_table(rows=1, cols=2)
        table.autofit = True

    for img in images:
        path = os.path.join(directory, img)
        try:
            if use_table:
                if per_doc >= len(table.rows):
                    table.add_row()

                cell = table.rows[per_doc].cells[0]
                run = cell.paragraphs[0].add_run()
                run.add_picture(
                    path,
                    width=Inches(cm_to_inches(image_width_cm)),
                    height=Inches(cm_to_inches(image_height_cm))
                )
            else:
                doc.add_picture(
                    path,
                    width=Inches(cm_to_inches(image_width_cm)),
                    height=Inches(cm_to_inches(image_height_cm))
                )

            if numbering:
                caption = f"{caption_text} {total + 1}" if caption_text else str(total + 1)
                para = (
                    cell.add_paragraph(caption)
                    if use_table else doc.add_paragraph(caption)
                )
                para.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
                r = para.runs[0]
                r.font.name = "Times New Roman"
                r.font.size = Pt(12)
                r.bold = True

            total += 1
            per_doc += 1

            if split_documents and per_doc >= max_images_per_doc:
                save_document(doc, file_number, split_documents, output_dir)
                file_number += 1
                doc = new_document()
                table = doc.add_table(rows=1, cols=2) if use_table else None
                per_doc = 0

        except Exception:
                msg = QMessageBox()
                msg.setIcon(QMessageBox.Icon.Warning)
                msg.setWindowTitle("Nieobsługiwany obraz")
                msg.setText(f"Nie można wstawić obrazka:\n{img}\nFormat nieobsługiwany lub plik uszkodzony.")
                msg.setInformativeText("Czy chcesz kontynuować bez tego obrazka, czy przerwać generowanie?")
                msg.setStandardButtons(QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
                msg.button(QMessageBox.StandardButton.Yes).setText("Kontynuuj")
                msg.button(QMessageBox.StandardButton.No).setText("Przerwij")

                choice = msg.exec()

                if choice == QMessageBox.StandardButton.Yes:
                    continue
                else:
                    raise RuntimeError(f"Generowanie przerwane przez użytkownika przy obrazku: {img}")
        
    save_document(doc, file_number, split_documents, output_dir)


class MainWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Generator materiału poglądowego")
        self.resize(720, 600)

        self.app_dir = os.path.dirname(os.path.abspath(__file__))
        self.default_input = os.path.join(self.app_dir, "input")
        self.default_output = os.path.join(self.app_dir, "output")
        os.makedirs(self.default_input, exist_ok=True)
        os.makedirs(self.default_output, exist_ok=True)

        main = QVBoxLayout(self)

        gb_paths = QGroupBox("Foldery")
        l_paths = QVBoxLayout()

        self.input_dir = QLineEdit(self.default_input)
        self.output_dir = QLineEdit(self.default_output)

        l_paths.addLayout(self._browse("Folder źródłowy:", self.input_dir))
        l_paths.addLayout(self._browse("Folder docelowy:", self.output_dir))

        gb_paths.setLayout(l_paths)
        main.addWidget(gb_paths)

        gb_size = QGroupBox("Rozmiar zdjęcia w dokumencie")
        l_size = QHBoxLayout()

        img_label = QLabel()
        img_path = os.path.join("resources", "photo.png")
        if os.path.exists(img_path):
            pix = QPixmap(img_path).scaled(160, 160, Qt.AspectRatioMode.KeepAspectRatio)
            img_label.setPixmap(pix)
        img_label.setAlignment(Qt.AlignmentFlag.AlignCenter)

        size_inputs = QVBoxLayout()
        self.width = QLineEdit("18")
        self.height = QLineEdit("10.13")

        size_inputs.addWidget(QLabel("Szerokość (cm):"))
        size_inputs.addWidget(self.width)
        size_inputs.addWidget(QLabel("Wysokość (cm):"))
        size_inputs.addWidget(self.height)
        size_inputs.addStretch()

        l_size.addWidget(img_label)
        l_size.addLayout(size_inputs)

        gb_size.setLayout(l_size)
        main.addWidget(gb_size)

        gb_caption = QGroupBox("Podpisy zdjęć")
        l_caption = QVBoxLayout()

        self.chk_numbering = QCheckBox("Numeruj zdjęcia")
        self.chk_numbering.setChecked(True)

        self.caption = QLineEdit("Fotografia nr.")

        self.chk_numbering.toggled.connect(self.caption.setEnabled)

        l_caption.addWidget(self.chk_numbering)
        l_caption.addWidget(QLabel("Tekst podpisu pod zdjęciem:"))
        l_caption.addWidget(self.caption)

        gb_caption.setLayout(l_caption)
        main.addWidget(gb_caption)

        gb_margins = QGroupBox("Marginesy")
        l_margins = QHBoxLayout()

        self.margin_normal = QRadioButton("Normalne (2,5 cm)")
        self.margin_narrow = QRadioButton("Wąskie (1,27 cm)")
        self.margin_normal.setChecked(True)

        l_margins.addWidget(self.margin_normal)
        l_margins.addWidget(self.margin_narrow)

        gb_margins.setLayout(l_margins)
        main.addWidget(gb_margins)

        gb_table = QGroupBox("Tabela")
        l_table = QVBoxLayout()

        self.table = QCheckBox("Wstaw do tabeli (dla tłumacza)")
        l_table.addWidget(self.table)

        gb_table.setLayout(l_table)
        main.addWidget(gb_table)

        gb_split = QGroupBox("Podział pliku")
        l_split = QVBoxLayout()

        self.split = QCheckBox("Podziel dokument")
        self.max_images = QLineEdit("50")
        self.max_images.setEnabled(False)

        self.split.toggled.connect(self.max_images.setEnabled)

        l_split.addWidget(self.split)
        l_split.addWidget(QLabel("Liczba zdjęć na plik:"))
        l_split.addWidget(self.max_images)

        gb_split.setLayout(l_split)
        main.addWidget(gb_split)

        btn = QPushButton("Generuj")
        btn.setStyleSheet("background-color: lightgreen; font-weight: bold")
        btn.clicked.connect(self.generate)

        main.addWidget(btn)

    def _browse(self, label, field):
        l = QHBoxLayout()
        l.addWidget(QLabel(label))
        l.addWidget(field)
        b = QPushButton("Wybierz")
        b.clicked.connect(lambda: field.setText(QFileDialog.getExistingDirectory(self)))
        l.addWidget(b)
        return l

    def generate(self):
        try:
            create_documents_with_images(
                self.input_dir.text(),
                self.output_dir.text(),
                self.split.isChecked(),
                int(self.max_images.text()),
                float(self.width.text()),
                float(self.height.text()),
                self.caption.text(),
                margin_type="normalne" if self.margin_normal.isChecked() else "wąskie",
                numbering=self.chk_numbering.isChecked(),
                use_table=self.table.isChecked()
            )
            QMessageBox.information(self, "OK", "Dokumenty wygenerowane.")
        except Exception as e:
            QMessageBox.critical(self, "Błąd", str(e))


if __name__ == "__main__":
    app = QApplication(sys.argv)
    w = MainWindow()
    w.show()
    sys.exit(app.exec())
