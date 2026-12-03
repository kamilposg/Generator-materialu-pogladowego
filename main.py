import sys
import os
import json

from PIL import Image
from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.enum.section import WD_ORIENTATION
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QVBoxLayout, QWidget, QFileDialog, QMessageBox
)
from PyQt6.QtCore import QUrl, pyqtSlot, QObject, QFile, QIODevice
from PyQt6.QtWebEngineWidgets import QWebEngineView
from PyQt6.QtWebChannel import QWebChannel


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


def add_page_number_to_paragraph(paragraph, alignment_str):
    align_map = {
        "left": WD_PARAGRAPH_ALIGNMENT.LEFT,
        "center": WD_PARAGRAPH_ALIGNMENT.CENTER,
        "right": WD_PARAGRAPH_ALIGNMENT.RIGHT
    }
    paragraph.alignment = align_map.get(alignment_str, WD_PARAGRAPH_ALIGNMENT.RIGHT)
    run = paragraph.add_run()
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def set_table_borders(table, show_borders=True):
    tblPr = table._tbl.tblPr
    for existing in tblPr.findall(qn('w:tblBorders')):
        tblPr.remove(existing)

    if show_borders:
        borders = parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="single" w:sz="4" w:space="0" w:color="808080"/>'
            '<w:left w:val="single" w:sz="4" w:space="0" w:color="808080"/>'
            '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="808080"/>'
            '<w:right w:val="single" w:sz="4" w:space="0" w:color="808080"/>'
            '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="808080"/>'
            '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="808080"/>'
            '</w:tblBorders>'
        )
    else:
        borders = parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '</w:tblBorders>'
        )
    tblPr.append(borders)


def configure_table_widths(table, cols_count, img_width_cm, margin_type):
    table.autofit = False
    page_width_cm = 21.0
    margin_cm = 2.5 if margin_type == "normalne" else 1.27
    usable_width_cm = page_width_cm - (2 * margin_cm)

    col0_width_cm = min(img_width_cm + 0.2, usable_width_cm)
    remaining_cm = max(usable_width_cm - col0_width_cm, 0.0)
    other_col_cm = (remaining_cm / (cols_count - 1)) if cols_count > 1 else 0.0

    tblGrid = table._tbl.tblGrid
    for gridCol in list(tblGrid):
        tblGrid.remove(gridCol)
    for idx in range(cols_count):
        w_cm = col0_width_cm if idx == 0 else other_col_cm
        w_dxa = int(round(w_cm * 566.929))
        gridCol = OxmlElement('w:gridCol')
        gridCol.set(qn('w:w'), str(w_dxa))
        tblGrid.append(gridCol)

    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            w_cm = col0_width_cm if idx == 0 else other_col_cm
            cell.width = Cm(w_cm)


def configure_headers_and_footers(
    doc, has_title_page, page_num_enabled, page_num_align,
    title_page_num_enabled, header_enabled, header_text
):
    sec = doc.sections[0]
    sec.different_first_page_header_footer = has_title_page

    if header_enabled and header_text:
        hdr = sec.header
        p = hdr.paragraphs[0]
        p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        r = p.add_run(header_text)
        r.font.name = "Times New Roman"
        r.font.size = Pt(11)

    if page_num_enabled:
        ftr = sec.footer
        p = ftr.paragraphs[0]
        add_page_number_to_paragraph(p, page_num_align)

    if has_title_page and title_page_num_enabled:
        fp_ftr = sec.first_page_footer
        p = fp_ftr.paragraphs[0]
        add_page_number_to_paragraph(p, page_num_align)


def create_documents_with_images(
    directory, output_dir, split_documents, max_images_per_doc,
    image_width_cm, image_height_cm, caption_text,
    margin_type="normalne", numbering=True,
    use_table=False, table_cols=2, table_borders=True,
    page_num_enabled=False, page_num_align="right",
    header_enabled=False, header_text="",
    has_title_page=False, title_page_num_enabled=False
):
    if not os.path.isdir(directory):
        raise RuntimeError(f"Folder źródłowy nie istnieje: {directory}")

    os.makedirs(output_dir, exist_ok=True)

    images = sorted(
        f for f in os.listdir(directory)
        if f.lower().endswith((".png", ".jpg", ".jpeg"))
    )

    if not images:
        raise RuntimeError("Nie znaleziono obrazów (.png, .jpg, .jpeg) w folderze źródłowym.")

    table_cols = max(1, min(5, int(table_cols)))
    total = 0
    per_doc = 0
    file_number = 1

    def new_document(is_first_file):
        d = Document()
        sec = d.sections[0]
        sec.orientation = WD_ORIENTATION.PORTRAIT
        sec.page_width = Inches(8.27)
        sec.page_height = Inches(11.69)
        set_margins(sec, margin_type)

        include_title = has_title_page and is_first_file
        configure_headers_and_footers(
            d,
            has_title_page=include_title,
            page_num_enabled=page_num_enabled,
            page_num_align=page_num_align,
            title_page_num_enabled=title_page_num_enabled,
            header_enabled=header_enabled,
            header_text=header_text
        )

        if include_title:
            d.add_page_break()

        return d

    def create_configured_table(d):
        tbl = d.add_table(rows=1, cols=table_cols)
        set_table_borders(tbl, show_borders=table_borders)
        configure_table_widths(tbl, table_cols, image_width_cm, margin_type)
        return tbl

    doc = new_document(is_first_file=True)
    table = create_configured_table(doc) if use_table else None

    for img in images:
        path = os.path.join(directory, img)
        try:
            if use_table:
                if per_doc >= len(table.rows):
                    table.add_row()
                    configure_table_widths(table, table_cols, image_width_cm, margin_type)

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
                doc = new_document(is_first_file=False)
                table = create_configured_table(doc) if use_table else None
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


class Bridge(QObject):
    def __init__(self, parent):
        super().__init__()
        self.parent = parent

    @pyqtSlot(result=str)
    def get_initial_paths(self):
        return json.dumps({
            "input": self.parent.default_input,
            "output": self.parent.default_output
        })

    @pyqtSlot(result=str)
    def browse_input(self):
        dir_path = QFileDialog.getExistingDirectory(self.parent, "Wybierz folder źródłowy", self.parent.default_input)
        return dir_path if dir_path else ""

    @pyqtSlot(result=str)
    def browse_output(self):
        dir_path = QFileDialog.getExistingDirectory(self.parent, "Wybierz folder docelowy", self.parent.default_output)
        return dir_path if dir_path else ""

    @pyqtSlot(str, result=str)
    def get_first_image_ratio(self, directory):
        try:
            if not directory or not os.path.isdir(directory):
                return json.dumps({"ok": False, "error": "Wskazany folder źródłowy nie istnieje."})
            images = sorted(
                f for f in os.listdir(directory)
                if f.lower().endswith((".png", ".jpg", ".jpeg"))
            )
            if not images:
                return json.dumps({"ok": False, "error": "Brak obrazów (.png, .jpg, .jpeg) w wybranym folderze."})
            first_path = os.path.join(directory, images[0])
            with Image.open(first_path) as im:
                w, h = im.size
                if w <= 0 or h <= 0:
                    return json.dumps({"ok": False, "error": "Nieprawidłowe wymiary obrazu."})
                return json.dumps({
                    "ok": True,
                    "width_px": w,
                    "height_px": h,
                    "ratio": w / h,
                    "filename": images[0]
                })
        except Exception as e:
            return json.dumps({"ok": False, "error": str(e)})

    @pyqtSlot(str)
    def generate_docs_json(self, payload_json):
        try:
            data = json.loads(payload_json)
            create_documents_with_images(
                directory=data["input_dir"],
                output_dir=data["output_dir"],
                split_documents=bool(data["split"]),
                max_images_per_doc=int(data["max_images"]),
                image_width_cm=float(data["width"]),
                image_height_cm=float(data["height"]),
                caption_text=data["caption"],
                margin_type=data["margin_type"],
                numbering=bool(data["numbering"]),
                use_table=bool(data["use_table"]),
                table_cols=int(data["table_cols"]),
                table_borders=bool(data["table_borders"]),
                page_num_enabled=bool(data["page_num_enabled"]),
                page_num_align=data["page_num_align"],
                header_enabled=bool(data["header_enabled"]),
                header_text=data["header_text"],
                has_title_page=bool(data["has_title_page"]),
                title_page_num_enabled=bool(data["title_page_num_enabled"])
            )
            QMessageBox.information(self.parent, "Sukces", "Dokumenty zostały pomyślnie wygenerowane.")
        except Exception as e:
            QMessageBox.critical(self.parent, "Błąd", str(e))


def ensure_qwebchannel_js(app_dir):
    target_path = os.path.join(app_dir, "qwebchannel.js")
    if not os.path.exists(target_path):
        res_file = QFile(":/qtwebchannel/qwebchannel.js")
        if res_file.open(QIODevice.OpenModeFlag.ReadOnly):
            data = bytes(res_file.readAll())
            res_file.close()
            with open(target_path, "wb") as f:
                f.write(data)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Generator materiału poglądowego")

        self.app_dir = os.path.dirname(os.path.abspath(__file__))
        ensure_qwebchannel_js(self.app_dir)

        self.default_input = os.path.join(self.app_dir, "input")
        self.default_output = os.path.join(self.app_dir, "output")
        os.makedirs(self.default_input, exist_ok=True)
        os.makedirs(self.default_output, exist_ok=True)

        self.central_widget = QWidget()
        self.setCentralWidget(self.central_widget)
        layout = QVBoxLayout(self.central_widget)
        layout.setContentsMargins(0, 0, 0, 0)

        self.web_view = QWebEngineView()
        layout.addWidget(self.web_view)

        self.bridge = Bridge(self)
        self.channel = QWebChannel()
        self.channel.registerObject("backend", self.bridge)
        self.web_view.page().setWebChannel(self.channel)

        html_path = os.path.join(self.app_dir, "index.html")
        self.web_view.setUrl(QUrl.fromLocalFile(html_path))


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = MainWindow()
    window.showMaximized()
    sys.exit(app.exec())
