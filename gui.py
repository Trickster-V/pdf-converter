import sys
from pathlib import Path

from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QTabWidget, QLabel, QLineEdit, QPushButton, QListWidget, QFileDialog,
    QMessageBox, QRadioButton, QButtonGroup, QFrame, QScrollArea,
    QAbstractItemView
)
from PyQt6.QtCore import Qt

from converter import word_to_pdf, excel_to_pdf, ppt_to_pdf
from pdf_tools import merge_pdfs, split_pdf, split_pdf_range


class PdfApp(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("Conversor Office a PDF y herramientas PDF")
        self.setGeometry(100, 100, 650, 400)
        self._create_widgets()

    def _create_widgets(self) -> None:
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        
        layout = QVBoxLayout(central_widget)
        layout.setContentsMargins(10, 10, 10, 10)
        
        notebook = QTabWidget()
        layout.addWidget(notebook)

        frame_convert = QWidget()
        frame_merge = QWidget()
        frame_split = QWidget()

        notebook.addTab(frame_convert, "📄 Convertir a PDF")
        notebook.addTab(frame_merge, "🔗 Unir PDFs")
        notebook.addTab(frame_split, "✂️ Cortar PDF")

        self._build_convert_tab(frame_convert)
        self._build_merge_tab(frame_merge)
        self._build_split_tab(frame_split)

    # --- pestaña convertir ---
    def _build_convert_tab(self, parent: QWidget) -> None:
        layout = QVBoxLayout(parent)
        
        lbl_info = QLabel("Selecciona un archivo de Word, Excel o PowerPoint y conviértelo a PDF.")
        lbl_info.setAlignment(Qt.AlignmentFlag.AlignLeft)
        layout.addWidget(lbl_info)

        frm_file = QFrame()
        frm_file_layout = QHBoxLayout(frm_file)
        layout.addWidget(frm_file)

        frm_file_layout.addWidget(QLabel("Archivo de entrada:"))
        self.entry_input = QLineEdit()
        frm_file_layout.addWidget(self.entry_input)
        btn_browse = QPushButton("📂 Buscar...")
        btn_browse.clicked.connect(self._browse_input_file)
        frm_file_layout.addWidget(btn_browse)

        frm_output = QFrame()
        frm_output_layout = QHBoxLayout(frm_output)
        layout.addWidget(frm_output)

        frm_output_layout.addWidget(QLabel("PDF de salida (opcional):"))
        self.entry_output = QLineEdit()
        frm_output_layout.addWidget(self.entry_output)
        btn_choose = QPushButton("📁 Elegir carpeta")
        btn_choose.clicked.connect(self._choose_output_pdf)
        frm_output_layout.addWidget(btn_choose)

        btn_convert = QPushButton("🔄 Convertir (detectar tipo automáticamente)")
        btn_convert.clicked.connect(self._convert_auto)
        layout.addWidget(btn_convert)
        
        layout.addStretch()

    def _browse_input_file(self) -> None:
        filetypes = [
            "Documentos Office (*.doc *.docx *.xls *.xlsx *.ppt *.pptx)",
            "Word (*.doc *.docx)",
            "Excel (*.xls *.xlsx)",
            "PowerPoint (*.ppt *.pptx)",
            "Todos los archivos (*.*)",
        ]
        filename, _ = QFileDialog.getOpenFileName(
            self, "Seleccionar archivo", "", ";;".join(filetypes)
        )
        if filename:
            self.entry_input.setText(filename)

    def _choose_output_pdf(self) -> None:
        folder = QFileDialog.getExistingDirectory(self, "Seleccionar carpeta de salida")
        if folder:
            input_path = self.entry_input.text().strip()
            if input_path:
                name = Path(input_path).stem + ".pdf"
                output_path = str(Path(folder) / name)
            else:
                output_path = str(Path(folder) / "salida.pdf")
            self.entry_output.setText(output_path)

    def _convert_auto(self) -> None:
        input_path = self.entry_input.text().strip()
        output_path = self.entry_output.text().strip() or None

        if not input_path:
            QMessageBox.critical(self, "Error", "Debes seleccionar un archivo de entrada.")
            return

        ext = Path(input_path).suffix.lower()
        try:
            if ext in [".doc", ".docx"]:
                result = word_to_pdf(input_path, output_path)
            elif ext in [".xls", ".xlsx"]:
                result = excel_to_pdf(input_path, output_path)
            elif ext in [".ppt", ".pptx"]:
                result = ppt_to_pdf(input_path, output_path)
            else:
                QMessageBox.critical(
                    self, "Tipo no soportado",
                    "El archivo debe ser Word, Excel o PowerPoint."
                )
                return
            QMessageBox.information(self, "Éxito", f"PDF generado:\n{result}")
        except Exception as e:  # noqa: BLE001
            QMessageBox.critical(self, "Error en conversión", str(e))

# --- pestaña unir ---
    def _build_merge_tab(self, parent: QWidget) -> None:
        layout = QVBoxLayout(parent)
        
        lbl_info = QLabel("Selecciona varios PDFs para unirlos en uno solo.")
        lbl_info.setAlignment(Qt.AlignmentFlag.AlignLeft)
        layout.addWidget(lbl_info)

        frm_list = QFrame()
        frm_list_layout = QHBoxLayout(frm_list)
        layout.addWidget(frm_list)

        self.listbox_pdfs = QListWidget()
        self.listbox_pdfs.setSelectionMode(QAbstractItemView.SelectionMode.MultiSelection)
        frm_list_layout.addWidget(self.listbox_pdfs)

        frm_buttons = QFrame()
        frm_buttons_layout = QHBoxLayout(frm_buttons)
        layout.addWidget(frm_buttons)

        btn_add = QPushButton("➕ Añadir PDFs...")
        btn_add.clicked.connect(self._add_pdfs_to_list)
        frm_buttons_layout.addWidget(btn_add)
        
        btn_remove = QPushButton("❌ Quitar seleccionados")
        btn_remove.clicked.connect(self._remove_selected_pdfs)
        frm_buttons_layout.addWidget(btn_remove)

        frm_output = QFrame()
        frm_output_layout = QHBoxLayout(frm_output)
        layout.addWidget(frm_output)

        frm_output_layout.addWidget(QLabel("PDF de salida:"))
        self.entry_merge_output = QLineEdit()
        frm_output_layout.addWidget(self.entry_merge_output)
        btn_choose_output = QPushButton("💾 Elegir archivo")
        btn_choose_output.clicked.connect(self._choose_merge_output)
        frm_output_layout.addWidget(btn_choose_output)

        btn_merge = QPushButton("🔗 Unir PDFs")
        btn_merge.clicked.connect(self._do_merge)
        layout.addWidget(btn_merge)
        
        layout.addStretch()

    def _add_pdfs_to_list(self) -> None:
        files, _ = QFileDialog.getOpenFileNames(
            self, "Seleccionar PDFs", "",
            "Archivos PDF (*.pdf);;Todos los archivos (*.*)"
        )
        for f in files:
            if f and self.listbox_pdfs.findItems(f, Qt.MatchFlag.ExactlyMatch):
                self.listbox_pdfs.addItem(f)

    def _remove_selected_pdfs(self) -> None:
        selected_items = self.listbox_pdfs.selectedItems()
        for item in selected_items:
            self.listbox_pdfs.takeItem(self.listbox_pdfs.row(item))

    def _choose_merge_output(self) -> None:
        filename, _ = QFileDialog.getSaveFileName(
            self, "Guardar PDF unido como", "",
            "Archivos PDF (*.pdf)"
        )
        if filename:
            self.entry_merge_output.setText(filename)

    def _do_merge(self) -> None:
        files = [self.listbox_pdfs.item(i).text() for i in range(self.listbox_pdfs.count())]
        if not files:
            QMessageBox.critical(self, "Error", "Debes añadir al menos un PDF.")
            return
        output = self.entry_merge_output.text().strip()
        if not output:
            QMessageBox.critical(self, "Error", "Debes indicar un archivo de salida.")
            return
        try:
            result = merge_pdfs(files, output)
            QMessageBox.information(self, "Éxito", f"PDF unido generado:\n{result}")
        except Exception as e:  # noqa: BLE001
            QMessageBox.critical(self, "Error al unir PDFs", str(e))

# --- pestaña cortar ---
    def _build_split_tab(self, parent: QWidget) -> None:
        layout = QVBoxLayout(parent)
        
        lbl_info = QLabel("Selecciona un PDF. Puedes cortar todas las páginas o solo un rango.")
        lbl_info.setAlignment(Qt.AlignmentFlag.AlignLeft)
        layout.addWidget(lbl_info)

        frm_input = QFrame()
        frm_input_layout = QHBoxLayout(frm_input)
        layout.addWidget(frm_input)

        frm_input_layout.addWidget(QLabel("PDF de entrada:"))
        self.entry_split_input = QLineEdit()
        frm_input_layout.addWidget(self.entry_split_input)
        btn_browse = QPushButton("📂 Buscar...")
        btn_browse.clicked.connect(self._choose_split_input)
        frm_input_layout.addWidget(btn_browse)

        # Opciones de modo de corte
        self.split_mode = "all"
        frm_mode = QFrame()
        frm_mode_layout = QVBoxLayout(frm_mode)
        layout.addWidget(frm_mode)

        frm_mode_layout.addWidget(QLabel("Modo de corte:"))
        
        self.radio_all = QRadioButton("Todas las páginas (un archivo por página)")
        self.radio_all.setChecked(True)
        self.radio_all.toggled.connect(lambda: self._set_split_mode("all"))
        frm_mode_layout.addWidget(self.radio_all)
        
        self.radio_range = QRadioButton("Rango de páginas (un solo PDF)")
        self.radio_range.toggled.connect(lambda: self._set_split_mode("range"))
        frm_mode_layout.addWidget(self.radio_range)

        # Controles para rango
        frm_range = QFrame()
        frm_range_layout = QHBoxLayout(frm_range)
        layout.addWidget(frm_range)

        frm_range_layout.addWidget(QLabel("Página inicial:"))
        self.entry_page_start = QLineEdit()
        self.entry_page_start.setFixedWidth(60)
        frm_range_layout.addWidget(self.entry_page_start)

        frm_range_layout.addWidget(QLabel("Página final:"))
        self.entry_page_end = QLineEdit()
        self.entry_page_end.setFixedWidth(60)
        frm_range_layout.addWidget(self.entry_page_end)

        frm_output_range = QFrame()
        frm_output_range_layout = QHBoxLayout(frm_output_range)
        layout.addWidget(frm_output_range)

        frm_output_range_layout.addWidget(QLabel("PDF de salida (para rango):"))
        self.entry_split_output_range = QLineEdit()
        frm_output_range_layout.addWidget(self.entry_split_output_range)
        btn_choose_range = QPushButton("💾 Elegir archivo")
        btn_choose_range.clicked.connect(self._choose_split_output_range)
        frm_output_range_layout.addWidget(btn_choose_range)

        frm_folder = QFrame()
        frm_folder_layout = QHBoxLayout(frm_folder)
        layout.addWidget(frm_folder)

        frm_folder_layout.addWidget(QLabel("Carpeta de salida:"))
        self.entry_split_folder = QLineEdit()
        frm_folder_layout.addWidget(self.entry_split_folder)
        btn_choose_folder = QPushButton("📁 Elegir carpeta")
        btn_choose_folder.clicked.connect(self._choose_split_folder)
        frm_folder_layout.addWidget(btn_choose_folder)

        btn_split = QPushButton("✂️ Cortar PDF")
        btn_split.clicked.connect(self._do_split)
        layout.addWidget(btn_split)
        
        layout.addStretch()

    def _choose_split_input(self) -> None:
        filename, _ = QFileDialog.getOpenFileName(
            self, "Seleccionar PDF", "",
            "Archivos PDF (*.pdf);;Todos los archivos (*.*)"
        )
        if filename:
            self.entry_split_input.setText(filename)

    def _choose_split_output_range(self) -> None:
        filename, _ = QFileDialog.getSaveFileName(
            self, "Guardar rango como", "",
            "Archivos PDF (*.pdf)"
        )
        if filename:
            self.entry_split_output_range.setText(filename)

    def _choose_split_folder(self) -> None:
        folder = QFileDialog.getExistingDirectory(self, "Seleccionar carpeta de salida")
        if folder:
            self.entry_split_folder.setText(folder)

    def _set_split_mode(self, mode: str) -> None:
        self.split_mode = mode

    def _do_split(self) -> None:
        input_pdf = self.entry_split_input.text().strip()
        mode = self.split_mode
        if not input_pdf:
            QMessageBox.critical(self, "Error", "Debes seleccionar un PDF de entrada.")
            return
        try:
            if mode == "all":
                folder = self.entry_split_folder.text().strip()
                if not folder:
                    QMessageBox.critical(
                        self, "Error",
                        "Debes seleccionar una carpeta de salida para cortar todas las páginas."
                    )
                    return
                pattern = str(Path(folder) / "pagina_{num}.pdf")
                results = split_pdf(input_pdf, pattern)
                QMessageBox.information(
                    self, "Éxito",
                    f"Se generaron {len(results)} archivos en:\n{folder}"
                )
            else:  # rango
                start_str = self.entry_page_start.text().strip()
                end_str = self.entry_page_end.text().strip()
                output_file = self.entry_split_output_range.text().strip()

                if not start_str or not end_str:
                    QMessageBox.critical(
                        self, "Error",
                        "Debes indicar la página inicial y final para el rango."
                    )
                    return
                if not output_file:
                    QMessageBox.critical(
                        self, "Error",
                        "Debes indicar un archivo de salida para el rango."
                    )
                    return

                try:
                    start_page = int(start_str)
                    end_page = int(end_str)
                except ValueError:
                    QMessageBox.critical(
                        self, "Error",
                        "Las páginas inicial y final deben ser números enteros."
                    )
                    return

                result = split_pdf_range(input_pdf, start_page, end_page, output_file)
                QMessageBox.information(
                    self, "Éxito",
                    f"Se generó el PDF con el rango de páginas en:\n{result}"
                )
        except Exception as e:  # noqa: BLE001
            QMessageBox.critical(self, "Error al cortar PDF", str(e))


def run_gui() -> None:
    app = QApplication(sys.argv)
    window = PdfApp()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    run_gui()

