import sys
from PySide6.QtWidgets import (
    QApplication, QWidget, QLabel, QLineEdit,
    QPushButton, QVBoxLayout, QHBoxLayout,
    QListWidget, QFileDialog, QMessageBox
)
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

class ExcelApp(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Excel Editor (Import → Edit → Save เดิม)")

        self.data = []
        self.edit_index = None
        self.current_file = None  # ⭐ เก็บ path ไฟล์เดิม

        # ===== Form =====
        self.name_input = QLineEdit()
        self.age_input = QLineEdit()
        self.email_input = QLineEdit()

        self.add_btn = QPushButton("เพิ่มข้อมูล")
        self.add_btn.clicked.connect(self.add_data)

        self.clear_btn = QPushButton("ล้างข้อมูล")
        self.clear_btn.clicked.connect(self.clear_all)

        self.save_edit_btn = QPushButton("บันทึกการแก้ไข")
        self.save_edit_btn.clicked.connect(self.save_edit)
        self.save_edit_btn.setEnabled(False)

        # ===== List =====
        self.list_widget = QListWidget()
        self.list_widget.itemDoubleClicked.connect(self.load_for_edit)

        # ===== Buttons =====
        self.import_btn = QPushButton("Import Excel")
        self.import_btn.clicked.connect(self.import_excel)

        self.export_btn = QPushButton("Export Excel")
        self.export_btn.clicked.connect(self.export_excel)

        self.save_file_btn = QPushButton("Save กลับไฟล์เดิม")
        self.save_file_btn.clicked.connect(self.save_to_same_file)
        self.save_file_btn.setEnabled(False)

        # ===== Layout =====
        layout = QVBoxLayout()

        for label, widget in [
            ("ชื่อ", self.name_input),
            ("อายุ", self.age_input),
            ("อีเมล", self.email_input),
        ]:
            layout.addWidget(QLabel(label))
            layout.addWidget(widget)

        layout.addWidget(self.add_btn)
        layout.addWidget(self.clear_btn)
        layout.addWidget(self.save_edit_btn)
        layout.addWidget(QLabel("ข้อมูลทั้งหมด (ดับเบิลคลิกเพื่อแก้)"))
        layout.addWidget(self.list_widget)

        btn_row = QHBoxLayout()
        btn_row.addWidget(self.import_btn)
        btn_row.addWidget(self.export_btn)  
        btn_row.addWidget(self.save_file_btn)

        layout.addLayout(btn_row)
        self.setLayout(layout)

    # ===== Add =====
    def add_data(self):
        try:
            age = int(self.age_input.text())
        except ValueError:
            QMessageBox.warning(self, "อายุต้องเป็นตัวเลข")
            return
        person = {
            "name": self.name_input.text(),
            "age": age,
            "email": self.email_input.text()
        }
        self.data.append(person)
        self.refresh_list()
        self.clear_form()

    # ===== Clear Form =====
    def clear_all(self):
        self.clear_form()
        self.edit_index = None

        self.save_edit_btn.setEnabled(False)
        self.add_btn.setEnabled(True)
        self.list_widget.clear()

    # ===== Load for Edit =====
    def load_for_edit(self):
        self.edit_index = self.list_widget.currentRow()
        p = self.data[self.edit_index]

        self.name_input.setText(p["name"])
        self.age_input.setText(str(p["age"]))
        self.email_input.setText(p["email"])

        self.save_edit_btn.setEnabled(True)
        self.add_btn.setEnabled(False)

    # ===== Save Edit =====
    def save_edit(self):
        try:
            age = int(self.age_input.text())
        except ValueError:
            QMessageBox.warning(self, "อายุต้องเป็นตัวเลข")
            return

        self.data[self.edit_index] = {
            "name": self.name_input.text(),
            "age": int(self.age_input.text()),
            "email": self.email_input.text()
        }

        self.edit_index = None
        self.refresh_list()
        self.clear_form()

        self.save_edit_btn.setEnabled(False)
        self.add_btn.setEnabled(True)

    # ===== Import =====
    def import_excel(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "เลือกไฟล์ Excel", "", "Excel (*.xlsx)"
        )
        if not path:
            return

        self.current_file = path  # ⭐ จำ path
        self.save_file_btn.setEnabled(True)

        wb = load_workbook(path)
        ws = wb.active

        self.data.clear()
        for r in ws.iter_rows(min_row=2, values_only=True):
            self.data.append({
                "name": r[0],
                "age": r[1],
                "email": r[2]
            })

        self.refresh_list()

        # ===== Export =====
    def export_excel(self):
        if not self.data:
            QMessageBox.warning(self, "ว่าง", "ไม่มีข้อมูล")
            return

        path, _ = QFileDialog.getSaveFileName(
            self, "บันทึกไฟล์", "data.xlsx", "Excel (*.xlsx)"
        )
        if not path:
            return

        wb = Workbook()
        ws = wb.active
        ws.append(["Name", "Age", "Email"])

        pink = PatternFill("solid", fgColor="FFC0CB")

        for p in self.data:
            ws.append([p["name"], p["age"], p["email"]])
            if p["age"] > 100:
                ws[f"B{ws.max_row}"].fill = pink

        wb.save(path)
        QMessageBox.information(self, "สำเร็จ", "Export เรียบร้อย")

    # ===== Save กลับไฟล์เดิม =====
    def save_to_same_file(self):
        if not self.current_file:
            QMessageBox.warning(self, "พลาด", "ยังไม่ได้ import ไฟล์")
            return

        wb = load_workbook(self.current_file)
        ws = wb.active

        ws.delete_rows(2, ws.max_row)  # ล้างข้อมูลเก่า
        pink = PatternFill("solid", fgColor="FFC0CB")

        for p in self.data:
            ws.append([p["name"], p["age"], p["email"]])
            if p["age"] > 100:
                ws[f"B{ws.max_row}"].fill = pink

        wb.save(self.current_file)
        QMessageBox.information(self, "เสร็จ", "บันทึกกลับไฟล์เดิมแล้ว")

    # ===== Utils =====
    def refresh_list(self):
        self.list_widget.clear()
        for p in self.data:
            self.list_widget.addItem(f'{p["name"]} | {p["age"]} | {p["email"]}')

    def clear_form(self):
        self.name_input.clear()
        self.age_input.clear()
        self.email_input.clear()

app = QApplication(sys.argv)
window = ExcelApp()
window.show()
sys.exit(app.exec())
