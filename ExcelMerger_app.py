import sys
import os
from PySide6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QHBoxLayout, QPushButton, QLabel, QFileDialog, QTextEdit, QLineEdit)
from PySide6.QtGui import QFont, QPalette, QColor
from PySide6.QtCore import Qt

class OfficeToolWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Excel智能合并系统")
        self.resize(600, 450)
        
        self.setStyleSheet("""
            QMainWindow {
                background-color: #1e1e24;
            }
            QLabel {
                color: #e5e5e5;
                font-size: 13px;
                font-family: 'Segoe UI', Arial;
            }
            QPushButton {
                background-color: #3f51b5;
                color: white;
                border-radius: 4px;
                padding: 8px 16px;
                font-weight: bold;
                font-size: 13px;
            }
            QPushButton:hover {
                background-color: #5c6bc0;
            }
            QLineEdit {
                background-color: #2b2b36;
                color: #ffffff;
                border: 1px solid #4f4f5f;
                border-radius: 4px;
                padding: 6px;
            }
            QTextEdit {
                background-color: #2b2b36;
                color: #a5d6a7;
                border: 1px solid #4f4f5f;
                border-radius: 4px;
                font-family: Consolas, monospace;
                font-size: 12px;
            }
        """)

        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        layout = QVBoxLayout(central_widget)
        
        layout.addWidget(QLabel("<h2>Excel智能合并系统</h2>"))
        
        self.lbl_folder = QLabel("No folder selected.")
        layout.addWidget(self.lbl_folder)
        
        btn_select = QPushButton("Select Folder")
        btn_select.clicked.connect(self.select_folder)
        layout.addWidget(btn_select)

        layout.addWidget(QLabel("Output File Name:"))
        self.txt_output = QLineEdit("consolidated_output.xlsx")
        layout.addWidget(self.txt_output)
        
        btn_run = QPushButton("Run Excel Consolidator / Merge")
        btn_run.clicked.connect(self.run_process)
        layout.addWidget(btn_run)
        
        self.log_area = QTextEdit()
        self.log_area.setReadOnly(True)
        layout.addWidget(self.log_area)
        
        self.selected_dir = ""

    def select_folder(self):
        folder = QFileDialog.getExistingDirectory(self, "Select Folder Containing Excel/CSV Files")
        if folder:
            self.selected_dir = folder
            self.lbl_folder.setText(f"Folder: {folder}")
            self.log_area.append(f"Selected source folder: {folder}")

    def run_process(self):
        if not self.selected_dir:
            self.log_area.append("Error: Please select a folder first.")
            return
            
        output_name = self.txt_output.text()
        output_path = os.path.join(self.selected_dir, output_name)
        
        self.log_area.append("Consolidating files...")
        
        try:
            import sys
            sys.path.append(r"D:\Programs\agent-office-forge")
            import agent_office_forge
            result = agent_office_forge.excel_merge_sheets(self.selected_dir, output_path)
            self.log_area.append(result)
        except Exception as e:
            self.log_area.append(f"Execution Error: {e}")

if __name__ == '__main__':
    app = QApplication(sys.argv)
    window = OfficeToolWindow()
    window.show()
    sys.exit(app.exec())
