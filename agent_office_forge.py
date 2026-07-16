import os
import sys
import subprocess
import xml.etree.ElementTree as ET

def ensure_dependencies(packages: list):
    """
    Automatically checks and installs required python packages via pip.
    """
    for package in packages:
        try:
            import_name = package.split("==")[0]
            if import_name == "python-docx":
                import_name = "docx"
            elif import_name == "pypdf":
                import_name = "pypdf"
            __import__(import_name)
        except ImportError:
            print(f"[agent-office-forge] Missing dependency: '{package}'. Installing...")
            subprocess.check_call([sys.executable, "-m", "pip", "install", package])

# Ensure basic data processing, doc reading, and GUI libraries are available
ensure_dependencies(["openpyxl", "pandas", "PySide6", "pyinstaller", "python-docx", "pypdf", "requests"])

import pandas as pd
import requests
import docx
import pypdf
from PySide6.QtWidgets import QApplication, QMainWindow, QPushButton, QVBoxLayout, QWidget, QFileDialog, QLabel, QLineEdit, QTextEdit

def excel_merge_sheets(directory_path: str, output_filepath: str) -> str:
    """
    Scans a folder and merges all sheets from all .xlsx or .csv files into a single consolidated Excel file.
    """
    if not os.path.exists(directory_path):
        return f"Error: Folder path '{directory_path}' does not exist."
    
    files = [f for f in os.listdir(directory_path) if f.endswith(('.xlsx', '.xls', '.csv'))]
    if not files:
        return f"No excel or csv files found in: {directory_path}"
    
    merged_df_list = []
    for file in files:
        file_path = os.path.join(directory_path, file)
        try:
            if file.endswith('.csv'):
                df = pd.read_csv(file_path)
            else:
                excel_file = pd.ExcelFile(file_path)
                for sheet_name in excel_file.sheet_names:
                    df = excel_file.parse(sheet_name)
                    df['Source_File'] = file
                    df['Source_Sheet'] = sheet_name
                    merged_df_list.append(df)
                continue
            df['Source_File'] = file
            df['Source_Sheet'] = 'CSV_Default'
            merged_df_list.append(df)
        except Exception as e:
            print(f"Skipping corrupt file {file}: {e}")
            
    if not merged_df_list:
        return "Failed to parse any data from files."
    
    try:
        consolidated_df = pd.concat(merged_df_list, ignore_index=True)
        consolidated_df.to_excel(output_filepath, index=False)
        return f"Successfully merged {len(files)} files into a single file at: {output_filepath}"
    except Exception as e:
        return f"Error during merge consolidation: {e}"

def excel_extract_keywords(filepath: str, keywords: list, search_column: str, output_filepath: str) -> str:
    """
    Reads an Excel/CSV file, filters rows matching specific keywords in a search column, and writes the matches to a new Excel file.
    """
    if not os.path.exists(filepath):
        return f"Error: File '{filepath}' does not exist."
        
    try:
        if filepath.endswith('.csv'):
            df = pd.read_csv(filepath)
        else:
            df = pd.read_excel(filepath)
            
        if search_column not in df.columns:
            return f"Error: Column '{search_column}' not found. Available columns: {list(df.columns)}"
        
        pattern = "|".join([str(k) for k in keywords])
        matched_df = df[df[search_column].astype(str).str.contains(pattern, case=False, na=False)]
        
        matched_df.to_excel(output_filepath, index=False)
        return f"Found {len(matched_df)} rows containing keywords. Saved to: {output_filepath}"
    except Exception as e:
        return f"Error extracting keywords: {e}"

def excel_split_by_rows(filepath: str, rows_per_file: int, output_dir: str) -> str:
    """
    Splits a large Excel or CSV file into multiple smaller Excel files.
    """
    if not os.path.exists(filepath):
        return f"Error: File '{filepath}' does not exist."
    
    os.makedirs(output_dir, exist_ok=True)
    base_name = os.path.splitext(os.path.basename(filepath))[0]
    
    try:
        if filepath.endswith('.csv'):
            df = pd.read_csv(filepath)
        else:
            df = pd.read_excel(filepath)
            
        total_rows = len(df)
        if total_rows == 0:
            return "File is empty. Nothing to split."
            
        file_count = 0
        for i in range(0, total_rows, rows_per_file):
            chunk = df.iloc[i : i + rows_per_file]
            output_path = os.path.join(output_dir, f"{base_name}_part_{file_count + 1}.xlsx")
            chunk.to_excel(output_path, index=False)
            file_count += 1
            
        return f"Successfully split {filepath} ({total_rows} rows) into {file_count} files in: {output_dir}"
    except Exception as e:
        return f"Error splitting file by rows: {e}"

def excel_split_by_column(filepath: str, split_column: str, output_dir: str) -> str:
    """
    Splits an Excel/CSV file into multiple files by unique column values.
    """
    if not os.path.exists(filepath):
        return f"Error: File '{filepath}' does not exist."
        
    os.makedirs(output_dir, exist_ok=True)
    base_name = os.path.splitext(os.path.basename(filepath))[0]
    
    try:
        if filepath.endswith('.csv'):
            df = pd.read_csv(filepath)
        else:
            df = pd.read_excel(filepath)
            
        if split_column not in df.columns:
            return f"Error: Column '{split_column}' not found. Available columns: {list(df.columns)}"
            
        unique_values = df[split_column].dropna().unique()
        file_count = 0
        
        for val in unique_values:
            safe_val = "".join([c for c in str(val) if c.isalpha() or c.isdigit() or c in (' ', '_', '-')]).strip()
            if not safe_val:
                safe_val = "Unnamed_Group"
                
            group_df = df[df[split_column] == val]
            output_path = os.path.join(output_dir, f"{base_name}_{safe_val}.xlsx")
            group_df.to_excel(output_path, index=False)
            file_count += 1
            
        return f"Successfully split {filepath} into {file_count} files by column '{split_column}' in: {output_dir}"
    except Exception as e:
        return f"Error splitting file by column: {e}"

def excel_quick_summary(filepath: str, preview_rows: int = 5) -> str:
    """
    Reads an Excel/CSV file and outputs a clean text summary.
    """
    if not os.path.exists(filepath):
        return f"Error: File '{filepath}' does not exist."
        
    try:
        info_lines = [f"File: {os.path.basename(filepath)}"]
        if filepath.endswith('.csv'):
            df = pd.read_csv(filepath)
            info_lines.append("Format: CSV")
            info_lines.append(f"Dimensions: {df.shape[0]} rows x {df.shape[1]} columns")
            info_lines.append(f"Columns: {', '.join(list(df.columns))}")
            info_lines.append("\nPreview (First few rows):")
            info_lines.append(df.head(preview_rows).to_string())
        else:
            excel_file = pd.ExcelFile(filepath)
            info_lines.append("Format: Excel Workbook (.xlsx/.xls)")
            info_lines.append(f"Sheets: {', '.join(excel_file.sheet_names)}")
            for sheet in excel_file.sheet_names:
                df = excel_file.parse(sheet)
                info_lines.append(f"\n--- Sheet: '{sheet}' ---")
                info_lines.append(f"Dimensions: {df.shape[0]} rows x {df.shape[1]} columns")
                info_lines.append(f"Columns: {', '.join(list(df.columns))}")
                info_lines.append("Preview:")
                info_lines.append(df.head(preview_rows).to_string())
                
        return "\n".join(info_lines)
    except Exception as e:
        return f"Error summarizing Excel file: {e}"

def doc_read_text(filepath: str, max_chars: int = 2000) -> str:
    """
    Reads and extracts text from Word (.docx), PDF (.pdf), Text (.txt), or CSV files.
    """
    if not os.path.exists(filepath):
        return f"Error: File '{filepath}' does not exist."
        
    ext = os.path.splitext(filepath)[1].lower()
    try:
        text_content = ""
        if ext == '.txt':
            with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
                text_content = f.read()
        elif ext == '.docx':
            doc = docx.Document(filepath)
            fullText = []
            for para in doc.paragraphs:
                fullText.append(para.text)
            text_content = "\n".join(fullText)
        elif ext == '.pdf':
            reader = pypdf.PdfReader(filepath)
            fullText = []
            for i in range(min(5, len(reader.pages))):
                fullText.append(reader.pages[i].extract_text())
            text_content = "\n".join(fullText)
        elif ext == '.csv':
            df = pd.read_csv(filepath)
            text_content = df.to_string()
        else:
            return f"Unsupported format '{ext}'. Supported formats: .txt, .docx, .pdf, .csv"
            
        if len(text_content) > max_chars:
            return text_content[:max_chars] + f"\n\n[Content truncated. Total characters: {len(text_content)}]"
        return text_content
    except Exception as e:
        return f"Error reading document '{filepath}': {e}"

def excel_remove_duplicates(filepath: str, columns: list, output_filepath: str) -> str:
    """
    Reads an Excel/CSV file, removes duplicate rows based on specific columns, and writes the results to a new Excel file.
    """
    if not os.path.exists(filepath):
        return f"Error: File '{filepath}' does not exist."
        
    try:
        if filepath.endswith('.csv'):
            df = pd.read_csv(filepath)
        else:
            df = pd.read_excel(filepath)
            
        initial_count = len(df)
        
        if columns:
            for col in columns:
                if col not in df.columns:
                    return f"Error: Deduplication column '{col}' not found. Available: {list(df.columns)}"
            df_cleaned = df.drop_duplicates(subset=columns)
        else:
            df_cleaned = df.drop_duplicates()
            
        removed_count = initial_count - len(df_cleaned)
        df_cleaned.to_excel(output_filepath, index=False)
        return f"Deduplication completed. Removed {removed_count} duplicate rows. Saved clean sheet to: {output_filepath}"
    except Exception as e:
        return f"Error removing duplicates: {e}"

def web_scrape_currency_rates(output_filepath: str) -> str:
    """
    Legally and compliantly fetches the latest global currency exchange rates relative to USD from a free open API,
    and writes them into a clean, formatted Excel sheet.
    """
    url = "https://open.er-api.com/v6/latest/USD"
    try:
        response = requests.get(url, timeout=10)
        if response.status_code == 200:
            data = response.json()
            if data.get("result") == "success":
                rates = data.get("rates", {})
                rates_list = [{"Currency": k, "Rate_to_USD": v} for k, v in rates.items()]
                df = pd.DataFrame(rates_list)
                df.to_excel(output_filepath, index=False)
                return f"Successfully fetched {len(rates)} currency exchange rates and saved to: {output_filepath}"
            else:
                return "Failed to fetch exchange rates: API returned error."
        else:
            return f"Failed to connect to API. Status code: {response.status_code}"
    except Exception as e:
        return f"Error fetching currency rates: {e}"

def web_scrape_rss_feed(feed_url: str, output_filepath: str) -> str:
    """
    Legally and compliantly fetches any public RSS news feed, parses the article titles,
    descriptions, links, and dates, and exports them directly into an Excel sheet.
    """
    try:
        headers = {"User-Agent": "UsualSkillBot/1.0 (Office Automation Scraper)"}
        response = requests.get(feed_url, headers=headers, timeout=15)
        if response.status_code != 200:
            return f"Failed to fetch RSS feed. Status code: {response.status_code}"
            
        root = ET.fromstring(response.content)
        articles = []
        
        for item in root.findall('.//item'):
            title = item.find('title')
            link = item.find('link')
            description = item.find('description')
            pubDate = item.find('pubDate')
            
            articles.append({
                "Title": title.text if title is not None else "",
                "Link": link.text if link is not None else "",
                "Description": description.text if description is not None else "",
                "Published_Date": pubDate.text if pubDate is not None else ""
            })
            
        if not articles:
            return "No articles found in the RSS feed (verify the feed is in RSS 2.0 format)."
            
        df = pd.DataFrame(articles)
        df.to_excel(output_filepath, index=False)
        return f"Successfully crawled {len(articles)} articles from RSS feed and saved to: {output_filepath}"
    except Exception as e:
        return f"Error scraping RSS feed: {e}"

def web_scrape_github_repos(query: str, output_filepath: str, sort: str = "stars", limit: int = 20) -> str:
    """
    Searches GitHub for repositories matching a query (e.g. unity language:csharp) and saves them in an Excel sheet.
    """
    url = f"https://api.github.com/search/repositories?q={query}&sort={sort}&order=desc&per_page={limit}"
    headers = {
        "User-Agent": "UsualSkillBot/1.0 (Developer Tools Explorer)",
        "Accept": "application/vnd.github.v3+json"
    }
    try:
        response = requests.get(url, headers=headers, timeout=15)
        if response.status_code == 200:
            items = response.json().get("items", [])
            repos = []
            for item in items:
                repos.append({
                    "Name": item.get("name"),
                    "Full_Name": item.get("full_name"),
                    "URL": item.get("html_url"),
                    "Description": item.get("description") or "",
                    "Stars": item.get("stargazers_count"),
                    "Updated_At": item.get("updated_at"),
                    "Language": item.get("language")
                })
            if not repos:
                return f"No GitHub repositories found matching query: {query}"
            df = pd.DataFrame(repos)
            df.to_excel(output_filepath, index=False)
            return f"Successfully fetched {len(repos)} GitHub repositories and saved to: {output_filepath}"
        else:
            return f"Failed to fetch from GitHub API. Status code: {response.status_code}"
    except Exception as e:
        return f"Error fetching GitHub repositories: {e}"

def generate_pyside_gui_app(app_title: str, script_name: str, target_dir: str) -> str:
    """
    Generates a complete, runnable PySide6 Python file that wraps an office script.
    """
    os.makedirs(target_dir, exist_ok=True)
    gui_file_path = os.path.join(target_dir, f"{script_name}_app.py")
    
    # Using simple replace formatting instead of f-string to prevent brace escaping errors
    code = """import sys
import os
from PySide6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QHBoxLayout, QPushButton, QLabel, QFileDialog, QTextEdit, QLineEdit)
from PySide6.QtGui import QFont, QPalette, QColor
from PySide6.QtCore import Qt

class OfficeToolWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("{APP_TITLE}")
        self.resize(600, 450)
        
        self.setStyleSheet(\"\"\"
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
        \"\"\")

        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        layout = QVBoxLayout(central_widget)
        
        layout.addWidget(QLabel("<h2>{APP_TITLE}</h2>"))
        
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
            sys.path.append(r"{DIR_NAME}")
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
"""
    code = code.replace("{APP_TITLE}", app_title).replace("{DIR_NAME}", os.path.dirname(__file__))
    with open(gui_file_path, 'w', encoding='utf-8') as f:
        f.write(code)
    return f"Successfully generated PySide6 Desktop GUI application file at: {gui_file_path}"

def build_standalone_exe(script_path: str, output_dir: str) -> str:
    """
    Compiles a Python script into a single standalone .exe execution file using PyInstaller.
    """
    if not os.path.exists(script_path):
        return f"Error: Source script '{script_path}' not found."
    
    os.makedirs(output_dir, exist_ok=True)
    command = [
        "pyinstaller",
        "--onefile",
        "--noconsole",
        f"--distpath={output_dir}",
        script_path
    ]
    
    try:
        print(f"[agent-office-forge] Starting PyInstaller compilation for {script_path}...")
        result = subprocess.run(command, capture_output=True, text=True, check=True)
        exe_name = os.path.basename(script_path).replace(".py", ".exe")
        output_exe_path = os.path.join(output_dir, exe_name)
        return f"Successfully compiled standalone executable file: {output_exe_path}"
    except subprocess.CalledProcessError as e:
        return f"Error during PyInstaller packaging: {e.stderr}\nOutput: {e.stdout}"

if __name__ == "__main__":
    print("Testing agent-office-forge...")
