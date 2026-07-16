# agent-office-forge: AI Agent Office Automation & Toolchain Repository

A structured repository for **AI Agent Skills (Tools)** focusing on office productivity, data processing, and rapid desktop GUI software creation.

---

## 📁 Repository Structure

```
agent-office-forge/
├── .git/                 # Local Git Repository
├── .gitignore            # Git ignore rules for PyInstaller builds
├── README.md             # This documentation file
├── install.py            # One-click environment dependencies installer
├── agent_office_forge.py # Core data processing & desktop app creation Python Skills
└── prompts/
    └── office_developer_guide.md # AI developer instructions for using the toolset

```

---

## 🚀 Getting Started

### 1. Pre-requisites
Ensure Python 3.8+ is installed on your computer and added to your system PATH.

### 2. Install Dependencies
Run the installation script to automatically set up the python environment and download all required GUI, excel, word, and PDF libraries:
```bash
python install.py
```

---

## 🛠️ Exposed AI Agent Skills

The script `agent_office_forge.py` exposes the following skills (tools) to the AI Agent:

| Skill Function | Description |
| :--- | :--- |
| `excel_merge_sheets(directory_path, output_filepath)` | Consolidates all sheets from all `.xlsx` / `.csv` files in a folder into a single file. |
| `excel_extract_keywords(filepath, keywords, search_column, output_filepath)` | Filters rows matching key tags/words to a new Excel file. |
| `excel_split_by_rows(filepath, rows_per_file, output_dir)` | Splits a giant spreadsheet into smaller files of maximum row count. |
| `excel_split_by_column(filepath, split_column, output_dir)` | Splits a spreadsheet into regional/categorical sheets based on column values. |
| `excel_quick_summary(filepath, preview_rows)` | Inspects columns, shape, and head preview of any spreadsheet. |
| `doc_read_text(filepath, max_chars)` | Extracts text from `.docx`, `.pdf`, `.txt` documents. |
| `web_scrape_rss_feed(feed_url, output_filepath)` | Crawls tech RSS feeds (like Unity Blog) and saves articles to an Excel file. |
| `web_scrape_github_repos(query, output_filepath, sort, limit)` | Searches/crawls trending GitHub repositories (C# & Unity) and saves to Excel. |
| `generate_pyside_gui_app(app_title, script_name, target_dir)` | Automatically generates a PySide6 dark-themed desktop app wrapper. |
| `build_standalone_exe(script_path, output_dir)` | Compiles any Python UI script into a single standalone `.exe` using PyInstaller. |
