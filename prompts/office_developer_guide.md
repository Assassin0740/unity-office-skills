# AI Agent Developer Guide: Using agent-office-forge Tools

This system prompt instructions guide the AI Agent on how to design, execute, and compile office automation software using the `agent_office_forge` Python toolkit.

---

## 🛠️ Core AI Tool Guidelines

When you are asked to solve an office automation task (like merging files, filtering rows, or extracting keywords):

1. **Check File Structure First**: Before writing any data processing flow, call `agent_office_forge.excel_quick_summary()` or `agent_office_forge.doc_read_text()` to inspect the target files. Never assume the column names or layout of a spreadsheet.
2. **Reuse Existing Functions**: Always prefer calling the built-in functions in `agent_office_forge.py` (e.g. `excel_merge_sheets`, `excel_split_by_rows`) over writing inline file system code. This guarantees error-handling and auto-dependency setup are preserved.
3. **Handle Exceptions Gracefully**: When designing custom Python scripts, wrap file I/O operations in try-except blocks and return clear text error reports.

---

## 🖥️ Desktop GUI Software Creation Workflow

If the developer asks to package a script into a GUI desktop application:

1. **Draft the Logic**: Test the Excel data processing functions independently using a temporary script.
2. **Generate the PySide6 App**: Call `agent_office_forge.generate_pyside_gui_app(app_title, script_name, target_dir)` to automatically output the dark-themed PySide6 desktop code.
3. **Compile to Standalone EXE**: Call `agent_office_forge.build_standalone_exe(script_path, output_dir)` to run Pyinstaller and compile the GUI script into a single, portable Windows `.exe` executable.
4. **Locate the Output**: Notify the developer that the standalone executable is ready in the compiled `Dist/` folder.
