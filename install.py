import sys
import subprocess

def run():
    print("===================================================")
    print(" agent-office-forge AI Toolchain - Environment Installer ")
    print("===================================================")
    print()

    print("[1/3] Verifying Python version...")
    print(f"Python version: {sys.version}")
    print()

    print("[2/3] Installing core libraries...")
    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "--upgrade", "pip"])
        packages = ["openpyxl", "pandas", "PySide6", "pyinstaller", "python-docx", "pypdf"]
        subprocess.check_call([sys.executable, "-m", "pip", "install"] + packages)
    except subprocess.CalledProcessError as e:
        print(f"\n[ERROR] Pip installation failed: {e}")
        sys.exit(1)

    print()
    print("[3/3] Testing library imports...")
    try:
        import pandas
        import PySide6
        import docx
        import pypdf
        print("[SUCCESS] All dependencies successfully verified!")
    except ImportError as e:
        print(f"\n[ERROR] Dependency verification failed: {e}")
        sys.exit(1)

    print()
    print("===================================================")
    print(" Installation Successful! agent-office-forge is Ready. ")
    print("===================================================")

if __name__ == "__main__":
    run()
