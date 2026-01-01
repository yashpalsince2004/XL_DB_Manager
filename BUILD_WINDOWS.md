# Building Windows Executables

This guide explains how to build Windows .exe files for the Yash System.

## Prerequisites

1. Windows Machine with Python 3.8+ installed
2. Install Dependencies:
   ```cmd
   pip install -r requirements.txt
   ```

## Building Executables

### Option 1: Using .spec Files (Recommended)

The .spec files are already configured for you. Simply run:

```cmd
pyinstaller --noconfirm LoadData.spec
pyinstaller --noconfirm SaveData.spec
pyinstaller --noconfirm RefreshData.spec
```

### Option 2: Direct Build (Alternative)

If spec files don't work, build directly:

```cmd
pyinstaller --onefile --noconsole --name LoadData LoadData.py
pyinstaller --onefile --noconsole --name SaveData SaveData.py
pyinstaller --onefile --noconsole --name RefreshData RefreshData.py
```

## Output

Executables will be created in the dist/ folder:
- dist/LoadData.exe
- dist/SaveData.exe
- dist/RefreshData.exe

## Deployment

1. Copy the .exe files to C:\scp\bin\
2. Ensure config\app_config.json is present
3. Test by running the executables

## Troubleshooting

Issue: Missing modules
Solution: Install missing packages with pip install <package>

Issue: Antivirus blocking
Solution: Add exception for the dist folder or the built executables

Issue: Build fails on Windows
Solution: Try running as Administrator or check Python PATH

---
Note: The Windows executables will be approximately 60-70 MB each due to bundled dependencies.
