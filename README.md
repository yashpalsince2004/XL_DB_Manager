# Yash System - Deployment Package

## 📦 Contents

This deployment package contains the complete Yash System for database-to-Excel data management.

## 📁 Folder Structure

```
Yash-System-Deployment/
├── bin/                    # Executable applications (macOS)
├── config/                 # Configuration files
│   └── app_config.json    # Database and app settings
├── logs/                   # Application logs (auto-created)
└── source/                 # Python source code & Windows Tools
    ├── LoadData.py
    ├── SaveData.py
    ├── RefreshData.py
    ├── ConflictResolutionDialog.py
    ├── logger.py
    ├── requirements.txt
    └── LoadDataLauncher.bas  <-- VBA Macro for Windows Excel integration
```

## 🚀 Quick Start

### For macOS Users

1. Navigate to bin/ folder
2. Double-click LoadData.app to launch the application

### For Windows Users (Excel Integration)

1. Import source/LoadDataLauncher.bas into your Excel Workbook (VBA Editor).
2. Use the macro to launch the executables (requires rebuilding exes for Windows).

### Configuration

Edit config/app_config.json to set:

- Database connection details (host, port, user, password)
- Application settings (log level, timeouts)

## 🔧 System Requirements

- macOS 10.13+ (for provided builds)
- Windows (requires rebuilding executables)
- PostgreSQL database access
- Python 3.8+ (for development/building)

## 🏗️ Building Executables with PyInstaller

### Prerequisites

**1. Install Python Dependencies:**

```bash
pip install -r source/requirements.txt
```

This installs all required packages including PyInstaller (v6.17.0).

### Building Windows Executables

#### Option 1: Using Spec Files (Recommended)

The project includes pre-configured `.spec` files for consistent builds:

```cmd
cd source
pyinstaller --noconfirm LoadData.spec
pyinstaller --noconfirm SaveData.spec
pyinstaller --noconfirm RefreshData.spec
```

#### Option 2: Direct Build

If spec files aren't available, use PyInstaller directly:

```cmd
cd source
pyinstaller --onefile --windowed --name LoadData LoadData.py
pyinstaller --onefile --windowed --name SaveData SaveData.py
pyinstaller --onefile --windowed --name RefreshData RefreshData.py
```

**PyInstaller Flags:**

- `--onefile`: Bundle everything into a single executable
- `--windowed` (or `--noconsole`): Hide console window (GUI mode)
- `--name`: Set executable name

### Building macOS Applications

```bash
cd source
pyinstaller --onefile --windowed --name LoadData LoadData.py
pyinstaller --onefile --windowed --name SaveData SaveData.py
pyinstaller --onefile --windowed --name RefreshData RefreshData.py
```

### Output Location

- **Windows**: `source/dist/*.exe` (60-70 MB each)
- **macOS**: `source/dist/*.app`

### Deployment Steps

1. **Windows**:

   ```cmd
   copy dist\LoadData.exe C:\scp\bin\
   copy dist\SaveData.exe C:\scp\bin\
   copy dist\RefreshData.exe C:\scp\bin\
   ```

2. **macOS**:

   ```bash
   cp dist/LoadData.app bin/
   cp dist/SaveData.app bin/
   cp dist/RefreshData.app bin/
   ```

3. Ensure `config/app_config.json` is accessible
4. Test the executables

### Troubleshooting

**Missing Module Errors:**

```bash
pip install <missing-package>
# Then rebuild with pyinstaller
```

**Antivirus Blocking (Windows):**

- Add PyInstaller `dist/` folder to antivirus exceptions
- Consider code signing for distribution

**Large File Size (~60-70 MB per exe):**

- Normal behavior - includes Python runtime and all dependencies
- Use `--exclude-module` flag to reduce size if needed

**Build Fails:**

- Run as Administrator (Windows)
- Check Python is in system PATH
- Ensure all dependencies are installed

For detailed Windows-specific build instructions, see [BUILD_WINDOWS.md](BUILD_WINDOWS.md)

## 📝 Notes

- **Source Code**: Available in `source/` folder for modifications
- **Logs**: Check `logs/` folder for application activity and errors
- **Configuration**: Edit `config/app_config.json` for database settings
- **Clean Comments**: All development markers removed for production readiness

---

**Version**: 1.0  
**Build Date**: 2026-01-01  
**System**: YashPal Database Management System

## 👨‍💻 Author

**Yash Pal**  
[![LinkedIn](https://img.shields.io/badge/LinkedIn-Connect-blue?style=flat&logo=linkedin)](https://linkedin.com/in/yash-pal-since2004)
