import logging
import os
import sys
import json
from datetime import datetime

# ============================================================
# STRUCTURED LOGGING
# Provides consistent, file-backed logging with rotation support
# ============================================================

def app_root() -> str:
    """
    Returns the application root directory.
    - When frozen (PyInstaller): directory of the executable
    - When running as script: directory of this file
    """
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

def setup_logging(app_name: str, config_path: str = None) -> logging.Logger:
    """
    Setup logging for the application.
    Logs to C:\\scp\\logs\\<app_name>.log (Windows) or ./logs/<app_name>.log (Mac/Dev)
    """
    
    # 1. Determine Log Directory using app_root()
    log_dir = os.path.join(app_root(), "logs")
    
    # Check if we are running frozen (exe) or standardized InstallDir
    if sys.platform == "win32":
        # Production standard path
        prod_log_dir = r"C:\scp\logs"
        if os.path.exists(r"C:\scp"):
             # If root exists, use it. Otherwise fall back to local.
             if not os.path.exists(prod_log_dir):
                 try:
                     os.makedirs(prod_log_dir, exist_ok=True)
                 except:
                     pass
             if os.path.exists(prod_log_dir):
                 log_dir = prod_log_dir
    
    os.makedirs(log_dir, exist_ok=True)
    
    # 2. Log File Path
    log_file = os.path.join(log_dir, f"{app_name.lower()}.log")
    
    # 3. Create Logger
    logger = logging.getLogger(app_name)
    logger.setLevel(logging.INFO)
    
    # Check config for overrides (if passed)
    if config_path and os.path.exists(config_path):
        try:
            with open(config_path, "r") as f:
                cfg = json.load(f)
                lvl = cfg.get("APP", {}).get("LOG_LEVEL", "INFO").upper()
                logger.setLevel(getattr(logging, lvl, logging.INFO))
        except:
            pass

    # 4. Formatter
    formatter = logging.Formatter(
        '%(asctime)s [%(levelname)s] [%(name)s] %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S'
    )
    
    # 5. File Handler (Append mode)
    file_handler = logging.FileHandler(log_file, encoding='utf-8')
    file_handler.setFormatter(formatter)
    
    # 6. Console Handler (for dev/debugging)
    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setFormatter(formatter)
    
    # Avoid duplicate handlers
    if not logger.handlers:
        logger.addHandler(file_handler)
        logger.addHandler(console_handler)
        
    return logger
