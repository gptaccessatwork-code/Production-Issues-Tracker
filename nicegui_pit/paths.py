import sys
from pathlib import Path

APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, 'frozen', False) else Path(__file__).resolve().parent.parent
SETTINGS_PATH = APP_DIR / 'pit_settings.json'
DB_PATH = APP_DIR / 'production_issues.db'
