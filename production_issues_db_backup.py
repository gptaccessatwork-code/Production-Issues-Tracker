"""SQLite-safe daily backup; runnable standalone and as a small frozen executable."""
from __future__ import annotations
import argparse
from contextlib import closing
from datetime import datetime
import logging
import re
from pathlib import Path
import sqlite3
import sys

APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, 'frozen', False) else Path(__file__).resolve().parent
SOURCE = APP_DIR / 'production_issues.db'
DEST_DIR = Path(r'C:\Users\kmageshkumar\OneDrive - Ichor Systems\Backups\Production Issues Tracker')
MAX_BACKUPS = 30


def run_backup(source=SOURCE, destination=DEST_DIR, max_backups=MAX_BACKUPS):
    source, destination = Path(source).resolve(), Path(destination).resolve()
    if max_backups < 1:
        raise ValueError('Backup retention must be at least 1.')
    if not source.is_file():
        raise FileNotFoundError(f'Database not found beside the application: {source}')
    if source.parent == destination:
        raise ValueError('Choose a backup folder separate from the live database.')
    destination.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime('%Y-%m-%d_%H%M%S_%f')
    target = destination / f'backup_{stamp}.db'
    temporary = target.with_suffix('.partial')
    try:
        with closing(sqlite3.connect(f'{source.as_uri()}?mode=ro', uri=True, timeout=30)) as live:
            with closing(sqlite3.connect(temporary)) as backup:
                live.backup(backup, pages=256, sleep=0.1)
                if backup.execute('PRAGMA integrity_check').fetchone()[0] != 'ok':
                    raise RuntimeError('Backup failed SQLite integrity verification.')
        temporary.replace(target)
    except Exception:
        temporary.unlink(missing_ok=True)
        raise
    logging.info('Created and verified %s', target.name)
    files = sorted((f for f in destination.glob('backup_*.db')
                    if re.fullmatch(r'backup_\d{4}-\d{2}-\d{2}_\d{6}(?:_\d{6})?\.db', f.name)), key=lambda f: f.name)
    for old in files[:-max_backups]:
        old.unlink()
        logging.info('Removed expired backup %s', old.name)
    return target


def main():
    parser = argparse.ArgumentParser(description='Back up the PIT database safely while the app is running')
    parser.add_argument('--source', type=Path, default=SOURCE)
    parser.add_argument('--destination', type=Path, default=DEST_DIR)
    parser.add_argument('--keep', type=int, default=MAX_BACKUPS)
    args = parser.parse_args()
    logs = APP_DIR / 'logs'
    logs.mkdir(exist_ok=True)
    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s',
                        handlers=[logging.FileHandler(logs/'pit_backup.log',encoding='utf-8'), logging.StreamHandler()])
    try:
        run_backup(args.source, args.destination, args.keep)
        return 0
    except Exception:
        logging.exception('PIT backup failed; existing backups retained')
        return 1


if __name__ == '__main__':
    sys.exit(main())
