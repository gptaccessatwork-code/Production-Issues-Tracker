"""Portable NiceGUI host. Data/config live beside this script or PIT Server.exe."""
from __future__ import annotations
import argparse
import getpass
import logging
import os
from logging.handlers import RotatingFileHandler
from multiprocessing import freeze_support
import sys
from nicegui_pit.paths import APP_DIR, DB_PATH
from nicegui_pit.security import load_settings, save_password


def main():
    parser = argparse.ArgumentParser(description='AMAT Production Issue Tracker server')
    action = parser.add_mutually_exclusive_group()
    action.add_argument('--set-admin-password', action='store_true')
    action.add_argument('--init-db', action='store_true', help='Create an empty database for a new installation')
    action.add_argument('--init-sample-db', action='store_true', help='Create a database with synthetic sample issues')
    parser.add_argument('--port', type=int)
    parser.add_argument('--host')
    args = parser.parse_args()
    logs = APP_DIR / 'logs'
    logs.mkdir(exist_ok=True)
    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(name)s: %(message)s',
                        handlers=[RotatingFileHandler(logs / 'pit_server.log', maxBytes=2_000_000, backupCount=3, encoding='utf-8'), logging.StreamHandler()])
    if args.set_admin_password:
        password = getpass.getpass('New admin password (at least 10 characters): ')
        confirmation = getpass.getpass('Confirm admin password: ')
        if password != confirmation:
            raise ValueError('Passwords do not match. Nothing was changed.')
        save_password(password, default_host=args.host or '0.0.0.0')
        print('Admin password saved. Restart PIT Server if it is running.')
        return
    if args.init_db or args.init_sample_db:
        from nicegui_pit import core
        DB_PATH.touch(exist_ok=False)
        try:
            core.init_db()
            if args.init_sample_db:
                core.seed_sample_issues()
        except Exception:
            DB_PATH.unlink()
            raise
        print('Created production_issues.db beside the app.')
        return
    settings = load_settings()
    if not DB_PATH.is_file():
        raise FileNotFoundError('Copy your merged production_issues.db beside PIT Server.exe before starting.')
    os.environ['NICEGUI_STORAGE_PATH'] = str(APP_DIR / '.nicegui')
    from nicegui import ui
    from nicegui_pit import core
    from nicegui_pit.web import register_pages
    with core._db() as conn:
        if conn.execute('PRAGMA quick_check').fetchone()[0] != 'ok':
            raise RuntimeError('SQLite integrity check failed. Restore a verified database backup.')
        if not conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='issues'").fetchone():
            raise RuntimeError('This database does not contain the PIT issues table.')
    core.init_db()
    register_pages()
    port = args.port or int(settings.get('port', 8080))
    logging.info('Starting PIT on port %s with the database beside the application', port)
    ui.run(host=args.host or settings.get('host','0.0.0.0'), port=port, title='AMAT Production Issue Tracker',
           reload=False, show=False, dark=True, storage_secret=settings['session_secret'])


if __name__ == '__main__':
    freeze_support()
    try:
        main()
    except Exception:
        logging.exception('PIT could not start')
        sys.exit(1)
