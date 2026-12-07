"""Build Windows binaries and a distributable zip without live data or credentials."""
from pathlib import Path
import shutil
import subprocess
import sys
import zipfile
import uuid
import datetime

ROOT = Path(__file__).resolve().parent
RELEASE = ROOT/'release'
BUILD = ROOT/'build'


def main():
    BUILD.mkdir(exist_ok=True)
    staging = BUILD / ('package_' + uuid.uuid4().hex)
    shared = [sys.executable,'-m','PyInstaller','--noconfirm','--console','--specpath',str(BUILD)]
    server = shared + ['--onedir','--name','PIT Server','--collect-all','nicegui','--copy-metadata','nicegui',
                       '--distpath',str(staging),'--workpath',str(BUILD/'server')]
    for name in ['PySide6','PyQt6','PyQt5','numpy','pandas','matplotlib','scipy','IPython']:
        server += ['--exclude-module',name]
    subprocess.run(server+[str(ROOT/'pit_server.py')],cwd=ROOT,check=True)
    subprocess.run(shared+['--onefile','--name','PIT Backup','--distpath',str(RELEASE/'backup'),
                           '--workpath',str(BUILD/'backup'),str(ROOT/'production_issues_db_backup.py')],cwd=ROOT,check=True)
    folder = RELEASE/'PIT-NiceGUI'
    if folder.exists():
        folder = RELEASE / ('PIT-NiceGUI-' + datetime.datetime.now().strftime('%Y%m%d-%H%M%S'))
    shutil.copytree(staging/'PIT Server',folder)
    shutil.copy2(RELEASE/'backup'/'PIT Backup.exe',folder)
    for filename in ['Start PIT.cmd','Set Admin Password.cmd','Back Up Now.cmd','Install PIT Tasks.ps1',
                     'Import PIT Update.cmd','PIT Release Tools.ps1',
                     'README-NiceGUI.md','pit_server.py','production_issues_db_backup.py',
                     'requirements-nicegui.txt','build_nicegui_release.py','logo.png']:
        shutil.copy2(ROOT/filename,folder)
    shutil.copytree(ROOT/'nicegui_pit',folder/'nicegui_pit',dirs_exist_ok=True,ignore=shutil.ignore_patterns('__pycache__'))
    tests = folder/'tests'
    tests.mkdir(exist_ok=True)
    shutil.copy2(ROOT/'tests'/'test_nicegui_pit.py',tests)
    # Runtime state must never enter a distribution, even after a local smoke test.
    forbidden = {'production_issues.db','pit_settings.json','logs','.nicegui','__pycache__'}
    archive = RELEASE/'PIT-NiceGUI-Windows.zip'
    with zipfile.ZipFile(archive,'w',compression=zipfile.ZIP_DEFLATED,compresslevel=6) as zip_file:
        for path in folder.rglob('*'):
            relative = path.relative_to(folder)
            if path.is_file() and not any(part in forbidden for part in relative.parts) and path.suffix not in {'.pyc','.db','.partial'}:
                zip_file.write(path,Path('PIT-NiceGUI')/relative)
    print(f'Distribution folder: {folder}\nDistribution zip: {archive}')


if __name__=='__main__':
    main()
