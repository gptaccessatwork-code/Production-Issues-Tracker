# Production Issue Tracker — NiceGUI Windows distribution

This is a 64-bit Windows application host. Python is bundled; the other PC does
not need Python installed. Keep the entire extracted folder together, including
`_internal`. Users connect with a browser; they do not run the EXE themselves.

## First setup on the host PC

1. Copy/extract the whole distribution to a permanent local folder, for example
   `C:\Apps\PIT`. Avoid a shared/network folder for the live SQLite database.
2. Stop the old tracker while you make your final merged database copy. Put your
   merged **production_issues.db** directly beside **PIT Server.exe**. No database
   is supplied in this distribution. The server refuses to silently create an
   empty replacement if the file is missing. When copying a live SQLite database,
   use a SQLite backup or stop its writer first, rather than copying only a `.db`
   whose recent transactions may still be in a `-wal` file.
3. Run **Set Admin Password.cmd**. Choose a password of at least 10 characters.
   It is stored as a salted PBKDF2 hash in `pit_settings.json`, beside the app.
4. Run **Start PIT.cmd**. On the host, browse to **http://localhost:8080**.
5. On other PCs, browse to **http://HOST-PC-NAME:8080**, replacing HOST-PC-NAME with
   the host's computer name or stable LAN IP address. Allow incoming TCP port 8080
   in the host's Windows Firewall for your company network (IT may need to do
   this). The server binds to all interfaces by default.
6. Test **Back Up Now.cmd**. It reads the database beside the backup EXE and creates
   a verified snapshot in:

   `C:\Users\kmageshkumar\OneDrive - Ichor Systems\Backups\Production Issues Tracker`

   The folder is created if needed. The latest 30 timestamped PIT backups are
   retained. SQLite's backup API supports backing up the active database, including
   WAL transactions. Check that the hosting account can write to this exact path,
   and that OneDrive is signed in there if you want the files synced to the cloud.

## Daily backup and unattended hosting

When updating an existing installation, stop the PIT server and its scheduled
server task, then replace the application files with this release. Keep your
existing `production_issues.db` and `pit_settings.json` in place; neither is
included in the zip. Restart the server afterward. Your password and database do
not need to be set up again.

The backup EXE performs one backup and exits. Use the included scheduled-task
installer on the **host PC**, from PowerShell in the extracted folder:

```powershell
powershell -ExecutionPolicy Bypass -File '.\Install PIT Tasks.ps1' -RunWhenLoggedOff
```

This prompts for the **Windows account password**, through Windows' credential
dialog, and registers `PIT Server` at Windows startup and `PIT Daily Backup` daily
at **07:00 in the host PC's Windows timezone**. The Windows password is passed to
Task Scheduler, never written into the scripts or PIT settings. Run PowerShell as
administrator if Windows requires it for the startup task. Task Scheduler's
account policy must permit batch logon. Start PIT manually now, or start the
`PIT Server` task, rather than waiting for a reboot. Use only one server instance.

To choose another daily time, append `-BackupTime '18:00'`. Without
`-RunWhenLoggedOff`, the installer uses your signed-in account, starts PIT at
sign-in and runs backups only while that account is signed in. For 24/7 operation,
use the unattended option, disable sleep on the host, and verify the tasks after
a reboot. OneDrive cloud sync depends on the OneDrive client/account being active;
the backup itself writes a local file. Task installation and the remote PC's
firewall/OneDrive configuration must be completed on that PC.

The server task has no time limit and restarts after failures. Backups retry after
failure and run missed schedules when Windows becomes available. Tasks use the
current folder path; reinstall them if you move the folder. To remove them, delete
`PIT Server` and `PIT Daily Backup` in Windows Task Scheduler. Logs are in `logs`.

## Admin lock and existing workflows

Everyone can view both workspaces, search, filter, sort, copy text, view issue
details and trends, and export Excel. **Unlock Admin** enables New Issue, edits,
bulk imports and deletions in that browser page only. All database writes check
server-side authorization. Wrong passwords are throttled after five attempts in
five minutes per client address. Admin access expires after eight hours, or when
the page disconnects/reloads or **Lock Admin** is clicked. Another visitor remains
locked even while an admin is editing.

The Engineering and Material workspaces, sidebar actions, metric cards, filters,
column order and widths, issue fields, status choices, copy-paste text, bulk Excel
template, customer/internal exports and monthly trend grouping come from PIT's
existing application. Styling follows the green NiceGUI suite palette. Select a
cell and press Ctrl+C to copy it; double-click a row to view/edit. Ctrl-click selects multiple rows;
Delete Selected asks for confirmation. A right-click opens issue actions. Tables
scroll horizontally to retain the existing wide description/solution columns.
Shared data refreshes every 30 seconds; Refresh All updates it immediately.

Browser workflows use download/upload instead of opening Excel directly on a
visitor's PC: download the bulk template, fill and save it, upload it, then confirm
Import. Export downloads the same workbook format. Exports use the active
workspace's filters, as in the desktop version; text search only affects the table.

To change/reset the admin password, run **Set Admin Password.cmd** on the host and
restart the server. Protect access to the host folder: someone who can replace
the database or settings directly can bypass the app's lock. For access beyond a
trusted LAN, have IT place the app behind HTTPS and their access controls; the
default LAN URL uses HTTP.

## Settings, backup restore and source

After first setup, edit `host` or `port` in `pit_settings.json` while PIT is stopped
to change the listening address/port. Keep `admin` and `session_secret` intact.
The path to `production_issues.db` is always the application directory, independent
of the working directory. No S: drive mapping is required.

To restore, stop PIT and its scheduled server task. Keep a copy of the current
database, replace it with a verified backup renamed `production_issues.db`, then
restart. Do not replace the database while PIT or another writer has it open.

Included source: `pit_server.py`, `nicegui_pit`, and
`production_issues_db_backup.py`. For source execution, install
`requirements-nicegui.txt` and run `py -3.13 pit_server.py`. Source execution uses
the same adjacent data/settings files. `--init-db` is an explicit option for a
new, empty tracker; it will not overwrite an existing database.

Rebuild with `py -3.13 build_nicegui_release.py` (requires PyInstaller). Automated
domain/security/backup tests: `py -3.13 -m unittest discover -s tests -v`.
Packaged build targets Windows x64; keep EXEs and their dependency folder from the
same release together.
