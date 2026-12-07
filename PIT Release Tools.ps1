[CmdletBinding()]
param(
    [string]$ArchivePath,
    [string]$InstallFolder
)

$ErrorActionPreference = 'Stop'
$runtime = @('PIT Server.exe', 'PIT Backup.exe', '_internal', 'Start PIT.cmd')

function Select-ReleaseZip {
    Add-Type -AssemblyName System.Windows.Forms
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    try {
        $dialog.Title = 'Select the PIT release ZIP'
        $dialog.Filter = 'PIT release ZIP (*.zip)|*.zip'
        if ($dialog.ShowDialog() -eq 'OK') { return $dialog.FileName }
    } finally {
        $dialog.Dispose()
    }
}

function Select-InstallFolder {
    Add-Type -AssemblyName System.Windows.Forms
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    try {
        $dialog.Description = 'Select the live PIT folder containing PIT Server.exe and production_issues.db.'
        $dialog.ShowNewFolderButton = $false
        if ($dialog.ShowDialog() -eq 'OK') { return $dialog.SelectedPath }
    } finally {
        $dialog.Dispose()
    }
}

function Expand-PitRuntime($archive, $stage) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($archive)
    try {
        foreach ($entry in $zip.Entries) {
            $name = $entry.FullName
            if (!$name.StartsWith('PIT-NiceGUI/')) { continue }
            $relative = $name.Substring('PIT-NiceGUI/'.Length)
            if ($relative.EndsWith('/') -or !$relative) { continue }
            if ($relative -notin $runtime -and !$relative.StartsWith('_internal/')) { continue }
            $parts = $relative.Split('/')
            foreach ($part in $parts) {
                if (!$part -or $part -match '[. ]$' -or $part.IndexOfAny([IO.Path]::GetInvalidFileNameChars()) -ge 0) {
                    throw "Invalid path in release ZIP: $name"
                }
            }
            $path = Join-Path $stage ($parts -join [IO.Path]::DirectorySeparatorChar)
            [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
            [System.IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $path, $false)
        }
    } finally {
        $zip.Dispose()
    }
    foreach ($item in $runtime) {
        if (!(Test-Path -LiteralPath (Join-Path $stage $item))) {
            throw "The ZIP is missing $item. Select a complete Windows release ZIP."
        }
    }
    if (!(Get-ChildItem -LiteralPath (Join-Path $stage '_internal') -Filter 'python3*.dll' -File)) {
        throw 'The ZIP is missing the bundled Python runtime.'
    }
}

function Assert-PitStopped($folder) {
    foreach ($name in $runtime[0..1]) {
        $target = Join-Path $folder $name
        if (!(Test-Path -LiteralPath $target -PathType Leaf)) { continue }
        $instances = Get-CimInstance Win32_Process -Filter "Name = '$name'"
        if ($instances | Where-Object { !$_.ExecutablePath -or $_.ExecutablePath -eq $target }) {
            throw "Stop $name for this installation and retry. If PIT runs through Task Scheduler, end its task and wait for it to stop."
        }
    }
}

function Install-PitRuntime($archive, $folder) {
    $id = [guid]::NewGuid().ToString('N').Substring(0, 8)
    $lock = [IO.File]::Open((Join-Path $folder '.pit-update.lock'), 'OpenOrCreate', 'ReadWrite', 'None')
    $stage = Join-Path $folder ".pit-stage-$id"
    $previous = Join-Path $folder ".pit-previous-$id"
    $moved = @()
    $installed = @()
    try {
        [void][IO.Directory]::CreateDirectory($stage)
        Write-Host 'Preparing the release...'
        Expand-PitRuntime $archive $stage
        Assert-PitStopped $folder
        foreach ($item in $runtime) {
            $current = Join-Path $folder $item
            if (Test-Path -LiteralPath $current) {
                [void][IO.Directory]::CreateDirectory($previous)
                Move-Item -LiteralPath $current -Destination $previous
                $moved += $item
            }
        }
        # Install the server executable last so it can only launch with its new dependencies present.
        foreach ($item in $runtime[2, 3, 1, 0]) {
            Move-Item -LiteralPath (Join-Path $stage $item) -Destination $folder
            $installed += $item
        }
        if ($moved) { Write-Host "Previous application files: $previous" }
    } catch {
        $failure = $_
        try {
            foreach ($item in $installed) {
                Move-Item -LiteralPath (Join-Path $folder $item) -Destination $stage
            }
            foreach ($item in $runtime[2, 3, 1, 0] | Where-Object { $_ -in $moved }) {
                Move-Item -LiteralPath (Join-Path $previous $item) -Destination $folder
            }
        } catch {
            throw "Update failed: $failure. Automatic rollback also failed: $_. Previous files are in $previous."
        }
        throw $failure
    } finally {
        if (Test-Path -LiteralPath $stage -PathType Container) {
            # This is the unique staging directory created under the selected installation.
            $resolvedStage = (Resolve-Path -LiteralPath $stage).Path
            if ($resolvedStage -eq $stage -and [IO.Path]::GetDirectoryName($resolvedStage) -eq $folder) {
                Remove-Item -LiteralPath $resolvedStage -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
        $lock.Dispose()
    }
}

if (!$ArchivePath) {
    $bundledZip = Join-Path $PSScriptRoot 'PIT-NiceGUI-Windows.zip'
    if (Test-Path -LiteralPath $bundledZip -PathType Leaf) { $ArchivePath = $bundledZip }
}
if (!$ArchivePath) { $ArchivePath = Select-ReleaseZip }
if (!$ArchivePath) { return }
$archive = (Resolve-Path -LiteralPath $ArchivePath).Path

if (!$InstallFolder -and (Test-Path -LiteralPath (Join-Path $PSScriptRoot 'production_issues.db'))) {
    $InstallFolder = $PSScriptRoot
}
if (!$InstallFolder) { $InstallFolder = Select-InstallFolder }
if (!$InstallFolder) { return }
$folder = (Resolve-Path -LiteralPath $InstallFolder).Path
foreach ($file in @('PIT Server.exe', 'production_issues.db', 'pit_settings.json')) {
    if (!(Test-Path -LiteralPath (Join-Path $folder $file) -PathType Leaf)) {
        throw "The selected folder is not an existing PIT installation. Missing $file."
    }
}
Assert-PitStopped $folder
Install-PitRuntime $archive $folder
Write-Host 'Update installed. Start PIT as usual.'
