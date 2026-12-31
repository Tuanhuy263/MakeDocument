# DocConverter per-user installer (no admin rights needed)
$ErrorActionPreference = 'Stop'
$src = $PSScriptRoot
$dest = Join-Path $env:LOCALAPPDATA 'Programs\DocConverter'
New-Item -ItemType Directory -Force $dest | Out-Null
Copy-Item (Join-Path $src 'DocConverter.App.exe') $dest -Force
Copy-Item (Join-Path $src 'questpdf_fonts_lato.br') $dest -Force
Copy-Item (Join-Path $src 'uninstall.ps1') $dest -Force

$exe = Join-Path $dest 'DocConverter.App.exe'
$ws = New-Object -ComObject WScript.Shell
$menu = Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs'
$lnk = $ws.CreateShortcut((Join-Path $menu 'DocConverter.lnk'))
$lnk.TargetPath = $exe; $lnk.WorkingDirectory = $dest; $lnk.Save()
$desk = $ws.CreateShortcut((Join-Path ([Environment]::GetFolderPath('Desktop')) 'DocConverter.lnk'))
$desk.TargetPath = $exe; $desk.WorkingDirectory = $dest; $desk.Save()

# Register in "Apps & features"
$key = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\DocConverter'
New-Item -Force $key | Out-Null
Set-ItemProperty $key DisplayName 'DocConverter'
Set-ItemProperty $key DisplayVersion '1.0.0'
Set-ItemProperty $key Publisher 'DocConverter'
Set-ItemProperty $key InstallLocation $dest
Set-ItemProperty $key DisplayIcon $exe
Set-ItemProperty $key UninstallString "powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$dest\uninstall.ps1`""

Add-Type -AssemblyName System.Windows.Forms
$r = [System.Windows.Forms.MessageBox]::Show('DocConverter was installed. Start it now?', 'DocConverter Setup', 'YesNo', 'Information')
if ($r -eq 'Yes') { Start-Process $exe }
