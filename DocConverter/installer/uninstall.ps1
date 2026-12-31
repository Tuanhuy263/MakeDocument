$dest = Join-Path $env:LOCALAPPDATA 'Programs\DocConverter'
Remove-Item (Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs\DocConverter.lnk') -Force -ErrorAction SilentlyContinue
Remove-Item (Join-Path ([Environment]::GetFolderPath('Desktop')) 'DocConverter.lnk') -Force -ErrorAction SilentlyContinue
Remove-Item 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\DocConverter' -Recurse -Force -ErrorAction SilentlyContinue
# Delete files after this script exits
Start-Process cmd.exe -WindowStyle Hidden -ArgumentList "/c ping 127.0.0.1 -n 3 >nul & rmdir /s /q `"$dest`""
