@echo off
chcp 65001 >nul
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$w = New-Object -ComObject WScript.Shell; $bureau = [Environment]::GetFolderPath('Desktop'); $s = $w.CreateShortcut(Join-Path $bureau 'Analyseur KoboCollect.lnk'); $s.TargetPath = Join-Path '%~dp0' 'lancer.bat'; $s.WorkingDirectory = '%~dp0'; $s.IconLocation = Join-Path '%~dp0' 'assets\logo.ico'; $s.Description = 'Analyseur KoboCollect — rapports avec graphiques et narratif'; $s.Save(); Write-Output 'Raccourci cree sur le Bureau.'"
pause
