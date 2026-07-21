$ErrorActionPreference = "Stop"

$appName = "FoxmailMailStudio"
$releaseDir = Join-Path "dist" $appName
$zipPath = Join-Path "dist" "FoxmailMailStudio_full.zip"

python -m pip install --upgrade pyinstaller
python -m pip install --upgrade pywebview PyQtWebEngine

python -m PyInstaller --noconfirm --noconsole --onedir --name $appName --hidden-import webview --hidden-import PyQt5.QtWebEngineWidgets --hidden-import PyQt5.QtWebEngineCore foxmail_mail_studio.py

Copy-Item -Path "RELEASE_README.txt" -Destination (Join-Path $releaseDir "RELEASE_README.txt") -Force
Compress-Archive -Path $releaseDir -DestinationPath $zipPath -Force

Write-Host "Release folder: $releaseDir"
Write-Host "Zip package: $zipPath"
