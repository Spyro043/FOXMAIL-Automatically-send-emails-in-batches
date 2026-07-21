$ErrorActionPreference = "Stop"
python -m pip install --upgrade pyinstaller
python -m pip install --upgrade pywebview PyQtWebEngine
python -m PyInstaller --noconsole --onedir --name "Foxmail批量邮件工作台" --hidden-import webview --hidden-import PyQt5.QtWebEngineWidgets --hidden-import PyQt5.QtWebEngineCore foxmail_mail_studio.py
Write-Host "已生成完整发布目录: dist\Foxmail批量邮件工作台\"
