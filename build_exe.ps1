$ErrorActionPreference = "Stop"
python -m pip install --upgrade pyinstaller
python -m PyInstaller --noconsole --onefile --name "Foxmail批量邮件助手" foxmail_bulk_mailer.py
Write-Host "已生成: dist\Foxmail批量邮件助手.exe"
