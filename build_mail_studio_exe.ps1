$ErrorActionPreference = "Stop"
python -m pip install --upgrade pyinstaller
python -m PyInstaller --noconsole --onefile --name "Foxmail批量邮件工作台" foxmail_mail_studio.py
Write-Host "已生成: dist\Foxmail批量邮件工作台.exe"
