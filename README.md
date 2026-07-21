# Foxmail 批量邮件助手

这是一个 Windows 小程序，用来读取客户邮箱 Excel/CSV，并按客户姓名生成对应邮件。

## Excel 格式

支持 `.xlsx` 和 `.csv`。第一行建议写表头，例如：

| 姓名 | 邮箱 | 公司 |
| --- | --- | --- |
| 张三 | zhangsan@example.com | 示例公司 |

程序会自动识别“邮箱”列和“姓名/客户/联系人/name”等列，也可以在界面中手动选择。

## 使用方法

1. 先在 Windows 中把 Foxmail 设置为默认邮件应用。
2. 打开 `Foxmail批量邮件助手.exe`。
3. 选择 Excel/CSV 文件。
4. 填写邮件主题、开头称呼格式和邮件正文，并可在正文编辑区选择字体、字号、颜色、加粗、斜体、下划线。
5. 选择发送方式：
   - `SMTP直接发送`：登录 263 邮箱后直接发送，最稳定，不依赖 Foxmail 窗口。
   - `Foxmail草稿模式`：打开 Foxmail 草稿窗口，需要手动发送。
6. 填写签名模板。SMTP 直接发送时，软件会自动把签名追加到邮件正文后面。
7. 在客户列表里选择要发送的客户。
8. 点击“预览第一封已选邮件”确认内容。
9. 点击“开始处理已选邮件”。

界面右上角可以切换主题配色，目前内置 `石墨蓝`、`曜石灰`、`翡翠绿`、`暖白金`。

## 263 SMTP 设置

默认配置：

- SMTP 服务器：`smtp.263.net`
- SSL 端口：`465`
- STARTTLS 端口：`587`

在软件里填写 263 邮箱账号和密码/授权码后，可以先点击“测试登录”。SMTP 直接发送会真正发出邮件，请先用少量客户测试。

## 客户选择

导入客户表后，程序默认选中所有有效邮箱。你可以用这些方式调整发送名单：

- 点击客户行：选中或取消选中这一行。
- 按住 `Shift` 再点击另一行：批量选中两次点击之间的客户。
- 点击“全选”：选中全部有效邮箱。
- 点击“全不选”：取消全部选择。
- 输入 Excel 行号范围，例如 `2` 到 `50`，再点击“选择范围”：只选择这个行号范围内的有效邮箱。

注意：第 1 行通常是表头，所以第一个客户一般是 Excel 第 2 行。

默认开头称呼是 `Dear {姓名},`。正文由你直接填写，程序会自动把称呼加在正文最前面。

如果 Excel 里的姓名为空，程序会自动从邮箱识别称呼：

- `sales@sunrise-trade.com` 会识别为 `Sunrise Trade company`
- `info@abc.com` 会识别为 `ABC company`
- `john.smith@abc.com` 会识别为 `John Smith`

如果 Excel 里的姓名是英文完整姓名，程序会自动使用更适合作为邮件称呼的 first name：

- `Jonas Ericson-Nihlstorp` 会识别为 `Jonas`
- `Dmitri Kondakov` 会识别为 `Dmitri`

称呼和主题中可以使用 `{姓名}`、`{邮箱}`，也可以使用 Excel 表头作为占位符，例如 `{公司}`。

## 重要说明

Foxmail 没有稳定公开的自动发送接口，所以本工具会打开 Foxmail 邮件编辑窗口，并把正文粘贴进去。为了避免误发，邮件仍需要在 Foxmail 中检查后手动点击发送。

为了尽量保留换行、字体、字号、颜色、加粗等格式，本工具会把正文同时写入 Windows 剪贴板的 HTML 和纯文本格式，再自动粘贴到 Foxmail。生成邮件过程中请不要切换窗口；如果自动粘贴失败，可以在 Foxmail 正文区域手动按 `Ctrl+V`。

如果个别邮件窗口没有粘贴上正文，通常是 Foxmail 打开较慢、正文区域还没有获得焦点导致的。可以把界面里的“粘贴等待秒”调大，例如 `3.5` 或 `4`。

Foxmail 默认签名仍由 Foxmail 自己插入。本工具只负责把正文粘贴到邮件正文区域，不会修改你的默认签名。

SMTP 直接发送不会使用 Foxmail 默认签名。请把需要发送的签名写入软件里的“签名模板”，软件会自动追加。

如果签名来自网页在线生成器或 Foxmail 签名编辑器，并且包含图片、表格、颜色、竖线等格式：

1. 在网页或 Foxmail 签名编辑器中选中完整签名并复制。
2. 回到本软件，点击“从剪贴板导入 HTML 签名”。
3. 状态显示“已导入 HTML 签名”后，SMTP 发送会优先使用这个 HTML 签名。

签名框里的文字只是备用纯文本摘要；真正发送时会使用导入的 HTML 签名。

HTML 签名里的超链接会保留。图片会尽量自动内嵌到邮件里，支持网页图片、`file:///` 本地图片和 `data:image/...` 图片。如果复制出来的图片只是 Foxmail 内部 `cid:` 引用，并且没有真实图片路径或网页地址，软件无法凭空恢复这张图片，需要从网页签名生成器重新复制或使用带真实图片地址的 HTML。

如果导入签名后图片仍不对，点击“诊断 HTML 签名”查看软件是否读取到了 `<img src=...>` 图片地址。

## 附件和正文图片

SMTP 直接发送模式支持：

- 添加普通附件：作为邮件附件发送。
- 添加正文图片：图片会插入到正文末尾，并作为邮件内嵌图片发送。

如果需要完全自动发送，可以后续改成 SMTP 授权发送模式。

## 作者与仓库

Author: `Spyro043`

GitHub: <https://github.com/Spyro043/FOXMAIL-Automatically-send-emails-in-batches>

## 开发打包

```powershell
python -m pip install pyinstaller
python -m PyInstaller --noconsole --onefile --name "Foxmail批量邮件助手" foxmail_bulk_mailer.py
```

生成文件在 `dist/Foxmail批量邮件助手.exe`。

## 新版邮件工作台

如果需要更接近 Foxmail 写邮件窗口的体验，请使用新版工作台：

```powershell
python -m PyInstaller --noconsole --onefile --name "Foxmail批量邮件工作台" foxmail_mail_studio.py
```

生成文件在 `dist/Foxmail批量邮件工作台.exe`。

新版工作台使用浏览器富文本编辑器作为正文编辑区，支持在正文中直接粘贴网页签名、图片、超链接和带背景色的 HTML 内容，并支持附件随 SMTP 邮件发送。

工作台会优先在独立桌面窗口中打开，而不是跳转到浏览器。它使用系统 WebView/Edge WebView2 这类浏览器内核来提供接近 Foxmail 的富文本编辑能力。正式分发给多台电脑时，建议制作带 WebView2 Runtime 的安装包，或后续升级为自带浏览器内核的 Qt WebEngine 版本。
