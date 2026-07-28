import base64
import imaplib
import json
import os
import tempfile
import threading
import time
import urllib.parse
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from tkinter import Tk, filedialog, messagebox
import xml.etree.ElementTree as ET

from foxmail_bulk_mailer import (
    EMAIL_RE,
    build_smtp_message,
    cell_value,
    column_letters_to_index,
    detect_email_column,
    detect_name_column,
    open_smtp_connection,
    read_csv_file,
    read_contacts,
    read_shared_strings,
    rows_from_table,
    render_template,
    salutation_name_from_contact,
)


APP_TITLE = "Foxmail 批量邮件工作台"
DEFAULT_HOST = "127.0.0.1"
DEFAULT_PORT = 8765
SERVER = None


DEFAULT_SETTINGS = {
    "server": "smtp.263.net",
    "port": "465",
    "security": "SSL",
    "user": "",
    "password": "",
    "sender_name": "Spyro043",
    "save_sent": "true",
    "imap_server": "imap.263.net",
    "imap_port": "993",
    "signature_html": "<p><br></p>",
}


HTML_PAGE = r"""<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Foxmail 批量邮件工作台</title>
  <style>
    :root {
      --bg: #eef3f8;
      --panel: #ffffff;
      --line: #d4deea;
      --text: #172033;
      --muted: #667085;
      --accent: #1f5eff;
      --accent-2: #0f766e;
      --danger: #b42318;
      --field: #fbfdff;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      background: var(--bg);
      color: var(--text);
      font-family: "Microsoft YaHei UI", "Segoe UI", Arial, sans-serif;
      font-size: 14px;
    }
    .app { max-width: 1480px; margin: 0 auto; padding: 22px; }
    header { display: flex; align-items: center; justify-content: space-between; margin-bottom: 14px; }
    h1 { margin: 0; font-size: 28px; letter-spacing: 0; }
    .author { color: var(--muted); font-weight: 600; }
    .grid { display: grid; grid-template-columns: minmax(620px, 1fr) minmax(430px, 0.58fr); gap: 14px; }
    .card {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 14px;
      box-shadow: 0 10px 28px rgba(21, 31, 48, 0.06);
    }
    .card h2 { margin: 0 0 10px 0; font-size: 16px; }
    .row { display: flex; align-items: center; gap: 8px; margin-bottom: 10px; flex-wrap: wrap; }
    label { color: var(--text); font-weight: 650; }
    input, select {
      height: 34px;
      border: 1px solid #c8d2df;
      background: var(--field);
      color: var(--text);
      border-radius: 5px;
      padding: 0 9px;
      font: inherit;
    }
    input[type="password"] { min-width: 180px; }
    input.flex { flex: 1; min-width: 260px; }
    button {
      height: 34px;
      border: 1px solid #b9c5d4;
      background: #f7f9fc;
      color: var(--text);
      border-radius: 5px;
      padding: 0 12px;
      font-weight: 700;
      cursor: pointer;
    }
    button.primary { background: var(--accent); color: white; border-color: var(--accent); }
    button.good { background: var(--accent-2); color: white; border-color: var(--accent-2); }
    button.danger { color: var(--danger); }
    button:disabled { opacity: 0.55; cursor: not-allowed; }
    .toolbar {
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
      padding: 8px;
      border: 1px solid var(--line);
      border-bottom: none;
      border-radius: 8px 8px 0 0;
      background: #f6f8fb;
    }
    .toolbar button { min-width: 34px; padding: 0 9px; }
    .toolbar input[type="color"] { width: 40px; padding: 3px; }
    .rich-editor {
      min-height: 360px;
      max-height: 620px;
      overflow: auto;
      padding: 18px;
      border: 1px solid var(--line);
      border-radius: 8px;
      background: white;
      outline: none;
      line-height: 1.45;
      font-family: Arial, sans-serif;
      font-size: 14px;
    }
    #signatureEditor {
      min-height: 220px;
      max-height: 420px;
      margin-top: 8px;
    }
    #editor { border-radius: 0 0 8px 8px; }
    .rich-editor img { max-width: 720px; height: auto; }
    .rich-editor a { color: #0b57d0; text-decoration: underline; }
    .section-title { display: flex; align-items: center; justify-content: space-between; margin-top: 14px; gap: 8px; }
    .section-title h2 { margin: 0; }
    .section-actions { display: flex; gap: 8px; flex-wrap: wrap; }
    .hint { color: var(--muted); font-size: 12px; margin-top: 6px; }
    .split { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; }
    .dropzone {
      border: 1px dashed #9cadc3;
      border-radius: 8px;
      padding: 10px;
      min-height: 70px;
      background: #fafdff;
    }
    .file-pill {
      display: inline-flex;
      gap: 6px;
      align-items: center;
      border: 1px solid var(--line);
      border-radius: 999px;
      padding: 5px 9px;
      margin: 3px;
      background: white;
      max-width: 100%;
    }
    .file-pill span { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; max-width: 260px; }
    table { width: 100%; border-collapse: collapse; background: white; }
    th, td { border-bottom: 1px solid #e5ebf2; padding: 8px; text-align: left; }
    th { background: #f6f8fb; position: sticky; top: 0; z-index: 1; }
    .contacts { max-height: 520px; overflow: auto; border: 1px solid var(--line); border-radius: 8px; }
    .status { white-space: pre-wrap; max-height: 180px; overflow: auto; background: #0f172a; color: #dbeafe; padding: 10px; border-radius: 8px; font-family: Consolas, monospace; font-size: 12px; }
    .count { color: var(--accent-2); font-weight: 800; }
    @media (max-width: 1060px) { .grid, .split { grid-template-columns: 1fr; } }
  </style>
</head>
<body>
  <div class="app">
    <header>
      <h1>Foxmail 批量邮件工作台</h1>
      <div class="author">Author: Spyro043</div>
    </header>

    <div class="card">
      <h2>账号与客户</h2>
      <div class="row">
        <label>263邮箱</label><input id="smtpUser" class="flex" placeholder="yourname@yourdomain.com">
        <label>密码/授权码</label><input id="smtpPass" type="password" placeholder="邮箱密码或授权码">
        <label>发件人</label><input id="senderName" value="Spyro043">
      </div>
      <div class="row">
        <label>SMTP</label><input id="smtpServer" value="smtp.263.net">
        <label>端口</label><input id="smtpPort" value="465" style="width:72px">
        <label>加密</label><select id="smtpSecurity"><option>SSL</option><option>STARTTLS</option><option>无加密</option></select>
        <button onclick="testLogin()">测试登录</button>
        <button onclick="saveSettings()">保存配置</button>
        <button onclick="selectContactsFile()">选择 Excel/CSV 客户表</button>
        <span class="count" id="selectedCount">已选择 0 / 0</span>
      </div>
      <div class="row">
        <label><input id="saveSent" type="checkbox" checked style="height:auto"> 保存到网页端已发送</label>
        <label>IMAP</label><input id="imapServer" value="imap.263.net">
        <label>端口</label><input id="imapPort" value="993" style="width:72px">
        <span class="hint">SMTP 负责发出邮件；IMAP 负责把副本同步到 263 网页端已发送。</span>
      </div>
      <div class="row" id="importOptions" style="display:none">
        <label>Sheet</label><select id="sheetSelect" onchange="refreshSheetColumns()"></select>
        <label>邮箱列</label><select id="emailColumn"></select>
        <label>客户名称列</label><select id="nameColumn"></select>
        <button onclick="loadContactsFromSelection()">按选择读取客户</button>
      </div>
    </div>

    <div class="grid" style="margin-top:14px">
      <section class="card">
        <h2>写邮件</h2>
        <div class="row">
          <label>主题</label><input id="subject" class="flex" value="您好">
        </div>
        <div class="row">
          <label>自动称呼</label><input id="salutation" class="flex" value="Dear {姓名},">
        </div>
        <div class="toolbar">
          <select id="fontName" onchange="cmd('fontName', this.value)">
            <option>Arial</option><option>Calibri</option><option>Times New Roman</option><option>Microsoft YaHei</option>
          </select>
          <select onchange="cmd('fontSize', this.value)"><option value="2">10</option><option value="3" selected>12</option><option value="4">14</option><option value="5">18</option><option value="6">24</option></select>
          <button onclick="cmd('bold')"><b>B</b></button>
          <button onclick="cmd('italic')"><i>I</i></button>
          <button onclick="cmd('underline')"><u>U</u></button>
          <input type="color" value="#000000" onchange="cmd('foreColor', this.value)">
          <button onclick="insertLink()">超链接</button>
          <button onclick="pickInlineImage()">图片</button>
          <button onclick="clearEditor()" class="danger">清空正文</button>
          <input id="inlinePicker" type="file" accept="image/*" multiple hidden onchange="insertImagesFromInput(this.files)">
        </div>
        <div id="editor" class="rich-editor" contenteditable="true">
          <p>这里填写您想发送给客户的邮件内容。</p>
          <p>祝好！</p>
          <p><br></p>
          <p>你可以直接把网页签名、图片、带链接文字复制粘贴到这里。</p>
        </div>
        <div class="hint">正文编辑区支持 Ctrl+V 粘贴网页签名、图片、超链接。图片会按当前位置进入正文，并随 SMTP 邮件内嵌发送。</div>

        <div class="section-title">
          <h2>签名区域</h2>
          <div class="section-actions">
            <button onclick="focusSignature()">粘贴/编辑签名</button>
            <button onclick="clearSignature()" class="danger">清空签名</button>
          </div>
        </div>
        <div id="signatureEditor" class="rich-editor" contenteditable="true">
          <p><br></p>
        </div>
        <div class="hint">签名区域是单独的富文本框，可以直接 Ctrl+V 粘贴网页签名、图片、超链接和背景样式；SMTP 发送时会自动追加到正文后面。</div>

        <div class="split" style="margin-top:12px">
          <div>
            <h2>附件</h2>
            <div id="attachmentDrop" class="dropzone">拖入附件、粘贴文件，或 <button onclick="document.getElementById('attachmentPicker').click()">选择附件</button></div>
            <input id="attachmentPicker" type="file" multiple hidden onchange="addAttachments(this.files)">
            <div id="attachmentList"></div>
          </div>
          <div>
            <h2>发送</h2>
            <div class="row">
              <label>每封间隔秒</label><input id="delay" value="2" style="width:72px">
              <button class="primary" onclick="previewFirst()">预览第一封</button>
              <button onclick="exportFirstEml()">导出第一封EML</button>
              <button class="good" onclick="sendSelected()">SMTP直接发送</button>
              <button onclick="resumeUnsent()">继续发送未成功</button>
            </div>
            <div class="status" id="log">等待操作...</div>
          </div>
        </div>
      </section>

      <aside class="card">
        <h2>客户选择</h2>
        <div class="row">
          <button onclick="selectAll()">全选</button>
          <button onclick="selectNone()">全不选</button>
          <label>Excel行</label><input id="rangeStart" style="width:64px"><span>到</span><input id="rangeEnd" style="width:64px">
          <button onclick="selectRange()">选择范围</button>
        </div>
        <div class="contacts">
          <table>
            <thead><tr><th>发</th><th>Excel行</th><th>称呼</th><th>邮箱</th><th>状态</th></tr></thead>
            <tbody id="contactsBody"></tbody>
          </table>
        </div>
      </aside>
    </div>
  </div>

<script>
let contacts = [];
let attachments = [];
let activeEditorId = 'editor';
let importInfo = null;

function $(id) { return document.getElementById(id); }
function log(text) { $('log').textContent += "\\n" + text; $('log').scrollTop = $('log').scrollHeight; }
function activeEditor() { return $(activeEditorId) || $('editor'); }
function rememberEditor(editorId) { activeEditorId = editorId; }
function focusSignature() { rememberEditor('signatureEditor'); $('signatureEditor').focus(); }
function cmd(name, value = null) {
  activeEditor().focus();
  document.execCommand(name, false, value);
  activeEditor().focus();
}

function fileToDataURL(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

async function insertImageFile(file) {
  const dataUrl = await fileToDataURL(file);
  activeEditor().focus();
  document.execCommand('insertHTML', false, `<img src="${dataUrl}" alt="${escapeHtml(file.name)}">`);
  activeEditor().focus();
}

async function insertImagesFromInput(files) {
  for (const file of Array.from(files || [])) {
    if (file.type.startsWith('image/')) await insertImageFile(file);
  }
  $('inlinePicker').value = '';
}

function pickInlineImage() { $('inlinePicker').click(); }

function insertLink() {
  const url = prompt('请输入链接地址，例如 https://example.com');
  if (!url) return;
  activeEditor().focus();
  const selection = window.getSelection().toString();
  if (!selection) {
    document.execCommand('insertHTML', false, `<a href="${escapeHtml(url)}">${escapeHtml(url)}</a>`);
  } else {
    document.execCommand('createLink', false, url);
  }
  activeEditor().focus();
}

function clearEditor() {
  if (confirm('确认清空正文？')) $('editor').innerHTML = '';
}

function clearSignature() {
  if (confirm('确认清空签名？')) $('signatureEditor').innerHTML = '<p><br></p>';
}

function escapeHtml(text) {
  return String(text).replace(/[&<>"']/g, ch => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));
}

for (const editorId of ['editor', 'signatureEditor']) {
  $(editorId).addEventListener('focus', () => rememberEditor(editorId));
  $(editorId).addEventListener('click', () => rememberEditor(editorId));
  $(editorId).addEventListener('paste', async (event) => {
    rememberEditor(editorId);
    const items = Array.from(event.clipboardData?.items || []);
    const hasHtml = items.some(item => item.kind === 'string' && item.type === 'text/html');
    const imageItems = items.filter(item => item.kind === 'file' && item.type.startsWith('image/'));
    if (imageItems.length && !hasHtml) {
      event.preventDefault();
      for (const item of imageItems) await insertImageFile(item.getAsFile());
      return;
    }
  });
}

function addAttachments(files) {
  for (const file of Array.from(files || [])) {
    attachments.push(file);
  }
  renderAttachments();
}

function renderAttachments() {
  $('attachmentList').innerHTML = attachments.map((file, i) =>
    `<span class="file-pill"><span>${escapeHtml(file.name)}</span><button onclick="removeAttachment(${i})">×</button></span>`
  ).join('');
}

function removeAttachment(index) { attachments.splice(index, 1); renderAttachments(); }

for (const eventName of ['dragenter','dragover']) {
  $('attachmentDrop').addEventListener(eventName, e => { e.preventDefault(); $('attachmentDrop').style.background = '#eef6ff'; });
}
for (const eventName of ['dragleave','drop']) {
  $('attachmentDrop').addEventListener(eventName, e => { e.preventDefault(); $('attachmentDrop').style.background = '#fafdff'; });
}
$('attachmentDrop').addEventListener('drop', e => addAttachments(e.dataTransfer.files));
document.addEventListener('paste', e => {
  if (document.activeElement?.classList?.contains('rich-editor')) return;
  const files = Array.from(e.clipboardData?.files || []);
  if (files.length) addAttachments(files);
});

async function api(path, data = null) {
  const response = await fetch(path, {
    method: data ? 'POST' : 'GET',
    headers: data ? {'Content-Type': 'application/json'} : undefined,
    body: data ? JSON.stringify(data) : undefined
  });
  const result = await response.json();
  if (!response.ok || result.error) throw new Error(result.error || response.statusText);
  return result;
}

async function selectContactsFile() {
  try {
    const result = await api('/api/select_contacts_file', {});
    importInfo = result;
    renderImportOptions(result);
    contacts = result.contacts;
    renderContacts();
    $('log').textContent = `已读取 ${contacts.length} 条客户记录：${result.file}`;
  } catch (err) { alert(err.message); }
}

function columnLabel(header, index) {
  return `${index + 1}列 / ${escapeHtml(header)}`;
}

function fillColumnSelect(selectId, headers, selected) {
  $(selectId).innerHTML = (headers || []).map((header, index) =>
    `<option value="${escapeHtml(header)}" ${header === selected ? 'selected' : ''}>${columnLabel(header, index)}</option>`
  ).join('');
}

function renderImportOptions(info) {
  $('importOptions').style.display = 'flex';
  const sheets = info.sheets || [];
  $('sheetSelect').innerHTML = sheets.map(sheet =>
    `<option value="${escapeHtml(sheet.name)}" ${sheet.name === info.active_sheet ? 'selected' : ''}>${escapeHtml(sheet.name)}</option>`
  ).join('');
  $('sheetSelect').disabled = sheets.length <= 1;
  fillColumnSelect('emailColumn', info.headers || [], info.email_column);
  fillColumnSelect('nameColumn', info.headers || [], info.name_column);
}

async function refreshSheetColumns() {
  if (!importInfo) return;
  try {
    const result = await api('/api/contact_columns', {sheet_name: $('sheetSelect').value});
    importInfo = {...importInfo, ...result};
    renderImportOptions(importInfo);
  } catch (err) { alert(err.message); }
}

async function loadContactsFromSelection() {
  if (!importInfo) return alert('请先选择 Excel/CSV 客户表。');
  try {
    const result = await api('/api/load_contacts', {
      sheet_name: $('sheetSelect').value,
      email_column: $('emailColumn').value,
      name_column: $('nameColumn').value
    });
    importInfo = {...importInfo, ...result};
    contacts = result.contacts;
    renderContacts();
    $('log').textContent = `已按当前 Sheet/列设置读取 ${contacts.length} 条客户记录。`;
  } catch (err) { alert(err.message); }
}

function renderContacts() {
  $('contactsBody').innerHTML = contacts.map((c, i) => `
    <tr>
      <td><input type="checkbox" ${c.selected ? 'checked' : ''} onchange="contacts[${i}].selected=this.checked; updateCount()"></td>
      <td>${c.excel_row}</td>
      <td>${escapeHtml(c.name)}</td>
      <td>${escapeHtml(c.email)}</td>
      <td title="${escapeHtml(c.last_error || '')}">${contactStatusText(c)}</td>
    </tr>
  `).join('');
  updateCount();
}

function contactStatusText(c) {
  if (!c.valid) return '无效';
  if (c.send_status === 'sent') return '已发送';
  if (c.send_status === 'failed') return `失败：${escapeHtml(c.last_error || '')}`;
  if (c.send_status === 'sending') return '发送中';
  return '未发送';
}

function updateCount() {
  const valid = contacts.filter(c => c.valid).length;
  const selected = contacts.filter(c => c.valid && c.selected).length;
  $('selectedCount').textContent = `已选择 ${selected} / ${valid}`;
}

function selectAll() { contacts.forEach(c => { if (c.valid) c.selected = true; }); renderContacts(); }
function selectNone() { contacts.forEach(c => c.selected = false); renderContacts(); }
function selectRange() {
  const start = Number($('rangeStart').value);
  const end = Number($('rangeEnd').value);
  if (!start || !end) return alert('请输入 Excel 行号。');
  const lo = Math.min(start, end), hi = Math.max(start, end);
  contacts.forEach(c => c.selected = c.valid && c.excel_row >= lo && c.excel_row <= hi);
  renderContacts();
}

function smtpSettings() {
  return {
    server: $('smtpServer').value.trim(),
    port: Number($('smtpPort').value),
    security: $('smtpSecurity').value,
    user: $('smtpUser').value.trim(),
    password: $('smtpPass').value,
    sender_name: $('senderName').value.trim(),
    save_sent: $('saveSent').checked,
    imap_server: $('imapServer').value.trim(),
    imap_port: Number($('imapPort').value || 993)
  };
}

function appSettings() {
  return {
    ...smtpSettings(),
    signature_html: $('signatureEditor').innerHTML || '<p><br></p>'
  };
}

function truthySetting(value, defaultValue = true) {
  if (value === undefined || value === null || value === '') return defaultValue;
  return ['true', '1', 'yes', 'on'].includes(String(value).toLowerCase());
}

function applySettings(settings) {
  if (!settings) return;
  $('smtpServer').value = settings.server || 'smtp.263.net';
  $('smtpPort').value = settings.port || '465';
  $('smtpSecurity').value = settings.security || 'SSL';
  $('smtpUser').value = settings.user || '';
  $('smtpPass').value = settings.password || '';
  $('senderName').value = settings.sender_name || 'Spyro043';
  $('saveSent').checked = truthySetting(settings.save_sent, true);
  $('imapServer').value = settings.imap_server || 'imap.263.net';
  $('imapPort').value = settings.imap_port || '993';
  $('signatureEditor').innerHTML = settings.signature_html || '<p><br></p>';
}

async function loadSettings() {
  try {
    const result = await api('/api/settings');
    applySettings(result.settings);
  } catch (err) {
    log('读取配置失败：' + err.message);
  }
}

async function saveSettings(showAlert = true) {
  try {
    await api('/api/settings', {smtp: appSettings()});
    if (showAlert) alert('配置已保存，下次打开会自动填写。');
  } catch (err) {
    alert('保存配置失败：' + err.message);
  }
}

async function testLogin() {
  try {
    await api('/api/test_login', {smtp: smtpSettings()});
    await saveSettings(false);
    alert('SMTP 登录成功。');
  } catch (err) { alert('SMTP 登录失败：' + err.message); }
}

window.addEventListener('DOMContentLoaded', loadSettings);

async function attachmentsPayload() {
  const payload = [];
  for (const file of attachments) {
    const dataUrl = await fileToDataURL(file);
    payload.push({name: file.name, data_url: dataUrl});
  }
  return payload;
}

function selectedContacts() { return contacts.filter(c => c.valid && c.selected); }
function resumableContacts() { return contacts.filter(c => c.valid && c.selected && c.send_status !== 'sent'); }

function updateContactResults(results) {
  for (const result of results || []) {
    const contact = contacts.find(c => c.excel_row === result.excel_row && c.email === result.email);
    if (!contact) continue;
    contact.send_status = result.ok ? 'sent' : 'failed';
    contact.last_error = result.error || '';
  }
  renderContacts();
}

function normalizedHtml(editor) {
  const html = editor.innerHTML.trim();
  if (!html || html === '<br>' || html === '<p><br></p>') return '';
  return html;
}

function combinedBodyHtml() {
  const body = normalizedHtml($('editor'));
  const signature = normalizedHtml($('signatureEditor'));
  if (!signature) return body;
  return `${body}<div class="mail-signature" style="margin-top:18px;">${signature}</div>`;
}

function combinedBodyText() {
  const body = $('editor').innerText.trim();
  const signature = $('signatureEditor').innerText.trim();
  return signature ? `${body}\n\n${signature}` : body;
}

async function previewFirst() {
  const first = selectedContacts()[0];
  if (!first) return alert('请先选择有效客户。');
  const result = await api('/api/preview', {
    contact: first,
    subject_template: $('subject').value,
    salutation_template: $('salutation').value,
    body_html: combinedBodyHtml(),
    body_text: combinedBodyText()
  });
  const preview = window.open('', '_blank', 'width=820,height=720');
  preview.document.write(result.html);
  preview.document.close();
}

async function exportFirstEml() {
  const first = selectedContacts()[0];
  if (!first) return alert('请先选择有效客户。');
  try {
    const result = await api('/api/export_eml', {
      smtp: smtpSettings(),
      contact: first,
      subject_template: $('subject').value,
      salutation_template: $('salutation').value,
      body_html: combinedBodyHtml(),
      body_text: combinedBodyText(),
      attachments: await attachmentsPayload()
    });
    alert('已导出 EML：' + result.file);
  } catch (err) { alert(err.message); }
}

async function sendSelected() {
  const selected = selectedContacts();
  if (!selected.length) return alert('请先选择有效客户。');
  if (!confirm(`确认通过 SMTP 直接发送 ${selected.length} 封邮件？`)) return;
  try {
    $('log').textContent = '开始发送...';
    const result = await api('/api/send', {
      smtp: smtpSettings(),
      contacts: selected,
      subject_template: $('subject').value,
      salutation_template: $('salutation').value,
      body_html: combinedBodyHtml(),
      body_text: combinedBodyText(),
      delay: Number($('delay').value || 2),
      attachments: await attachmentsPayload()
    });
    $('log').textContent = result.log.join('\\n');
  } catch (err) { log('发送失败：' + err.message); }
}
async function sendContacts(targets, confirmText) {
  if (!targets.length) return alert('没有需要发送的有效客户。');
  if (!confirm(confirmText(targets.length))) return;
  try {
    targets.forEach(c => { c.send_status = 'sending'; c.last_error = ''; });
    renderContacts();
    $('log').textContent = '开始发送...';
    const result = await api('/api/send', {
      smtp: smtpSettings(),
      contacts: targets,
      subject_template: $('subject').value,
      salutation_template: $('salutation').value,
      body_html: combinedBodyHtml(),
      body_text: combinedBodyText(),
      delay: Number($('delay').value || 2),
      attachments: await attachmentsPayload()
    });
    updateContactResults(result.results || []);
    for (const contact of targets) {
      if (contact.send_status === 'sending') contact.send_status = 'failed';
      if (contact.send_status === 'failed' && !contact.last_error) contact.last_error = '本次未发送，点击继续发送未成功可重试';
    }
    renderContacts();
    $('log').textContent = (result.log || []).join('\\n');
  } catch (err) {
    targets.forEach(c => {
      if (c.send_status === 'sending') {
        c.send_status = 'failed';
        c.last_error = err.message;
      }
    });
    renderContacts();
    log('发送失败：' + err.message);
  }
}

async function sendSelected() {
  const selected = selectedContacts();
  if (!selected.length) return alert('请先选择有效客户。');
  await sendContacts(selected, count => `确认通过 SMTP 直接发送 ${count} 封邮件？`);
}

async function resumeUnsent() {
  const pending = resumableContacts();
  if (!pending.length) return alert('当前勾选客户里没有未成功的邮件。');
  await sendContacts(pending, count => `继续发送 ${count} 封未成功/未发送邮件？已发送成功的不会重复发送。`);
}
</script>
</body>
</html>
"""


class MailStudioState:
    def __init__(self):
        self.contacts_path = ""
        self.active_sheet = ""
        self.temp_dir = tempfile.mkdtemp(prefix="foxmail_mail_studio_")


STATE = MailStudioState()


def json_response(handler, payload, status=200):
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    handler.send_response(status)
    handler.send_header("Content-Type", "application/json; charset=utf-8")
    handler.send_header("Content-Length", str(len(body)))
    handler.end_headers()
    handler.wfile.write(body)


def parse_json_body(handler):
    length = int(handler.headers.get("Content-Length", "0"))
    raw = handler.rfile.read(length)
    return json.loads(raw.decode("utf-8")) if raw else {}


def settings_file_path():
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    folder = os.path.join(base, "FoxmailMailStudio")
    os.makedirs(folder, exist_ok=True)
    return os.path.join(folder, "settings.json")


def load_settings():
    settings = dict(DEFAULT_SETTINGS)
    path = settings_file_path()
    if not os.path.exists(path):
        return settings
    try:
        with open(path, "r", encoding="utf-8") as handle:
            saved = json.load(handle)
        if isinstance(saved, dict):
            for key in DEFAULT_SETTINGS:
                if key in saved:
                    settings[key] = str(saved[key])
    except (OSError, json.JSONDecodeError):
        return settings
    return settings


def save_settings(settings):
    clean = dict(DEFAULT_SETTINGS)
    for key in DEFAULT_SETTINGS:
        if key in settings:
            clean[key] = str(settings.get(key) or "")
    with open(settings_file_path(), "w", encoding="utf-8") as handle:
        json.dump(clean, handle, ensure_ascii=False, indent=2)
    return clean


def parse_imap_mailbox_name(line):
    if not line:
        return None
    if isinstance(line, str):
        line = line.encode("utf-8", "ignore")
    parts = line.rsplit(b" ", 1)
    if not parts:
        return None
    name = parts[-1].strip()
    if name.startswith(b'"') and name.endswith(b'"') and len(name) >= 2:
        name = name[1:-1]
    return name or None


def find_sent_mailbox(imap):
    status, folders = imap.list()
    folders = folders or []
    for line in folders:
        if line and b"\\Sent" in line:
            mailbox = parse_imap_mailbox_name(line)
            if mailbox:
                return mailbox

    preferred_names = [
        b"Sent",
        b"Sent Messages",
        b"INBOX.Sent",
        b"INBOX/Sent",
        "&XfJT0ZAB-".encode("ascii"),  # 已发送
        "&XfJT0ZAB- &kK5O9g-".encode("ascii"),  # 已发送 邮件
    ]
    listed = [parse_imap_mailbox_name(line) for line in folders]
    listed = [name for name in listed if name]
    listed_lower = {name.lower(): name for name in listed}
    for name in preferred_names:
        if name.lower() in listed_lower:
            return listed_lower[name.lower()]

    for name in preferred_names:
        try:
            status, _ = imap.select(name, readonly=True)
            if status == "OK":
                imap.close()
                return name
        except imaplib.IMAP4.error:
            continue
    return None


def should_save_sent(smtp_cfg):
    return str(smtp_cfg.get("save_sent", "true")).lower() in ("true", "1", "yes", "on")


class SentMailboxSession:
    def __init__(self, smtp_cfg):
        self.smtp_cfg = smtp_cfg
        self.enabled = should_save_sent(smtp_cfg)
        self.imap = None
        self.mailbox = None

    def __enter__(self):
        if not self.enabled:
            return self
        server = self.smtp_cfg.get("imap_server") or "imap.263.net"
        port = int(self.smtp_cfg.get("imap_port") or 993)
        self.imap = imaplib.IMAP4_SSL(server, port)
        self.imap.login(self.smtp_cfg["user"], self.smtp_cfg["password"])
        self.mailbox = find_sent_mailbox(self.imap)
        if not self.mailbox:
            raise RuntimeError("没有找到 IMAP 已发送文件夹")
        return self

    def append(self, message):
        if not self.enabled:
            return None
        status, data = self.imap.append(self.mailbox, "\\Seen", imaplib.Time2Internaldate(time.time()), bytes(message))
        if status != "OK":
            detail = data[0].decode("utf-8", "ignore") if data else "unknown"
            raise RuntimeError(f"保存到已发送失败：{detail}")
        return self.mailbox.decode("utf-8", "ignore") if isinstance(self.mailbox, bytes) else str(self.mailbox)

    def __exit__(self, _exc_type, _exc, _tb):
        if self.imap:
            try:
                self.imap.logout()
            except imaplib.IMAP4.error:
                pass
        return False


def choose_file_dialog():
    holder = {"path": ""}

    def run_dialog():
        root = Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        holder["path"] = filedialog.askopenfilename(
            title="选择客户邮箱 Excel",
            filetypes=[("Excel/CSV", "*.xlsx *.csv"), ("Excel", "*.xlsx"), ("CSV", "*.csv"), ("All files", "*.*")],
        )
        root.destroy()

    thread = threading.Thread(target=run_dialog)
    thread.start()
    thread.join()
    return holder["path"]


def choose_save_eml_dialog(default_name):
    holder = {"path": ""}

    def run_dialog():
        root = Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        holder["path"] = filedialog.asksaveasfilename(
            title="保存 EML 邮件文件",
            defaultextension=".eml",
            initialfile=default_name,
            filetypes=[("EML email", "*.eml"), ("All files", "*.*")],
        )
        root.destroy()

    thread = threading.Thread(target=run_dialog)
    thread.start()
    thread.join()
    return holder["path"]


def xlsx_sheet_infos(path):
    with zipfile.ZipFile(path) as zf:
        workbook = ET.fromstring(zf.read("xl/workbook.xml"))
        rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    ns = {
        "a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    }
    rel_targets = {}
    for rel in rels.findall("rel:Relationship", ns):
        target = rel.attrib.get("Target", "").lstrip("/")
        if target and not target.startswith("xl/"):
            target = "xl/" + target
        rel_targets[rel.attrib.get("Id")] = target.replace("\\", "/")

    sheets = []
    for index, sheet in enumerate(workbook.findall("a:sheets/a:sheet", ns)):
        rel_id = sheet.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        name = sheet.attrib.get("name") or f"Sheet{index + 1}"
        path_in_zip = rel_targets.get(rel_id)
        if path_in_zip:
            sheets.append({"name": name, "index": index, "path": path_in_zip})
    if not sheets:
        raise ValueError("Excel 文件中没有可读取的工作表。")
    return sheets


def read_xlsx_sheet(path, sheet_name=None):
    sheets = xlsx_sheet_infos(path)
    selected = sheets[0]
    if sheet_name:
        selected = next((sheet for sheet in sheets if sheet["name"] == sheet_name), selected)
    with zipfile.ZipFile(path) as zf:
        shared_strings = read_shared_strings(zf)
        sheet_xml = zf.read(selected["path"])
    root = ET.fromstring(sheet_xml)
    ns = {"a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    table = []
    for row in root.findall(".//a:sheetData/a:row", ns):
        values_by_index = {}
        max_index = -1
        for cell in row.findall("a:c", ns):
            index = column_letters_to_index(cell.attrib.get("r", "A1"))
            values_by_index[index] = cell_value(cell, shared_strings)
            max_index = max(max_index, index)
        if max_index >= 0:
            values = [values_by_index.get(i, "") for i in range(max_index + 1)]
            if any(str(value).strip() for value in values):
                table.append(values)
    headers, rows = rows_from_table(table)
    return headers, rows, selected["name"], sheets


def contact_source_metadata(path, sheet_name=None):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xlsx":
        headers, rows, active_sheet, sheets = read_xlsx_sheet(path, sheet_name)
    elif ext == ".csv":
        headers, rows = read_csv_file(path)
        active_sheet = "CSV"
        sheets = [{"name": "CSV", "index": 0, "path": ""}]
    else:
        raise ValueError("目前支持 .xlsx 和 .csv 文件。")
    email_col = detect_email_column(headers, rows)
    name_col = detect_name_column(headers)
    return {
        "headers": headers,
        "rows": rows,
        "active_sheet": active_sheet,
        "sheets": sheets,
        "email_column": email_col,
        "name_column": name_col,
    }


def contacts_from_file(path, sheet_name=None, email_col=None, name_col=None):
    source = contact_source_metadata(path, sheet_name)
    headers = source["headers"]
    rows = source["rows"]
    email_col = email_col if email_col in headers else source["email_column"]
    name_col = name_col if name_col in headers else source["name_column"]
    contacts = []
    for index, row in enumerate(rows):
        email = row.get(email_col, "").strip()
        valid = bool(EMAIL_RE.match(email))
        name = salutation_name_from_contact(row.get(name_col, ""), email) if valid else ""
        contacts.append({
            "row": row,
            "email": email,
            "name": name,
            "excel_row": index + 2,
            "valid": valid,
            "selected": valid,
        })
    return contacts


def contacts_payload(path, sheet_name=None, email_col=None, name_col=None):
    source = contact_source_metadata(path, sheet_name)
    headers = source["headers"]
    email_col = email_col if email_col in headers else source["email_column"]
    name_col = name_col if name_col in headers else source["name_column"]
    contacts = contacts_from_file(path, source["active_sheet"], email_col, name_col)
    return {
        "file": path,
        "sheets": [{"name": sheet["name"], "index": sheet["index"]} for sheet in source["sheets"]],
        "active_sheet": source["active_sheet"],
        "headers": headers,
        "email_column": email_col,
        "name_column": name_col,
        "contacts": contacts,
    }


def html_body_for_contact(contact, salutation_template, body_html):
    salutation = render_template(salutation_template, contact["row"], contact["email"], contact["name"])
    return (
        f'<p style="margin:0 0 14px 0; line-height:1.45; font-family:Arial; font-size:11pt;">'
        f'{salutation}</p>{body_html}'
    )


def plain_body_for_contact(contact, salutation_template, body_text):
    salutation = render_template(salutation_template, contact["row"], contact["email"], contact["name"])
    return f"{salutation}\n\n{body_text.strip()}"


def write_attachment_files(attachments):
    paths = []
    for item in attachments or []:
        name = os.path.basename(item.get("name") or "attachment.bin")
        data_url = item.get("data_url", "")
        if "," not in data_url:
            continue
        payload = base64.b64decode(data_url.split(",", 1)[1])
        path = os.path.join(STATE.temp_dir, f"{int(time.time() * 1000)}_{name}")
        with open(path, "wb") as handle:
            handle.write(payload)
        paths.append(path)
    return paths


def send_mail_batch(payload):
    smtp_cfg = payload["smtp"]
    contacts = payload.get("contacts", [])
    attachment_paths = write_attachment_files(payload.get("attachments", []))
    log_lines = []
    results = []

    try:
        smtp = open_smtp_connection(smtp_cfg["server"], int(smtp_cfg["port"]), smtp_cfg["security"])
        smtp.login(smtp_cfg["user"], smtp_cfg["password"])
    except Exception as exc:
        error_text = f"SMTP 连接/登录失败：{exc}"
        log_lines.append(error_text)
        for contact in contacts:
            results.append({
                "excel_row": contact.get("excel_row"),
                "email": contact.get("email"),
                "ok": False,
                "error": error_text,
            })
        return {"ok": True, "log": log_lines, "results": results}

    sent_session = SentMailboxSession(smtp_cfg)
    sent_setup_error = None
    if sent_session.enabled:
        try:
            sent_session.__enter__()
        except Exception as exc:
            sent_setup_error = exc
            sent_session.enabled = False

    try:
        for index, contact in enumerate(contacts, start=1):
            subject = render_template(payload["subject_template"], contact["row"], contact["email"], contact["name"])
            plain = plain_body_for_contact(contact, payload["salutation_template"], payload.get("body_text", ""))
            html_body = html_body_for_contact(contact, payload["salutation_template"], payload.get("body_html", ""))
            try:
                message = build_smtp_message(
                    smtp_cfg["user"],
                    smtp_cfg.get("sender_name", ""),
                    contact["email"],
                    subject,
                    plain,
                    html_body,
                    attachment_paths,
                )
                smtp.send_message(message)
            except Exception as exc:
                error_text = str(exc)
                log_lines.append(f"发送失败 {index}/{len(contacts)}：{contact['email']}，原因：{error_text}")
                results.append({
                    "excel_row": contact.get("excel_row"),
                    "email": contact.get("email"),
                    "ok": False,
                    "error": error_text,
                })
                break

            log_line = f"已发送 {index}/{len(contacts)}：{contact['email']}"
            if should_save_sent(smtp_cfg):
                if sent_setup_error:
                    log_line += f"，但保存到已发送失败：{sent_setup_error}"
                else:
                    try:
                        mailbox = sent_session.append(message)
                        if mailbox:
                            log_line += f"，已保存到已发送：{mailbox}"
                    except Exception as sent_exc:
                        log_line += f"，但保存到已发送失败：{sent_exc}"
            log_lines.append(log_line)
            results.append({
                "excel_row": contact.get("excel_row"),
                "email": contact.get("email"),
                "ok": True,
                "error": "",
            })
            time.sleep(max(0, float(payload.get("delay") or 0)))
    finally:
        sent_session.__exit__(None, None, None)
        try:
            smtp.quit()
        except Exception:
            pass

    return {"ok": True, "log": log_lines, "results": results}


class MailStudioHandler(BaseHTTPRequestHandler):
    def log_message(self, _format, *_args):
        return

    def do_GET(self):
        if self.path == "/api/settings":
            json_response(self, {"settings": load_settings()})
            return
        if self.path == "/" or self.path.startswith("/?"):
            body = HTML_PAGE.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return
        json_response(self, {"error": "Not found"}, 404)

    def do_POST(self):
        try:
            if self.path == "/api/select_contacts_file":
                path = choose_file_dialog()
                if not path:
                    json_response(self, {"error": "未选择文件"}, 400)
                    return
                STATE.contacts_path = path
                payload = contacts_payload(path)
                STATE.active_sheet = payload["active_sheet"]
                json_response(self, payload)
                return

            payload = parse_json_body(self)
            if self.path == "/api/contact_columns":
                if not STATE.contacts_path:
                    json_response(self, {"error": "请先选择客户文件"}, 400)
                    return
                info = contact_source_metadata(STATE.contacts_path, payload.get("sheet_name") or STATE.active_sheet)
                STATE.active_sheet = info["active_sheet"]
                json_response(self, {
                    "file": STATE.contacts_path,
                    "sheets": [{"name": sheet["name"], "index": sheet["index"]} for sheet in info["sheets"]],
                    "active_sheet": info["active_sheet"],
                    "headers": info["headers"],
                    "email_column": info["email_column"],
                    "name_column": info["name_column"],
                })
                return

            if self.path == "/api/load_contacts":
                if not STATE.contacts_path:
                    json_response(self, {"error": "请先选择客户文件"}, 400)
                    return
                result = contacts_payload(
                    STATE.contacts_path,
                    payload.get("sheet_name") or STATE.active_sheet,
                    payload.get("email_column"),
                    payload.get("name_column"),
                )
                STATE.active_sheet = result["active_sheet"]
                json_response(self, result)
                return

            if self.path == "/api/settings":
                settings = save_settings(payload.get("smtp", {}))
                json_response(self, {"ok": True, "settings": settings})
                return

            if self.path == "/api/test_login":
                smtp_cfg = payload["smtp"]
                with open_smtp_connection(smtp_cfg["server"], int(smtp_cfg["port"]), smtp_cfg["security"]) as smtp:
                    smtp.login(smtp_cfg["user"], smtp_cfg["password"])
                json_response(self, {"ok": True})
                return

            if self.path == "/api/preview":
                contact = payload["contact"]
                subject = render_template(payload["subject_template"], contact["row"], contact["email"], contact["name"])
                html_body = html_body_for_contact(contact, payload["salutation_template"], payload["body_html"])
                preview_html = (
                    "<!doctype html><html><head><meta charset='utf-8'><title>邮件预览</title>"
                    "<style>body{font-family:Arial,sans-serif;padding:24px;line-height:1.45}.meta{color:#555;margin-bottom:18px}</style>"
                    f"</head><body><div class='meta'>收件人：{contact['email']}<br>主题：{subject}</div>{html_body}</body></html>"
                )
                json_response(self, {"html": preview_html})
                return

            if self.path == "/api/export_eml":
                smtp_cfg = payload["smtp"]
                contact = payload["contact"]
                attachment_paths = write_attachment_files(payload.get("attachments", []))
                subject = render_template(payload["subject_template"], contact["row"], contact["email"], contact["name"])
                plain = plain_body_for_contact(contact, payload["salutation_template"], payload.get("body_text", ""))
                html_body = html_body_for_contact(contact, payload["salutation_template"], payload.get("body_html", ""))
                message = build_smtp_message(
                    smtp_cfg.get("user") or "sender@example.com",
                    smtp_cfg.get("sender_name", ""),
                    contact["email"],
                    subject,
                    plain,
                    html_body,
                    attachment_paths,
                )
                safe_subject = "".join(ch for ch in subject if ch.isalnum() or ch in (" ", "-", "_")).strip() or "email"
                path = choose_save_eml_dialog(safe_subject[:60] + ".eml")
                if not path:
                    json_response(self, {"error": "未选择保存位置"}, 400)
                    return
                with open(path, "wb") as handle:
                    handle.write(bytes(message))
                json_response(self, {"ok": True, "file": path})
                return

            if self.path == "/api/send":
                json_response(self, send_mail_batch(payload))
                return

            if self.path == "/api/send":
                smtp_cfg = payload["smtp"]
                attachment_paths = write_attachment_files(payload.get("attachments", []))
                log_lines = []
                with open_smtp_connection(smtp_cfg["server"], int(smtp_cfg["port"]), smtp_cfg["security"]) as smtp:
                    smtp.login(smtp_cfg["user"], smtp_cfg["password"])
                    sent_session = SentMailboxSession(smtp_cfg)
                    sent_setup_error = None
                    if sent_session.enabled:
                        try:
                            sent_session.__enter__()
                        except Exception as exc:
                            sent_setup_error = exc
                            sent_session.enabled = False
                    try:
                        for index, contact in enumerate(payload["contacts"], start=1):
                            subject = render_template(payload["subject_template"], contact["row"], contact["email"], contact["name"])
                            plain = plain_body_for_contact(contact, payload["salutation_template"], payload.get("body_text", ""))
                            html_body = html_body_for_contact(contact, payload["salutation_template"], payload.get("body_html", ""))
                            message = build_smtp_message(
                                smtp_cfg["user"],
                                smtp_cfg.get("sender_name", ""),
                                contact["email"],
                                subject,
                                plain,
                                html_body,
                                attachment_paths,
                            )
                            smtp.send_message(message)
                            log_line = f"已发送 {index}/{len(payload['contacts'])}：{contact['email']}"
                            if should_save_sent(smtp_cfg):
                                if sent_setup_error:
                                    log_line += f"，但保存到已发送失败：{sent_setup_error}"
                                else:
                                    try:
                                        mailbox = sent_session.append(message)
                                        if mailbox:
                                            log_line += f"，已保存到已发送：{mailbox}"
                                    except Exception as sent_exc:
                                        log_line += f"，但保存到已发送失败：{sent_exc}"
                            log_lines.append(log_line)
                            time.sleep(max(0, float(payload.get("delay") or 0)))
                    finally:
                        sent_session.__exit__(None, None, None)
                json_response(self, {"ok": True, "log": log_lines})
                return

            json_response(self, {"error": "Unknown API"}, 404)
        except Exception as exc:
            json_response(self, {"error": str(exc)}, 500)


def find_available_server():
    for port in range(DEFAULT_PORT, DEFAULT_PORT + 20):
        try:
            server = ThreadingHTTPServer((DEFAULT_HOST, port), MailStudioHandler)
            return server, port
        except OSError:
            continue
    raise OSError("无法启动本地服务，请检查端口占用。")


def run_server_only(server):
    server.serve_forever()


def run_desktop_app():
    global SERVER
    SERVER, port = find_available_server()
    url = f"http://{DEFAULT_HOST}:{port}/"
    threading.Thread(target=run_server_only, args=(SERVER,), daemon=True).start()
    try:
        import webview

        window = webview.create_window(
            APP_TITLE,
            url,
            width=1480,
            height=920,
            min_size=(1100, 720),
            text_select=True,
        )
        webview.start(gui="qt", debug=False)
    except Exception:
        import webbrowser

        webbrowser.open(url)
        try:
            while True:
                time.sleep(1)
        except KeyboardInterrupt:
            pass
    finally:
        if SERVER:
            SERVER.shutdown()


if __name__ == "__main__":
    run_desktop_app()
