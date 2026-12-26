const { Client, LocalAuth } = require('whatsapp-web.js');
const qrcode = require('qrcode-terminal');
const { print } = require('pdf-to-printer');
const { PDFDocument } = require('pdf-lib');
const fs = require('fs');
const path = require('path');
const { execFile } = require('child_process');

// ===== SETTINGS =====
const ALLOW_ALL = true;           // true = anyone can print
const ALLOWED = [];               // used only when ALLOW_ALL is false
const WINDOW_SECONDS = 900;       // print files sent in the last 15 minutes
const MAX_FILES = 5;              // maximum files per request
const PRINTER = '';               // empty = default printer
const TRIGGER = /\bprint\s*please\s*123\b/i;
const CHECK_SECONDS = 15;         // backup check for missed messages
// ====================

const TYPES = {
  'application/pdf': '.pdf',
  'image/jpeg': '.jpg',
  'image/png': '.png',
  'application/msword': '.doc',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document': '.docx',
  'application/vnd.ms-excel': '.xls',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': '.xlsx',
  'text/csv': '.csv',
  'text/comma-separated-values': '.csv',
};
const WORD = ['.doc', '.docx'];
const EXCEL = ['.xls', '.xlsx', '.csv'];
const folder = path.join(__dirname, 'files');
fs.mkdirSync(folder, { recursive: true });

const recent = new Map();         // chat + sender -> files seen
const seen = new Set();           // messages already handled
const printed = new Set();        // files already printed
let startTime = 0;
let checking = false;

const CHROME = [
  'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
  'C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe',
  path.join(process.env.LOCALAPPDATA || '', 'Google\\Chrome\\Application\\chrome.exe'),
].find((p) => fs.existsSync(p));
if (!CHROME) {
  console.log('Google Chrome was not found.');
  process.exit(1);
}

const client = new Client({
  authStrategy: new LocalAuth(),
  authTimeoutMs: 120000,
  puppeteer: { executablePath: CHROME, headless: false },
});

const idOf = (m) => m.id._serialized;
const chatOf = (m) => (m.fromMe ? m.to : m.from);
const senderOf = (m) => (m.fromMe ? 'me' : m.author || m.from);

// Convert a Word or Excel file to PDF using Microsoft Office (macros stay disabled)
function toPdf(input, output, isWord) {
  const word = `
$app = New-Object -ComObject Word.Application
try {
  $app.DisplayAlerts = 0
  $app.AutomationSecurity = 3
  $doc = $app.Documents.Open($env:IN_FILE, $false, $true, $false, 'x')
  $doc.ExportAsFixedFormat($env:OUT_FILE, 17)
  $doc.Close($false)
} finally { $app.Quit() }`;
  const excel = `
$app = New-Object -ComObject Excel.Application
try {
  $app.DisplayAlerts = $false
  $app.AutomationSecurity = 3
  $book = $app.Workbooks.Open($env:IN_FILE, 0, $true, [Type]::Missing, 'x')
  foreach ($sheet in $book.Worksheets) {
    try {
      $sheet.PageSetup.Zoom = $false
      $sheet.PageSetup.FitToPagesWide = 1
      $sheet.PageSetup.FitToPagesTall = $false
    } catch {}
  }
  $book.ExportAsFixedFormat(0, $env:OUT_FILE)
  $book.Close($false)
} finally { $app.Quit() }`;
  const script = "$ErrorActionPreference = 'Stop'\n" + (isWord ? word : excel);
  return new Promise((resolve, reject) => {
    execFile('powershell.exe',
      ['-NoProfile', '-NonInteractive', '-EncodedCommand',
        Buffer.from(script, 'utf16le').toString('base64')],
      { env: { ...process.env, IN_FILE: input, OUT_FILE: output },
        timeout: 120000, windowsHide: true },
      (err, stdout, stderr) =>
        (fs.existsSync(output) ? resolve() : reject(err || new Error(stderr))));
  });
}

// Build a new PDF that holds only the requested pages, e.g. "2" or "3-6" or "1,4"
async function pickPages(buffer, spec) {
  const source = await PDFDocument.load(buffer);
  const total = source.getPageCount();
  const wanted = [];
  if (spec === 'odd' || spec === 'even') {
    for (let n = spec === 'odd' ? 1 : 2; n <= total; n += 2) wanted.push(n - 1);
  } else for (const part of spec.split(',')) {
    const [a, b = a] = part.split('-').map(Number);
    for (let n = Math.max(a, 1); n <= Math.min(b, total); n++) wanted.push(n - 1);
  }
  if (wanted.length === 0) return null;
  const output = await PDFDocument.create();
  (await output.copyPages(source, wanted)).forEach((page) => output.addPage(page));
  return Buffer.from(await output.save());
}

async function handle(msg, source) {
  if (seen.has(idOf(msg))) return;
  seen.add(idOf(msg));
  try {
    const key = chatOf(msg) + '|' + senderOf(msg);
    if (msg.hasMedia) recent.set(key, [...(recent.get(key) || []), msg]);

    console.log('Got (' + source + '): ' + msg.type + ' | ' + msg.body);
    if (!TRIGGER.test(msg.body || '')) return;
    if (!ALLOW_ALL && !msg.fromMe && !ALLOWED.includes(senderOf(msg))) {
      console.log('Not allowed: ' + senderOf(msg));
      return;
    }

    // Collect files from memory and from the chat history
    let history = [];
    try {
      const chat = await msg.getChat();
      history = await chat.fetchMessages({ limit: 20 });
    } catch (e) {
      console.log('Could not read chat history: ' + e.message);
    }
    // Ignore older files in the chat that were already printed (survives a restart)
    const lastDone = Math.max(0, ...history
      .filter((m) => m.fromMe && /file\(s\) sent to the printer/.test(m.body || ''))
      .map((m) => m.timestamp));
    const fresh = history.filter((m) => m.timestamp > lastDone);
    const found = new Map();
    for (const m of [...(recent.get(key) || []), ...fresh]) {
      const age = msg.timestamp - m.timestamp;
      if (m.hasMedia && senderOf(m) === senderOf(msg) && age >= 0 &&
          age <= WINDOW_SECONDS && !printed.has(idOf(m))) {
        found.set(idOf(m), m);
      }
    }
    const files = [...found.values()]
      .sort((a, b) => a.timestamp - b.timestamp)
      .slice(-MAX_FILES);

    if (files.length === 0) {
      await msg.reply('No new file was found. Please send the file again.');
      return;
    }

    const copies = Math.min(
      Number((msg.body.match(/123\s*[( ]\s*(\d+)/) || [])[1]) || 1, 20);
    // "page 2", "page 3-6", "page 1,4" or "page 3 to 6"
    const range = msg.body.replace(/(\d)\s*to\s*(\d)/gi, '$1-$2')
      .match(/pages?\s*(\d+(?:\s*[-,]\s*\d+)*)/i);
    // "odd pages" or "even pages" takes priority over a page range
    const parity = (msg.body.match(/\b(odd|even)\b/i) || [])[1];
    const pages = parity ? parity.toLowerCase()
      : range ? range[1].replace(/\s+/g, '') : '';

    let done = 0;
    for (const m of files) {
      printed.add(idOf(m));
      const media = await m.downloadMedia();
      const ext = media && TYPES[media.mimetype];
      if (!ext) continue;                    // unsupported file type
      let file = path.join(folder, Date.now() + '_' + done + ext);
      let data = Buffer.from(media.data, 'base64');
      if (WORD.includes(ext) || EXCEL.includes(ext)) {
        fs.writeFileSync(file, data);
        const pdf = file + '.pdf';
        try {
          await toPdf(file, pdf, WORD.includes(ext));
        } catch (e) {
          console.log('Could not convert ' + file + ': ' + e.message);
          continue;
        }
        file = pdf;
        data = fs.readFileSync(pdf);
      }
      const isPdf = file.endsWith('.pdf');
      if (pages && isPdf) {
        data = await pickPages(data, pages);
        if (!data) continue;                 // the file has no such page
      }
      fs.writeFileSync(file, data);
      await print(file, {
        ...(PRINTER ? { printer: PRINTER } : {}),
        copies,
      });
      console.log('Sent to printer: ' + file + ' | pages: ' + (pages || 'all'));
      done++;
    }
    recent.set(key, []);
    const skipped = files.length - done;
    await msg.reply(
      done + ' file(s) sent to the printer.' +
      (skipped ? ' ' + skipped + ' file(s) could not be printed.' : ''));
  } catch (err) {
    console.error('Error:', err);
    await msg.reply('Sorry, printing failed. Please check and try again.').catch(() => {});
  }
}

// Backup: look at the latest chats, including "You", for missed messages
async function checkChats() {
  if (checking) return;
  checking = true;
  try {
    const chats = (await client.getChats())
      .sort((a, b) => (b.timestamp || 0) - (a.timestamp || 0))
      .slice(0, 5);
    for (const chat of chats) {
      const messages = await chat.fetchMessages({ limit: 10 });
      for (const m of messages) {
        if (m.timestamp >= startTime) await handle(m, 'check');
      }
    }
  } catch (err) {
    console.log('Check failed: ' + err.message);
  }
  checking = false;
}

client.on('qr', (qr) => qrcode.generate(qr, { small: true }));
client.on('ready', () => {
  if (startTime) return;
  startTime = Math.floor(Date.now() / 1000);
  console.log('Ready! Waiting for messages...');
  setInterval(checkChats, CHECK_SECONDS * 1000);
});
client.on('message_create', (msg) => handle(msg, 'live'));

client.initialize();
