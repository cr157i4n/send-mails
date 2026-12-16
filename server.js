import express from 'express';
import multer from 'multer';
import nodemailer from 'nodemailer';
import ExcelJS from 'exceljs';
import sanitizeHtml from 'sanitize-html';
import crypto from 'node:crypto';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const PORT = Number(process.env.PORT || 3000);
const DELAY_MS = Number(process.env.SEND_DELAY_MS ?? 1500);
const TEST_MODE = !process.env.SMTP_HOST;
const FROM = process.env.FROM_EMAIL
  ? { name: process.env.FROM_NAME || '', address: process.env.FROM_EMAIL }
  : process.env.SMTP_USER || 'prueba@localhost';

const EMAIL_RE = /^[^\s@<>()[\],;:"]+@[^\s@<>()[\],;:"]+\.[^\s@<>()[\],;:"]{2,}$/;

// ---------- SMTP transport ----------
const transporter = TEST_MODE
  ? nodemailer.createTransport({ jsonTransport: true })
  : nodemailer.createTransport({
      host: process.env.SMTP_HOST,
      port: Number(process.env.SMTP_PORT || 587),
      secure: process.env.SMTP_SECURE === 'true',
      auth: process.env.SMTP_USER
        ? { user: process.env.SMTP_USER, pass: process.env.SMTP_PASS }
        : undefined,
    });

const app = express();
const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 10 * 1024 * 1024 },
});

app.use(express.static(path.join(__dirname, 'public')));

// ---------- Utilities ----------
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

const escapeHtml = (s = '') =>
  String(s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');

function cellToText(value) {
  if (value == null) return '';
  if (typeof value === 'object') {
    if (value.richText) return value.richText.map((t) => t.text).join('');
    if (value.text) return String(value.text);
    if (value.hyperlink) return String(value.hyperlink).replace(/^mailto:/i, '');
    if (value.result != null) return String(value.result);
    return '';
  }
  return String(value);
}

function parseCsv(text) {
  const lines = text.replace(/^﻿/, '').split(/\r?\n/).filter((l) => l.trim());
  const sep = (lines[0]?.match(/;/g)?.length || 0) > (lines[0]?.match(/,/g)?.length || 0) ? ';' : ',';
  return lines.map((l) => l.split(sep).map((c) => c.trim().replace(/^"|"$/g, '')));
}

async function readRows(file) {
  const ext = path.extname(file.originalname).toLowerCase();
  if (ext === '.csv' || ext === '.txt') return parseCsv(file.buffer.toString('utf8'));
  if (ext !== '.xlsx') throw new Error('Formato no soportado. Usa .xlsx o .csv');

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(file.buffer);
  const sheet = wb.worksheets[0];
  if (!sheet) return [];
  const rows = [];
  sheet.eachRow({ includeEmpty: false }, (row) => {
    const values = [];
    row.eachCell({ includeEmpty: true }, (cell, col) => {
      values[col - 1] = cellToText(cell.value).trim();
    });
    rows.push(values);
  });
  return rows;
}

function extractRecipients(rows) {
  const header = (rows[0] || []).map((h) => (h || '').toLowerCase());
  const emailCol = header.findIndex((h) => /e-?mail|correo/.test(h));
  let nameCol = header.findIndex((h) => /nombre|name|cliente|contacto|persona/.test(h));

  // No "name" column: use the first column that holds text rather than emails
  if (emailCol >= 0 && nameCol < 0) {
    const width = Math.max(...rows.map((r) => r.length));
    for (let c = 0; c < width; c++) {
      if (c === emailCol) continue;
      const vals = rows.slice(1).map((r) => (r[c] || '').trim()).filter(Boolean);
      if (vals.length && vals.every((v) => !EMAIL_RE.test(v) && /[a-záéíóúñ]/i.test(v))) {
        nameCol = c;
        break;
      }
    }
  }

  const found = [];
  const invalid = [];

  if (emailCol >= 0) {
    for (const row of rows.slice(1)) {
      const email = (row[emailCol] || '').trim();
      if (!email) continue;
      const nombre = nameCol >= 0 ? (row[nameCol] || '').trim() : '';
      if (EMAIL_RE.test(email)) found.push({ email, nombre });
      else invalid.push(email);
    }
  } else {
    // No recognizable header: look for emails in every cell and use the
    // first non-email text in the same row as the name
    for (const row of rows) {
      const cells = row.map((c) => (c || '').trim());
      const nombre = cells.find((v) => v && !EMAIL_RE.test(v) && /[a-záéíóúñ]/i.test(v)) || '';
      for (const v of cells) {
        if (EMAIL_RE.test(v)) found.push({ email: v, nombre });
      }
    }
  }

  const seen = new Set();
  const recipients = found.filter((r) => {
    const k = r.email.toLowerCase();
    if (seen.has(k)) return false;
    seen.add(k);
    return true;
  });
  return { recipients, invalid, duplicates: found.length - recipients.length };
}

// {{nombre}} or {{nombre|fallback text}}, and {{email}}.
// With escape=true the values are HTML-escaped for insertion into HTML.
function personalize(text, r, escape = false) {
  const v = (s) => (escape ? escapeHtml(s) : s);
  return text
    .replace(/\{\{\s*nombre\s*(?:\|([^}]*))?\}\}/gi, (_, def) => v(r.nombre || (def ?? '').trim()))
    .replace(/\{\{\s*email\s*\}\}/gi, v(r.email));
}

// ---------- Message HTML ----------
const COLOR = /^(#[0-9a-f]{3,8}|rgba?\([\d\s.,%]+\)|[a-z]+)$/i;
const SANITIZE = {
  allowedTags: ['p', 'div', 'br', 'span', 'b', 'strong', 'i', 'em', 'u', 's', 'strike', 'font',
    'h1', 'h2', 'h3', 'ul', 'ol', 'li', 'a', 'blockquote', 'hr'],
  allowedAttributes: { a: ['href', 'target'], font: ['color', 'size', 'face'], '*': ['style', 'align'] },
  allowedSchemes: ['http', 'https', 'mailto', 'tel'],
  allowedStyles: {
    '*': {
      color: [COLOR],
      'background-color': [COLOR],
      'text-align': [/^(left|right|center|justify|start|end)$/],
      'font-size': [/^(\d+(\.\d+)?(px|em|rem|%|pt)|x?x-small|small|medium|large|x{1,3}-large)$/],
      'font-weight': [/^(bold|normal|\d{3})$/],
      'font-style': [/^(italic|normal)$/],
      'text-decoration': [/^[a-z\s-]+$/],
      'text-decoration-line': [/^[a-z\s-]+$/],
      'font-family': [/^[\w\s,"'-]+$/],
      'margin-left': [/^\d+(px|em)$/],
      'padding-left': [/^\d+(px|em)$/],
    },
  },
  transformTags: {
    a: (tag, attribs) => ({ tagName: 'a', attribs: { ...attribs, target: '_blank' } }),
  },
};

const cleanHtml = (html) => sanitizeHtml(html || '', SANITIZE);

function htmlToText(html) {
  return html
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|h[1-3]|li|blockquote)>/gi, '\n')
    .replace(/<li[^>]*>/gi, '• ')
    .replace(/<a [^>]*href="([^"]+)"[^>]*>(.*?)<\/a>/gi, '$2 ($1)')
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, '&')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

// ---------- Background sending ----------
const jobs = new Map();

async function runJob(job, { subject, message, image, imagePosition }) {
  const cid = 'imagen-principal@send-mail';

  for (const r of job.results) {
    if (job.cancelled) {
      r.status = 'cancelado';
      continue;
    }
    r.status = 'enviando';
    try {
      const htmlMessage = personalize(message, r, true);
      const textBody = htmlToText(htmlMessage);
      const imgTag = image && imagePosition !== 'attachment'
        ? `<div style="margin:16px 0"><img src="cid:${cid}" alt="" style="max-width:100%;height:auto;display:block"></div>`
        : '';
      const html = `<!DOCTYPE html><html><head><meta charset="utf-8"></head><body style="margin:0;padding:0">
      <div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:1.5;color:#222;max-width:640px">
        ${imagePosition === 'top' ? imgTag : ''}
        <div>${htmlMessage}</div>
        ${imagePosition === 'bottom' ? imgTag : ''}
      </div></body></html>`;

      const attachments = image
        ? [{
            filename: image.originalname,
            content: image.buffer,
            contentType: image.mimetype,
            ...(imagePosition !== 'attachment' ? { cid } : {}),
          }]
        : [];

      const info = await transporter.sendMail({
        from: FROM,
        to: r.nombre ? { name: r.nombre, address: r.email } : r.email,
        subject: personalize(subject, r),
        text: textBody,
        html,
        attachments,
      });
      r.status = 'enviado';
      r.messageId = info.messageId;
      job.sent++;
    } catch (err) {
      r.status = 'error';
      r.error = err.message;
      job.failed++;
    }
    if (!job.cancelled) await sleep(DELAY_MS);
  }
  job.done = true;
  job.finishedAt = new Date().toISOString();
}

// ---------- API ----------
app.get('/api/config', (req, res) => {
  res.json({
    testMode: TEST_MODE,
    host: process.env.SMTP_HOST || null,
    from: typeof FROM === 'string' ? FROM : `${FROM.name} <${FROM.address}>`,
    delayMs: DELAY_MS,
  });
});

app.get('/api/verify', async (req, res) => {
  if (TEST_MODE) return res.json({ ok: true, testMode: true });
  try {
    await transporter.verify();
    res.json({ ok: true });
  } catch (err) {
    res.status(500).json({ ok: false, error: err.message });
  }
});

app.post('/api/parse', upload.single('file'), async (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ error: 'No se recibió ningún archivo' });
    const rows = await readRows(req.file);
    res.json(extractRecipients(rows));
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

app.post('/api/send', upload.single('image'), (req, res) => {
  const subject = (req.body.subject || '').trim();
  const message = cleanHtml(req.body.message);
  const imagePosition = ['top', 'bottom', 'attachment'].includes(req.body.imagePosition)
    ? req.body.imagePosition
    : 'bottom';

  let recipients;
  try {
    recipients = JSON.parse(req.body.recipients || '[]');
  } catch {
    return res.status(400).json({ error: 'Lista de destinatarios inválida' });
  }
  recipients = recipients
    .map((r) => ({ email: String(r.email || '').trim(), nombre: String(r.nombre || '').trim() }))
    .filter((r) => EMAIL_RE.test(r.email));

  if (!subject) return res.status(400).json({ error: 'Falta el asunto' });
  if (!htmlToText(message) && !req.file) return res.status(400).json({ error: 'Falta el mensaje o la imagen' });
  if (!recipients.length) return res.status(400).json({ error: 'No hay destinatarios válidos' });
  if (req.file && !req.file.mimetype.startsWith('image/')) {
    return res.status(400).json({ error: 'El archivo adjunto debe ser una imagen' });
  }

  const id = crypto.randomUUID();
  const job = {
    id,
    total: recipients.length,
    sent: 0,
    failed: 0,
    done: false,
    cancelled: false,
    testMode: TEST_MODE,
    startedAt: new Date().toISOString(),
    results: recipients.map((r) => ({ ...r, status: 'pendiente' })),
  };
  jobs.set(id, job);
  runJob(job, { subject, message, image: req.file, imagePosition });
  res.json({ jobId: id, total: job.total });
});

app.get('/api/jobs/:id', (req, res) => {
  const job = jobs.get(req.params.id);
  if (!job) return res.status(404).json({ error: 'Envío no encontrado' });
  res.json(job);
});

app.post('/api/jobs/:id/cancel', (req, res) => {
  const job = jobs.get(req.params.id);
  if (!job) return res.status(404).json({ error: 'Envío no encontrado' });
  job.cancelled = true;
  res.json({ ok: true });
});

app.use((err, req, res, next) => {
  const msg = err.code === 'LIMIT_FILE_SIZE' ? 'El archivo supera 10 MB' : err.message;
  res.status(400).json({ error: msg });
});

app.listen(PORT, () => {
  console.log(`Send Mail listo en http://localhost:${PORT}`);
  if (TEST_MODE) console.log('MODO PRUEBA: no hay SMTP_HOST en .env, los correos NO se envían de verdad.');
});
