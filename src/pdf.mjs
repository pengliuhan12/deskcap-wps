// PDF visual review: render selected pages to PNG with the PDF rasterizer built into Windows
// (Windows.Data.Pdf, reached through Windows PowerShell 5.1). No npm dependencies.
import { spawn } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
export const PDF_RENDER_SCRIPT = path.resolve(HERE, '..', 'ps', 'render-pdf.ps1');

export class PdfError extends Error {
  constructor(code, message) {
    super(message);
    this.name = 'PdfError';
    this.code = code;
  }
}

function powershellPath(env) {
  const root = env.SystemRoot || (process.platform === 'win32' ? 'C:\\Windows' : '');
  if (root) {
    const full = path.join(root, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
    if (fs.existsSync(full)) return full;
  }
  return 'powershell.exe';
}

function runRenderer({ pdfPath, previewDir, startPage, maxPages, width, env, timeoutMs }) {
  return new Promise((resolve, reject) => {
    if (!fs.existsSync(PDF_RENDER_SCRIPT)) {
      reject(new PdfError('PDF_RENDER_UNAVAILABLE', `PDF renderer script not found: ${PDF_RENDER_SCRIPT}`));
      return;
    }
    const args = [
      '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass',
      '-File', PDF_RENDER_SCRIPT,
      '-PdfPath', pdfPath,
      '-OutDir', previewDir,
      '-StartPage', String(startPage),
      '-MaxPages', String(maxPages),
      '-Width', String(width),
    ];
    let child;
    try {
      child = spawn(powershellPath(env), args, { env, cwd: path.dirname(PDF_RENDER_SCRIPT), stdio: ['ignore', 'pipe', 'pipe'], windowsHide: true });
    } catch (err) {
      reject(new PdfError('PDF_RENDER_FAILED', `Could not launch the Windows PDF renderer: ${err.message}`));
      return;
    }
    let stdout = '';
    let stderr = '';
    let settled = false;
    const timer = setTimeout(() => {
      if (settled) return;
      settled = true;
      try { child.kill(); } catch { /* ignore */ }
      reject(new PdfError('PDF_RENDER_TIMEOUT', `PDF rendering timed out after ${timeoutMs} ms.`));
    }, timeoutMs);
    timer.unref?.();
    child.stdout.setEncoding('utf8');
    child.stderr.setEncoding('utf8');
    child.stdout.on('data', (chunk) => { stdout += chunk; });
    child.stderr.on('data', (chunk) => { stderr += chunk; });
    child.on('error', (err) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      reject(new PdfError('PDF_RENDER_FAILED', `Could not launch the Windows PDF renderer: ${err.message}`));
    });
    child.on('close', (code) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      let parsed = null;
      const lines = stdout.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
      for (let i = lines.length - 1; i >= 0; i--) {
        if (!lines[i].startsWith('{')) continue;
        try { parsed = JSON.parse(lines[i]); break; } catch { /* try the previous line */ }
      }
      if (!parsed) {
        const detail = (stderr.trim() || stdout.trim() || 'no output').slice(-1200);
        reject(new PdfError('PDF_RENDER_FAILED', `Windows PDF renderer failed (exit ${code}). ${detail}`));
        return;
      }
      if (parsed.ok !== true) {
        reject(new PdfError('PDF_RENDER_FAILED', parsed.error || `Windows PDF renderer failed (exit ${code}).`));
        return;
      }
      resolve(parsed);
    });
  });
}

function previewDirFor(dataDir) {
  const d = new Date();
  const p = (n) => String(n).padStart(2, '0');
  const stamp = `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}-${String(d.getMilliseconds()).padStart(3, '0')}`;
  const dir = path.join(dataDir, 'previews', `${stamp}-${crypto.randomBytes(3).toString('hex')}`);
  fs.mkdirSync(dir, { recursive: true });
  return dir;
}

/**
 * Render up to maxPages pages of a PDF into PNG files under <dataDir>/previews/...
 * Returns a JSON-safe summary plus base64 image payloads for MCP image content blocks.
 */
export async function reviewPdf({ pdfPath, startPage = 1, maxPages = 4, width = 1200, dataDir, env = process.env, timeoutMs = 90000 }) {
  if (process.platform !== 'win32') {
    throw new PdfError('UNSUPPORTED_PLATFORM', 'PDF visual review uses the Windows built-in PDF rasterizer and currently runs only on Windows.');
  }
  if (typeof dataDir !== 'string' || dataDir === '') throw new PdfError('CONFIG_ERROR', 'DeskCap data directory is not configured.');
  const previewDir = previewDirFor(dataDir);
  const raw = await runRenderer({ pdfPath, previewDir, startPage, maxPages, width, env, timeoutMs });
  const sourcePages = Array.isArray(raw.rendered_pages) ? raw.rendered_pages : [];
  if (sourcePages.length === 0) throw new PdfError('PDF_RENDER_FAILED', 'The Windows PDF renderer did not return any pages.');
  const pages = [];
  const images = [];
  for (const p of sourcePages) {
    const pngPath = typeof p.path === 'string' && p.path !== '' ? p.path : path.join(previewDir, `page-${String(p.page).padStart(3, '0')}.png`);
    let bytes;
    try {
      bytes = fs.readFileSync(pngPath);
    } catch (err) {
      throw new PdfError('PDF_RENDER_FAILED', `Rendered page ${p.page} could not be read back: ${err.message}`);
    }
    if (bytes.length < 8 || bytes[0] !== 0x89 || bytes.toString('ascii', 1, 4) !== 'PNG') {
      throw new PdfError('PDF_RENDER_FAILED', `Rendered page ${p.page} is not a PNG image.`);
    }
    pages.push({
      page: p.page,
      width: p.width,
      height: p.height,
      source_width_pt: p.source_width,
      source_height_pt: p.source_height,
      bytes: bytes.length,
      path: pngPath,
      mime_type: 'image/png',
    });
    images.push({ page: p.page, mimeType: 'image/png', data: bytes.toString('base64') });
  }
  const pageCount = Number(raw.page_count) || 0;
  const lastPage = pages[pages.length - 1].page;
  const summary = {
    pdf_path: pdfPath,
    page_count: pageCount,
    start_page: pages[0].page,
    returned_pages: pages.length,
    has_more: lastPage < pageCount,
    next_start_page: lastPage < pageCount ? lastPage + 1 : null,
    preview_dir: previewDir,
    pages,
    note: 'Each rendered page is attached as an image content block; inspect the images for clipped columns, missing charts or broken pagination.',
  };
  return { summary, images };
}
