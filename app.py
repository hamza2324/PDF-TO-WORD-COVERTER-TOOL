# ============================================================
# PDF TO WORD CONVERTER — by Hamza Jadoon | HJ Automations
# ============================================================
# REPLIT DEPLOYMENT:
#   1. Upload this file + requirements.txt to Replit
#   2. Click "Run" — no API keys needed, 100% free
#   3. Install deps: pip install -r requirements.txt
#   4. Tesseract is auto-installed via nixpkgs on Replit
#      Add to replit.nix: pkgs.tesseract4  pkgs.poppler_utils
# ============================================================

import os
import re
import uuid
import io
import tempfile
import traceback
from pathlib import Path

from flask import Flask, request, jsonify, send_file, render_template_string
import fitz  # PyMuPDF
from pdf2docx import Converter
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
import requests

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50 MB max upload

# ─── HTML UI ──────────────────────────────────────────────────────────────────

HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>PDF to Word | HJ Automations</title>
<link href="https://fonts.googleapis.com/css2?family=Syne:wght@400;700;800&family=DM+Sans:wght@300;400;500&display=swap" rel="stylesheet"/>
<style>
  :root {
    --bg: #080c10;
    --surface: #0f1419;
    --surface2: #161d26;
    --border: #1e2a38;
    --accent: #3b82f6;
    --accent2: #06b6d4;
    --green: #10b981;
    --red: #ef4444;
    --text: #e8edf2;
    --muted: #5a7089;
    --radius: 14px;
  }
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    font-family: 'DM Sans', sans-serif;
    background: var(--bg);
    color: var(--text);
    min-height: 100vh;
    padding: 48px 20px 80px;
    display: flex;
    flex-direction: column;
    align-items: center;
    background-image:
      radial-gradient(ellipse 80% 50% at 50% -10%, rgba(59,130,246,0.12) 0%, transparent 60%),
      radial-gradient(ellipse 60% 40% at 80% 90%, rgba(6,182,212,0.07) 0%, transparent 50%);
  }
  .wrap { width: 100%; max-width: 680px; }

  /* HEADER */
  .brand-tag {
    font-family: 'Syne', sans-serif;
    font-size: 0.7rem;
    font-weight: 700;
    letter-spacing: 5px;
    text-transform: uppercase;
    color: var(--accent2);
    text-align: center;
    margin-bottom: 10px;
    opacity: 0.85;
  }
  h1 {
    font-family: 'Syne', sans-serif;
    font-size: clamp(1.9rem, 5vw, 2.6rem);
    font-weight: 800;
    text-align: center;
    line-height: 1.15;
    margin-bottom: 10px;
  }
  h1 .hi { color: var(--accent); }
  .subtitle {
    text-align: center;
    color: var(--muted);
    font-size: 0.9rem;
    margin-bottom: 44px;
    font-weight: 300;
  }

  /* CARD */
  .card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 32px;
    margin-bottom: 16px;
    position: relative;
    overflow: hidden;
  }
  .card::before {
    content: '';
    position: absolute;
    inset: 0;
    border-radius: var(--radius);
    background: linear-gradient(135deg, rgba(59,130,246,0.03) 0%, transparent 60%);
    pointer-events: none;
  }

  /* DROP ZONE */
  #dropzone {
    border: 2px dashed var(--border);
    border-radius: 12px;
    padding: 52px 24px;
    text-align: center;
    cursor: pointer;
    transition: border-color 0.25s, background 0.25s;
    position: relative;
  }
  #dropzone:hover, #dropzone.drag-over {
    border-color: var(--accent);
    background: rgba(59,130,246,0.04);
  }
  #dropzone input[type="file"] {
    position: absolute; inset: 0; opacity: 0; cursor: pointer; width: 100%; height: 100%;
  }
  .dz-icon {
    font-size: 2.6rem;
    margin-bottom: 14px;
    display: block;
    filter: grayscale(0.3);
  }
  .dz-title {
    font-family: 'Syne', sans-serif;
    font-size: 1rem;
    font-weight: 700;
    color: var(--text);
    margin-bottom: 6px;
  }
  .dz-sub {
    font-size: 0.82rem;
    color: var(--muted);
  }
  .dz-sub span { color: var(--accent); cursor: pointer; text-decoration: underline; }

  /* FILE SELECTED STATE */
  #file-info {
    display: none;
    align-items: center;
    gap: 14px;
    background: var(--surface2);
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 14px 18px;
    margin-top: 16px;
  }
  .fi-icon { font-size: 1.6rem; flex-shrink: 0; }
  .fi-name { font-size: 0.93rem; font-weight: 500; color: var(--text); word-break: break-all; }
  .fi-size { font-size: 0.78rem; color: var(--muted); margin-top: 2px; }
  .fi-clear {
    margin-left: auto;
    background: none;
    border: 1px solid var(--border);
    border-radius: 6px;
    color: var(--muted);
    cursor: pointer;
    font-size: 0.8rem;
    padding: 4px 10px;
    transition: all 0.2s;
    flex-shrink: 0;
  }
  .fi-clear:hover { border-color: var(--red); color: var(--red); }

  /* OPTIONS */
  .options-grid {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 12px;
    margin-top: 20px;
  }
  @media(max-width:480px){ .options-grid { grid-template-columns: 1fr; } }
  .opt-label {
    font-size: 0.78rem;
    font-weight: 500;
    color: var(--muted);
    margin-bottom: 6px;
    display: block;
    text-transform: uppercase;
    letter-spacing: 0.8px;
  }
  select {
    width: 100%;
    padding: 11px 14px;
    border-radius: 9px;
    border: 1px solid var(--border);
    background: var(--surface2);
    color: var(--text);
    font-size: 0.88rem;
    font-family: 'DM Sans', sans-serif;
    outline: none;
    cursor: pointer;
    transition: border-color 0.2s;
    -webkit-appearance: none;
    background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='8' viewBox='0 0 12 8'%3E%3Cpath fill='%235a7089' d='M1 1l5 5 5-5'/%3E%3C/svg%3E");
    background-repeat: no-repeat;
    background-position: right 14px center;
    padding-right: 36px;
  }
  select:focus { border-color: var(--accent); }

  /* CONVERT BUTTON */
  #convertBtn {
    width: 100%;
    padding: 15px;
    border-radius: 10px;
    border: none;
    background: linear-gradient(135deg, var(--accent), var(--accent2));
    color: #fff;
    font-family: 'Syne', sans-serif;
    font-size: 0.97rem;
    font-weight: 700;
    letter-spacing: 0.5px;
    cursor: pointer;
    margin-top: 22px;
    transition: opacity 0.2s, transform 0.15s, box-shadow 0.2s;
    box-shadow: 0 4px 24px rgba(59,130,246,0.25);
  }
  #convertBtn:hover { opacity: 0.92; transform: translateY(-1px); box-shadow: 0 6px 32px rgba(59,130,246,0.35); }
  #convertBtn:active { transform: translateY(0); }
  #convertBtn:disabled { opacity: 0.35; cursor: not-allowed; transform: none; box-shadow: none; }

  /* PROGRESS */
  #progress-box {
    display: none;
    text-align: center;
    padding: 28px 0 10px;
  }
  .prog-bar-wrap {
    background: var(--surface2);
    border-radius: 100px;
    height: 6px;
    overflow: hidden;
    margin: 16px 0 12px;
  }
  .prog-bar {
    height: 100%;
    border-radius: 100px;
    background: linear-gradient(90deg, var(--accent), var(--accent2));
    width: 0%;
    transition: width 0.4s ease;
    animation: shimmer 1.5s infinite;
  }
  @keyframes shimmer {
    0%   { filter: brightness(1); }
    50%  { filter: brightness(1.3); }
    100% { filter: brightness(1); }
  }
  .prog-label { font-size: 0.85rem; color: var(--muted); }

  /* ERROR */
  #error-box {
    display: none;
    background: rgba(239,68,68,0.07);
    border: 1px solid rgba(239,68,68,0.3);
    border-radius: 10px;
    padding: 14px 18px;
    color: #fca5a5;
    font-size: 0.88rem;
    margin-top: 12px;
  }

  /* SUCCESS / DOWNLOAD */
  #success-card {
    display: none;
    background: var(--surface);
    border: 1px solid rgba(16,185,129,0.25);
    border-radius: var(--radius);
    padding: 28px 32px;
    text-align: center;
  }
  .success-icon { font-size: 3rem; margin-bottom: 12px; }
  .success-title {
    font-family: 'Syne', sans-serif;
    font-size: 1.1rem;
    font-weight: 700;
    color: var(--green);
    margin-bottom: 6px;
  }
  .success-sub { font-size: 0.85rem; color: var(--muted); margin-bottom: 24px; }
  .dl-btn {
    display: inline-block;
    padding: 13px 36px;
    border-radius: 10px;
    background: linear-gradient(135deg, var(--green), #059669);
    color: #fff;
    font-family: 'Syne', sans-serif;
    font-size: 0.95rem;
    font-weight: 700;
    text-decoration: none;
    cursor: pointer;
    border: none;
    transition: opacity 0.2s, transform 0.15s;
    box-shadow: 0 4px 20px rgba(16,185,129,0.3);
  }
  .dl-btn:hover { opacity: 0.9; transform: translateY(-1px); }
  .again-btn {
    display: inline-block;
    margin-left: 12px;
    padding: 13px 24px;
    border-radius: 10px;
    border: 1px solid var(--border);
    background: transparent;
    color: var(--muted);
    font-family: 'DM Sans', sans-serif;
    font-size: 0.88rem;
    cursor: pointer;
    transition: all 0.2s;
  }
  .again-btn:hover { border-color: var(--accent); color: var(--accent); }

  /* INFO PILLS */
  .pills {
    display: flex;
    gap: 8px;
    flex-wrap: wrap;
    justify-content: center;
    margin-top: 32px;
    margin-bottom: 4px;
  }
  .pill {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 100px;
    padding: 6px 16px;
    font-size: 0.78rem;
    color: var(--muted);
    display: flex;
    align-items: center;
    gap: 6px;
  }
  .pill .dot { width: 6px; height: 6px; border-radius: 50%; background: var(--accent); }

  /* FOOTER */
  footer {
    margin-top: 48px;
    text-align: center;
    color: var(--muted);
    font-size: 0.76rem;
    line-height: 2;
    opacity: 0.7;
  }
  footer a { color: var(--accent2); text-decoration: none; }
  footer a:hover { text-decoration: underline; }
</style>
</head>
<body>
<div class="wrap">

  <div class="brand-tag">HJ Automations</div>
  <h1>PDF to <span class="hi">Word</span> Converter</h1>
  <p class="subtitle">Convert any PDF into a fully editable .docx file — 100% free, no sign-up, built by Hamza Jadoon</p>

  <div class="card" id="upload-card">
    <div id="dropzone">
      <input type="file" id="fileInput" accept=".pdf" />
      <span class="dz-icon">📄</span>
      <div class="dz-title">Drop your PDF here</div>
      <div class="dz-sub">or <span onclick="document.getElementById('fileInput').click()">browse to upload</span> &nbsp;·&nbsp; Max 50 MB</div>
    </div>

    <div id="file-info">
      <span class="fi-icon">📋</span>
      <div>
        <div class="fi-name" id="fi-name">—</div>
        <div class="fi-size" id="fi-size">—</div>
      </div>
      <button class="fi-clear" onclick="clearFile()">✕ Remove</button>
    </div>

    <div class="options-grid">
      <div>
        <label class="opt-label">Conversion Mode</label>
        <select id="mode">
          <option value="smart">Smart (layout + tables)</option>
          <option value="text">Text only (fastest)</option>
          <option value="ocr">OCR (scanned PDFs)</option>
        </select>
      </div>
      <div>
        <label class="opt-label">Output Format</label>
        <select id="format">
          <option value="docx">Word Document (.docx)</option>
          <option value="txt">Plain Text (.txt)</option>
        </select>
      </div>
    </div>

    <button id="convertBtn" onclick="startConvert()">Convert to Word →</button>

    <div id="progress-box">
      <div class="prog-label" id="prog-label">Analysing PDF…</div>
      <div class="prog-bar-wrap"><div class="prog-bar" id="prog-bar"></div></div>
    </div>

    <div id="error-box"></div>
  </div>

  <div id="success-card">
    <div class="success-icon">✅</div>
    <div class="success-title">Conversion Complete!</div>
    <div class="success-sub" id="success-sub">Your file is ready to download.</div>
    <button class="dl-btn" id="dl-btn" onclick="downloadFile()">⬇ Download .docx</button>
    <button class="again-btn" onclick="resetAll()">Convert Another</button>
  </div>

  <div class="pills">
    <span class="pill"><span class="dot"></span>100% Free — No API Key</span>
    <span class="pill"><span class="dot"></span>Tables &amp; Images Preserved</span>
    <span class="pill"><span class="dot"></span>OCR for Scanned PDFs</span>
    <span class="pill"><span class="dot"></span>Runs on Replit</span>
  </div>

  <footer>
    Built by <strong>Hamza Jadoon</strong> &mdash;
    <a href="https://www.hamzajadoon.cloud" target="_blank">hamzajadoon.cloud</a>
    &nbsp;·&nbsp; HJ Automations © 2025
  </footer>
</div>

<script>
  var currentFile = null;
  var downloadToken = null;
  var downloadFormat = 'docx';

  // Dropzone
  var dz = document.getElementById('dropzone');
  dz.addEventListener('dragover', function(e){ e.preventDefault(); dz.classList.add('drag-over'); });
  dz.addEventListener('dragleave', function(){ dz.classList.remove('drag-over'); });
  dz.addEventListener('drop', function(e){
    e.preventDefault();
    dz.classList.remove('drag-over');
    if(e.dataTransfer.files.length) setFile(e.dataTransfer.files[0]);
  });
  document.getElementById('fileInput').addEventListener('change', function(){
    if(this.files.length) setFile(this.files[0]);
  });

  function setFile(f){
    if(!f.name.toLowerCase().endsWith('.pdf')){ showError('Please upload a PDF file (.pdf).'); return; }
    if(f.size > 50 * 1024 * 1024){ showError('File is too large. Max 50 MB.'); return; }
    currentFile = f;
    document.getElementById('fi-name').textContent = f.name;
    document.getElementById('fi-size').textContent = (f.size/1024/1024).toFixed(2) + ' MB';
    document.getElementById('file-info').style.display = 'flex';
    document.getElementById('error-box').style.display = 'none';
  }

  function clearFile(){
    currentFile = null;
    document.getElementById('fileInput').value = '';
    document.getElementById('file-info').style.display = 'none';
  }

  function showError(msg){
    var box = document.getElementById('error-box');
    box.textContent = '❌  ' + msg;
    box.style.display = 'block';
    document.getElementById('progress-box').style.display = 'none';
    document.getElementById('convertBtn').disabled = false;
  }

  function setProgress(pct, label){
    document.getElementById('prog-bar').style.width = pct + '%';
    document.getElementById('prog-label').textContent = label;
  }

  async function startConvert(){
    if(!currentFile){ showError('Please select a PDF file first.'); return; }

    var mode = document.getElementById('mode').value;
    var fmt  = document.getElementById('format').value;
    downloadFormat = fmt;

    document.getElementById('convertBtn').disabled = true;
    document.getElementById('error-box').style.display = 'none';
    document.getElementById('progress-box').style.display = 'block';
    document.getElementById('success-card').style.display = 'none';
    setProgress(10, 'Uploading PDF…');

    var fd = new FormData();
    fd.append('file', currentFile);
    fd.append('mode', mode);
    fd.append('format', fmt);

    try {
      setProgress(30, 'Analysing document structure…');
      var res = await fetch('/convert', { method: 'POST', body: fd });
      setProgress(75, 'Generating Word document…');
      var data = await res.json();

      if(data.error){ showError(data.error); return; }

      downloadToken = data.token;
      setProgress(100, 'Done!');

      var ext = fmt === 'txt' ? '.txt' : '.docx';
      document.getElementById('success-sub').textContent =
        'Converted "' + data.original_name + '" · ' + data.pages + ' page(s) · ' + data.words + ' words';
      document.getElementById('dl-btn').textContent = '⬇ Download ' + ext;
      document.getElementById('progress-box').style.display = 'none';
      document.getElementById('success-card').style.display = 'block';

    } catch(e) {
      showError('Network error. Please try again.');
    } finally {
      document.getElementById('convertBtn').disabled = false;
    }
  }

  function downloadFile(){
    if(downloadToken){
      window.location.href = '/download/' + downloadToken;
    }
  }

  function resetAll(){
    currentFile = null;
    downloadToken = null;
    document.getElementById('fileInput').value = '';
    document.getElementById('file-info').style.display = 'none';
    document.getElementById('success-card').style.display = 'none';
    document.getElementById('error-box').style.display = 'none';
    document.getElementById('progress-box').style.display = 'none';
    document.getElementById('convertBtn').disabled = false;
  }
</script>
</body>
</html>
"""

# ─── TEMP STORAGE ─────────────────────────────────────────────────────────────

_store = {}  # token -> (bytes, filename, mime_type)


# ─── HELPERS ──────────────────────────────────────────────────────────────────

def extract_text_pymupdf(pdf_path):
    """Extract plain text + basic structure using PyMuPDF (fitz)."""
    doc = fitz.open(pdf_path)
    pages_text = []
    for page in doc:
        text = page.get_text("text")
        pages_text.append(text)
    doc.close()
    return pages_text


def pdf_to_docx_smart(pdf_path, out_path):
    """Use pdf2docx for best layout/table preservation."""
    cv = Converter(pdf_path)
    cv.convert(out_path, start=0, end=None)
    cv.close()


def build_docx_from_text(pages_text, out_path, original_name):
    """Build a clean DOCX from extracted text lines."""
    doc = Document()

    # Title
    title = doc.add_heading(original_name.replace('.pdf', ''), 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for i, page_text in enumerate(pages_text):
        if i > 0:
            doc.add_page_break()
        doc.add_heading('Page {}'.format(i + 1), level=2)
        lines = page_text.split('\n')
        para_lines = []
        for line in lines:
            stripped = line.strip()
            if stripped:
                para_lines.append(stripped)
            else:
                if para_lines:
                    p = doc.add_paragraph(' '.join(para_lines))
                    para_lines = []
        if para_lines:
            doc.add_paragraph(' '.join(para_lines))

    doc.save(out_path)


def ocr_pdf_to_text(pdf_path):
    """OCR fallback using PyMuPDF's built-in pixmap + pytesseract."""
    try:
        import pytesseract
        from PIL import Image
    except ImportError:
        raise Exception("OCR requires pytesseract and Pillow. Install them and ensure Tesseract is on PATH.")

    doc = fitz.open(pdf_path)
    pages_text = []
    for page in doc:
        # render page to image at 200 DPI
        mat = fitz.Matrix(200 / 72, 200 / 72)
        pix = page.get_pixmap(matrix=mat, colorspace=fitz.csRGB)
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        text = pytesseract.image_to_string(img, lang='eng')
        pages_text.append(text)
    doc.close()
    return pages_text


def count_words(pages_text):
    all_text = ' '.join(pages_text)
    return len(re.findall(r'\w+', all_text))


# ─── ROUTES ───────────────────────────────────────────────────────────────────

@app.route('/')
def index():
    return render_template_string(HTML)


@app.route('/convert', methods=['POST'])
def convert():
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded.'}), 400

    f = request.files['file']
    if not f or not f.filename:
        return jsonify({'error': 'Empty file.'}), 400
    if not f.filename.lower().endswith('.pdf'):
        return jsonify({'error': 'Only PDF files are accepted.'}), 400

    mode = request.form.get('mode', 'smart')
    fmt = request.form.get('format', 'docx')
    original_name = f.filename

    with tempfile.TemporaryDirectory() as tmpdir:
        pdf_path = os.path.join(tmpdir, 'input.pdf')
        f.save(pdf_path)

        # Quick validation
        try:
            doc_check = fitz.open(pdf_path)
            num_pages = len(doc_check)
            doc_check.close()
            if num_pages == 0:
                return jsonify({'error': 'PDF appears to be empty.'}), 400
        except Exception:
            return jsonify({'error': 'Could not open PDF. File may be corrupt or password-protected.'}), 400

        try:
            if fmt == 'txt':
                # ── Plain text output ──────────────────────────────────────
                if mode == 'ocr':
                    pages_text = ocr_pdf_to_text(pdf_path)
                else:
                    pages_text = extract_text_pymupdf(pdf_path)

                # If text extraction yields nothing, try OCR automatically
                combined = ' '.join(pages_text).strip()
                if len(combined) < 20:
                    print("[INFO] Text extraction yielded <20 chars — attempting OCR fallback")
                    try:
                        pages_text = ocr_pdf_to_text(pdf_path)
                    except Exception as ocr_err:
                        print("[WARN] OCR fallback failed:", ocr_err)

                out_text = ''
                for i, t in enumerate(pages_text):
                    out_text += '=== Page {} ===\n{}\n\n'.format(i + 1, t)

                out_bytes = out_text.encode('utf-8')
                out_fname = original_name.replace('.pdf', '.txt')
                mime = 'text/plain'
                words = count_words(pages_text)

            else:
                # ── DOCX output ───────────────────────────────────────────
                out_path = os.path.join(tmpdir, 'output.docx')

                if mode == 'smart':
                    # PRIMARY: pdf2docx (best layout fidelity)
                    try:
                        pdf_to_docx_smart(pdf_path, out_path)
                        # Sanity check output
                        if not os.path.exists(out_path) or os.path.getsize(out_path) < 512:
                            raise Exception("pdf2docx output too small, falling back")
                    except Exception as e1:
                        print("[WARN] pdf2docx failed:", e1, "— falling back to text mode")
                        pages_text = extract_text_pymupdf(pdf_path)
                        combined = ' '.join(pages_text).strip()
                        if len(combined) < 20:
                            print("[INFO] Text empty — trying OCR for DOCX")
                            try:
                                pages_text = ocr_pdf_to_text(pdf_path)
                            except Exception as ocr_err:
                                print("[WARN] OCR also failed:", ocr_err)
                        build_docx_from_text(pages_text, out_path, original_name)

                elif mode == 'text':
                    pages_text = extract_text_pymupdf(pdf_path)
                    combined = ' '.join(pages_text).strip()
                    if len(combined) < 20:
                        print("[INFO] Text mode: near-empty — trying OCR")
                        try:
                            pages_text = ocr_pdf_to_text(pdf_path)
                        except Exception as ocr_err:
                            print("[WARN] OCR failed:", ocr_err)
                    build_docx_from_text(pages_text, out_path, original_name)

                elif mode == 'ocr':
                    pages_text = ocr_pdf_to_text(pdf_path)
                    build_docx_from_text(pages_text, out_path, original_name)

                with open(out_path, 'rb') as fh:
                    out_bytes = fh.read()

                # Count words from embedded text for stats
                try:
                    stat_pages = extract_text_pymupdf(pdf_path)
                    words = count_words(stat_pages)
                except Exception:
                    words = 0

                out_fname = original_name.replace('.pdf', '.docx')
                mime = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'

        except Exception as e:
            traceback.print_exc()
            return jsonify({'error': 'Conversion failed: ' + str(e)}), 500

    # Store result in memory with a token
    token = str(uuid.uuid4().hex)
    _store[token] = (out_bytes, out_fname, mime)

    return jsonify({
        'token': token,
        'original_name': original_name,
        'pages': num_pages,
        'words': '{:,}'.format(words),
        'filename': out_fname
    })


@app.route('/download/<token>')
def download(token):
    if token not in _store:
        return 'File not found or expired.', 404
    out_bytes, filename, mime = _store.pop(token)  # remove after download
    from flask import Response
    return Response(
        out_bytes,
        mimetype=mime,
        headers={
            "Content-Disposition": f"attachment; filename=\"{filename}\""
        }
    )


@app.route('/health')
def health():
    return jsonify({'status': 'ok', 'app': 'PDF to Word Converter', 'by': 'HJ Automations'})


# ─── MAIN ─────────────────────────────────────────────────────────────────────

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5050))
    print("=" * 50)
    print("  PDF to Word Converter | HJ Automations")
    print("  Built by Hamza Jadoon — hamzajadoon.cloud")
    print("  Running on http://0.0.0.0:{}".format(port))
    print("=" * 50)
    app.run(host='0.0.0.0', port=port, debug=False)
