"""Self-contained modern HTML/CSS/JS desktop UI template for doc2txt (pywebview)."""

from __future__ import annotations

import json
from typing import Any


def render_gui_html(initial_state: dict[str, Any], version: str) -> str:
    """Return the complete HTML document for the doc2txt desktop interface."""
    state_json = json.dumps(initial_state, ensure_ascii=False)
    version_json = json.dumps(version, ensure_ascii=False)

    return f"""<!DOCTYPE html>
<html lang="tr">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>doc2txt v{version}</title>
  <style>
    :root {{
      --ease-out: cubic-bezier(0.23, 1, 0.32, 1);
      --bg: #f8fafc;
      --surface: #ffffff;
      --surface-subtle: #f1f5f9;
      --border: #e2e8f0;
      --border-strong: #cbd5e1;
      --text: #0f172a;
      --text-muted: #64748b;
      --primary: #2563eb;
      --primary-hover: #1d4ed8;
      --primary-fg: #ffffff;
      --danger: #dc2626;
      --danger-bg: #fef2f2;
      --danger-border: #fecaca;
      --success: #16a34a;
      --warning: #d97706;
      --focus-ring: rgba(37, 99, 235, 0.35);
      --shadow-sm: 0 1px 2px rgba(15, 23, 42, 0.05);
      --shadow-modal: 0 20px 40px -12px rgba(15, 23, 42, 0.22);
    }}

    @media (prefers-color-scheme: dark) {{
      :root {{
        --bg: #0b0f17;
        --surface: #111827;
        --surface-subtle: #1e293b;
        --border: #1f2937;
        --border-strong: #334155;
        --text: #f8fafc;
        --text-muted: #94a3b8;
        --primary: #3b82f6;
        --primary-hover: #2563eb;
        --primary-fg: #ffffff;
        --danger: #f87171;
        --danger-bg: rgba(127, 29, 29, 0.25);
        --danger-border: rgba(248, 113, 113, 0.35);
        --success: #4ade80;
        --warning: #fbbf24;
        --focus-ring: rgba(59, 130, 246, 0.4);
        --shadow-sm: 0 1px 2px rgba(0, 0, 0, 0.3);
        --shadow-modal: 0 24px 48px -12px rgba(0, 0, 0, 0.65);
      }}
    }}

    * {{
      box-sizing: border-box;
    }}

    html, body {{
      margin: 0;
      padding: 0;
      background: var(--bg);
      color: var(--text);
      font-family: "Segoe UI Variable", "Segoe UI", system-ui, -apple-system, sans-serif;
      font-size: 13px;
      line-height: 1.45;
      -webkit-font-smoothing: antialiased;
      user-select: none;
    }}

    .app {{
      max-width: 920px;
      margin: 0 auto;
      padding: 20px 24px 24px;
      display: flex;
      flex-direction: column;
      gap: 18px;
      min-height: 100vh;
    }}

    /* Header */
    .header {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      padding-bottom: 14px;
      border-bottom: 1px solid var(--border);
    }}

    .title-wrap {{
      display: flex;
      flex-direction: column;
      gap: 2px;
    }}

    .title-row {{
      display: flex;
      align-items: center;
      gap: 8px;
    }}

    .title {{
      font-size: 16px;
      font-weight: 600;
      letter-spacing: -0.01em;
      margin: 0;
    }}

    .version-pill {{
      font-family: Consolas, "Cascadia Code", monospace;
      font-size: 11px;
      padding: 2px 7px;
      border-radius: 999px;
      background: var(--surface-subtle);
      color: var(--text-muted);
      border: 1px solid var(--border);
    }}

    .subtitle {{
      font-size: 12px;
      color: var(--text-muted);
      margin: 0;
    }}

    .status-pill {{
      display: inline-flex;
      align-items: center;
      gap: 7px;
      padding: 5px 11px;
      border-radius: 999px;
      background: var(--surface);
      border: 1px solid var(--border);
      font-size: 12px;
      font-weight: 500;
      color: var(--text-muted);
      box-shadow: var(--shadow-sm);
      transition: transform 200ms var(--ease-out), opacity 200ms var(--ease-out);
    }}

    .status-pill.pulse {{
      animation: statusPop 200ms var(--ease-out);
    }}

    @keyframes statusPop {{
      from {{ opacity: 0.7; transform: scale(0.96); }}
      to {{ opacity: 1; transform: scale(1); }}
    }}

    .status-dot {{
      width: 8px;
      height: 8px;
      border-radius: 50%;
      background: var(--success);
      flex-shrink: 0;
    }}

    .status-dot.running {{
      background: var(--primary);
      animation: dotPulse 1s ease-in-out infinite;
    }}

    .status-dot.error {{
      background: var(--danger);
    }}

    @keyframes dotPulse {{
      0%, 100% {{ opacity: 1; transform: scale(1); }}
      50% {{ opacity: 0.45; transform: scale(0.82); }}
    }}

    /* Form Groups */
    .section {{
      display: flex;
      flex-direction: column;
      gap: 10px;
    }}

    .section-title {{
      font-size: 11px;
      font-weight: 600;
      letter-spacing: 0.06em;
      text-transform: uppercase;
      color: var(--text-muted);
      margin: 0;
    }}

    .field {{
      display: flex;
      flex-direction: column;
      gap: 6px;
    }}

    .field-header {{
      display: flex;
      align-items: baseline;
      justify-content: space-between;
      gap: 8px;
    }}

    label.field-label {{
      font-size: 12px;
      font-weight: 500;
      color: var(--text);
    }}

    .hint {{
      font-size: 11.5px;
      color: var(--text-muted);
      font-variant-numeric: tabular-nums;
    }}

    .input-row {{
      display: flex;
      align-items: center;
      gap: 8px;
    }}

    input[type="text"],
    input[type="number"] {{
      width: 100%;
      min-width: 0;
      padding: 8px 11px;
      border-radius: 8px;
      border: 1px solid var(--border);
      background: var(--surface);
      color: var(--text);
      font-family: inherit;
      font-size: 12.5px;
      box-shadow: var(--shadow-sm);
      transition: border-color 140ms ease, box-shadow 140ms ease;
    }}

    input[type="text"]:focus,
    input[type="number"]:focus {{
      outline: none;
      border-color: var(--primary);
      box-shadow: 0 0 0 3px var(--focus-ring);
    }}

    /* Buttons (Emil Kowalski press feedback) */
    button {{
      appearance: none;
      border: 1px solid var(--border);
      background: var(--surface);
      color: var(--text);
      font-family: inherit;
      font-size: 12px;
      font-weight: 500;
      padding: 8px 12px;
      border-radius: 8px;
      cursor: pointer;
      white-space: nowrap;
      box-shadow: var(--shadow-sm);
      transition: transform 140ms var(--ease-out), background-color 140ms ease, border-color 140ms ease, opacity 140ms ease;
    }}

    button:active:not(:disabled) {{
      transform: scale(0.97);
    }}

    button:focus-visible {{
      outline: none;
      box-shadow: 0 0 0 3px var(--focus-ring);
    }}

    button:disabled {{
      opacity: 0.55;
      cursor: not-allowed;
    }}

    @media (hover: hover) and (pointer: fine) {{
      button:hover:not(:disabled) {{
        background: var(--surface-subtle);
        border-color: var(--border-strong);
      }}
    }}

    button.btn-ghost {{
      background: transparent;
      box-shadow: none;
      color: var(--text-muted);
    }}

    button.btn-primary {{
      background: var(--primary);
      border-color: var(--primary);
      color: var(--primary-fg);
      font-weight: 600;
      padding: 8px 16px;
    }}

    @media (hover: hover) and (pointer: fine) {{
      button.btn-primary:hover:not(:disabled) {{
        background: var(--primary-hover);
        border-color: var(--primary-hover);
      }}
    }}

    button.btn-danger {{
      background: var(--danger);
      border-color: var(--danger);
      color: #ffffff;
      font-weight: 600;
    }}

    /* Flags Grid */
    .flags-grid {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 8px;
    }}

    @media (max-width: 620px) {{
      .flags-grid {{
        grid-template-columns: 1fr;
      }}
    }}

    .flag-card {{
      display: flex;
      align-items: flex-start;
      gap: 10px;
      padding: 9px 11px;
      border-radius: 9px;
      background: var(--surface);
      border: 1px solid var(--border);
      cursor: pointer;
      transition: border-color 120ms ease, background-color 120ms ease;
    }}

    @media (hover: hover) and (pointer: fine) {{
      .flag-card:hover {{
        border-color: var(--border-strong);
      }}
    }}

    .flag-card input[type="checkbox"] {{
      margin: 2px 0 0;
      width: 15px;
      height: 15px;
      accent-color: var(--primary);
      cursor: pointer;
      flex-shrink: 0;
    }}

    .flag-card.danger input[type="checkbox"] {{
      accent-color: var(--danger);
    }}

    .flag-card.danger.active {{
      border-color: var(--danger-border);
      background: var(--danger-bg);
    }}

    .flag-text {{
      display: flex;
      flex-direction: column;
      gap: 1px;
      min-width: 0;
    }}

    .flag-label {{
      font-size: 12.5px;
      font-weight: 500;
    }}

    .flag-card.danger .flag-label {{
      color: var(--danger);
    }}

    .flag-code {{
      font-family: Consolas, "Cascadia Code", monospace;
      font-size: 11px;
      color: var(--text-muted);
    }}

    /* Destructive Warning Banner (animated entrance/exit) */
    .warning-banner {{
      display: none;
      padding: 9px 12px;
      border-radius: 8px;
      background: var(--danger-bg);
      border: 1px solid var(--danger-border);
      color: var(--danger);
      font-size: 12px;
      font-weight: 500;
      opacity: 0;
      transform: translateY(-4px) scale(0.98);
      transition: opacity 180ms var(--ease-out), transform 180ms var(--ease-out);
    }}

    .warning-banner.visible {{
      display: block;
      opacity: 1;
      transform: translateY(0) scale(1);
    }}

    @starting-style {{
      .warning-banner.visible {{
        opacity: 0;
        transform: translateY(-4px) scale(0.98);
      }}
    }}

    /* Filter & Workers row */
    .filter-grid {{
      display: grid;
      grid-template-columns: 1fr 220px;
      gap: 14px;
      align-items: end;
    }}

    @media (max-width: 620px) {{
      .filter-grid {{
        grid-template-columns: 1fr;
      }}
    }}

    .range-wrap {{
      display: flex;
      align-items: center;
      gap: 10px;
      padding: 6px 11px;
      border-radius: 8px;
      background: var(--surface);
      border: 1px solid var(--border);
      height: 36px;
    }}

    .range-wrap input[type="range"] {{
      flex: 1;
      accent-color: var(--primary);
      cursor: pointer;
    }}

    .range-val {{
      font-family: Consolas, "Cascadia Code", monospace;
      font-size: 12px;
      font-weight: 600;
      font-variant-numeric: tabular-nums;
      min-width: 20px;
      text-align: right;
    }}

    /* Command bar & Primary CTA */
    .command-bar {{
      display: flex;
      align-items: center;
      gap: 8px;
      padding-top: 6px;
      border-top: 1px solid var(--border);
    }}

    .cmd-box {{
      flex: 1;
      min-width: 0;
      display: flex;
      align-items: center;
      gap: 8px;
      padding: 6px 8px 6px 11px;
      border-radius: 8px;
      background: var(--surface);
      border: 1px solid var(--border);
    }}

    .cmd-prefix {{
      font-size: 11.5px;
      color: var(--text-muted);
      flex-shrink: 0;
    }}

    .cmd-text {{
      flex: 1;
      min-width: 0;
      font-family: Consolas, "Cascadia Code", monospace;
      font-size: 12px;
      color: var(--text);
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
      user-select: text;
    }}

    .copy-btn {{
      padding: 4px 9px;
      font-size: 11.5px;
      border-radius: 6px;
      transition: transform 140ms var(--ease-out), opacity 150ms var(--ease-out), color 150ms ease;
    }}

    .copy-btn.copied {{
      color: var(--success);
      border-color: var(--success);
    }}

    /* Progress & Log */
    .progress-track {{
      height: 3px;
      width: 100%;
      border-radius: 999px;
      background: var(--surface-subtle);
      overflow: hidden;
      opacity: 0;
      transition: opacity 150ms ease;
    }}

    .progress-track.active {{
      opacity: 1;
    }}

    .progress-fill {{
      height: 100%;
      width: 35%;
      border-radius: 999px;
      background: var(--primary);
      transform-origin: left center;
      animation: indeterminate 1.1s linear infinite;
    }}

    @keyframes indeterminate {{
      0% {{ transform: translateX(-100%); }}
      100% {{ transform: translateX(320%); }}
    }}

    .log-box {{
      flex: 1;
      min-height: 150px;
      max-height: 260px;
      overflow-y: auto;
      padding: 10px 12px;
      border-radius: 9px;
      background: var(--surface);
      border: 1px solid var(--border);
      font-family: Consolas, "Cascadia Code", monospace;
      font-size: 12px;
      line-height: 1.5;
      white-space: pre-wrap;
      word-break: break-word;
      user-select: text;
    }}

    .log-line {{ display: block; }}
    .log-ok {{ color: var(--success); }}
    .log-fail {{ color: var(--danger); }}
    .log-dry {{ color: var(--warning); }}
    .log-cmd {{ color: var(--text-muted); }}

    /* Modal Dialog */
    .modal-backdrop {{
      position: fixed;
      inset: 0;
      background: rgba(15, 23, 42, 0.45);
      display: none;
      align-items: center;
      justify-content: center;
      padding: 16px;
      z-index: 50;
      opacity: 0;
      transition: opacity 180ms var(--ease-out);
    }}

    .modal-backdrop.open {{
      display: flex;
      opacity: 1;
    }}

    .modal {{
      width: 100%;
      max-width: 420px;
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 12px;
      padding: 18px 20px;
      box-shadow: var(--shadow-modal);
      display: flex;
      flex-direction: column;
      gap: 12px;
      transform: scale(0.95);
      opacity: 0;
      transition: transform 200ms var(--ease-out), opacity 200ms var(--ease-out);
    }}

    .modal-backdrop.open .modal {{
      transform: scale(1);
      opacity: 1;
    }}

    .modal h3 {{
      margin: 0;
      font-size: 14.5px;
      font-weight: 600;
      color: var(--danger);
    }}

    .modal p {{
      margin: 0;
      font-size: 12.5px;
      color: var(--text-muted);
    }}

    .modal-actions {{
      display: flex;
      justify-content: flex-end;
      gap: 8px;
      margin-top: 4px;
    }}

    @media (prefers-reduced-motion: reduce) {{
      *, *::before, *::after {{
        animation-duration: 0.01ms !important;
        transition-duration: 0.01ms !important;
      }}
    }}
  </style>
</head>
<body>
  <main class="app">
    <header class="header">
      <div class="title-wrap">
        <div class="title-row">
          <h1 class="title">doc2txt</h1>
          <span class="version-pill" id="version-pill"></span>
        </div>
        <p class="subtitle">Toplu Belge ve E-posta Dönüştürücü</p>
      </div>
      <div class="status-pill" id="status-pill" role="status" aria-live="polite">
        <span class="status-dot" id="status-dot"></span>
        <span id="status-text">Hazır</span>
      </div>
    </header>

    <!-- Paths -->
    <section class="section">
      <div class="field">
        <div class="field-header">
          <label class="field-label" for="inp-inputs">Kaynak (Dosya veya Klasör)</label>
          <span class="hint" id="input-hint"></span>
        </div>
        <div class="input-row">
          <input id="inp-inputs" type="text" placeholder="Dosya veya klasör yolu (birden fazla için ; ile ayırın)" />
          <button type="button" onclick="browseFolder()">Klasör Seç</button>
          <button type="button" onclick="browseFiles()">Dosya Seç</button>
          <button type="button" class="btn-ghost" onclick="clearInputs()">Temizle</button>
        </div>
      </div>

      <div class="field">
        <div class="field-header">
          <label class="field-label" for="inp-output">Çıktı Klasörü <span class="hint">(İsteğe bağlı — boşsa kaynağın yanına yazar)</span></label>
        </div>
        <div class="input-row">
          <input id="inp-output" type="text" placeholder="Örn: C:\\Cikti" />
          <button type="button" onclick="browseOutput()">Seç</button>
          <button type="button" class="btn-ghost" onclick="clearOutput()">Temizle</button>
        </div>
      </div>
    </section>

    <!-- Options -->
    <section class="section">
      <h2 class="section-title">Seçenekler</h2>
      <div class="flags-grid">
        <label class="flag-card">
          <input type="checkbox" id="chk-recursive" />
          <span class="flag-text">
            <span class="flag-label">Alt klasörleri tara</span>
            <span class="flag-code">-r / --recursive</span>
          </span>
        </label>

        <label class="flag-card">
          <input type="checkbox" id="chk-skip" />
          <span class="flag-text">
            <span class="flag-label">Mevcut çıktıları atla</span>
            <span class="flag-code">--skip-existing</span>
          </span>
        </label>

        <label class="flag-card">
          <input type="checkbox" id="chk-bom" />
          <span class="flag-text">
            <span class="flag-label">CSV için UTF-8 BOM</span>
            <span class="flag-code">--bom</span>
          </span>
        </label>

        <label class="flag-card">
          <input type="checkbox" id="chk-dry" />
          <span class="flag-text">
            <span class="flag-label">Önizleme (yazma/silme yok)</span>
            <span class="flag-code">--dry-run</span>
          </span>
        </label>

        <label class="flag-card">
          <input type="checkbox" id="chk-quiet" />
          <span class="flag-text">
            <span class="flag-label">Sadece özet ve hatalar</span>
            <span class="flag-code">-q / --quiet</span>
          </span>
        </label>

        <label class="flag-card danger" id="card-delete">
          <input type="checkbox" id="chk-delete" />
          <span class="flag-text">
            <span class="flag-label">Orijinalleri sil (Dikkat)</span>
            <span class="flag-code">--deleteOriginal</span>
          </span>
        </label>
      </div>

      <div class="warning-banner" id="delete-warning" role="alert">
        Uyarı: Başarıyla dönüştürülen orijinal dosyalar kalıcı olarak silinecektir.
      </div>
    </section>

    <!-- Filter & Performance -->
    <section class="section">
      <h2 class="section-title">Filtre ve Performans</h2>
      <div class="filter-grid">
        <div class="field">
          <label class="field-label" for="inp-ext">Uzantı Filtresi <span class="hint">(--ext, örn: docx,xlsx,msg,eml,rpgle,dll)</span></label>
          <input id="inp-ext" type="text" placeholder="Boş bırakılırsa tüm desteklenen uzantılar" />
        </div>
        <div class="field">
          <label class="field-label" for="inp-workers">Paralel İş (-w)</label>
          <div class="range-wrap">
            <input id="inp-workers" type="range" min="1" max="32" value="4" />
            <span class="range-val" id="workers-val">4</span>
          </div>
        </div>
      </div>
    </section>

    <!-- Command Bar & Primary Action -->
    <section class="command-bar">
      <div class="cmd-box">
        <span class="cmd-prefix">Komut:</span>
        <span class="cmd-text" id="cmd-preview">doc2txt &lt;kaynak seçin&gt;</span>
        <button type="button" class="copy-btn" id="btn-copy" onclick="copyCommand()">Kopyala</button>
      </div>
      <button type="button" class="btn-ghost" onclick="clearLog()">Logu Temizle</button>
      <button type="button" class="btn-primary" id="btn-run" onclick="requestStart()">Dönüştür</button>
    </section>

    <!-- Progress & Log -->
    <section class="section" style="flex: 1;">
      <div class="progress-track" id="progress-track">
        <div class="progress-fill"></div>
      </div>
      <div class="log-box" id="log-box" aria-live="polite"></div>
    </section>
  </main>

  <!-- Delete Confirmation Modal -->
  <div class="modal-backdrop" id="confirm-modal" role="dialog" aria-modal="true" aria-labelledby="modal-title">
    <div class="modal">
      <h3 id="modal-title">Orijinal Dosyalar Silinecek</h3>
      <p>Başarıyla dönüştürülen tüm orijinal dosyalar kalıcı olarak silinecek. Devam etmek istiyor musunuz?</p>
      <div class="modal-actions">
        <button type="button" id="btn-modal-cancel" onclick="closeConfirmModal()">Vazgeç</button>
        <button type="button" class="btn-danger" id="btn-modal-confirm" onclick="confirmDeleteAndRun()">Evet, Dönüştür ve Sil</button>
      </div>
    </div>
  </div>

  <script>
    const INITIAL_STATE = {state_json};
    const APP_VERSION = {version_json};
    let isRunning = false;

    document.getElementById('version-pill').textContent = 'v' + APP_VERSION;

    function getState() {{
      return {{
        raw_inputs: document.getElementById('inp-inputs').value,
        output_dir: document.getElementById('inp-output').value,
        recursive: document.getElementById('chk-recursive').checked,
        skip_existing: document.getElementById('chk-skip').checked,
        bom: document.getElementById('chk-bom').checked,
        delete_original: document.getElementById('chk-delete').checked,
        dry_run: document.getElementById('chk-dry').checked,
        quiet: document.getElementById('chk-quiet').checked,
        ext_filter: document.getElementById('inp-ext').value,
        workers: parseInt(document.getElementById('inp-workers').value, 10) || 1
      }};
    }}

    function applyInitialState(s) {{
      document.getElementById('inp-inputs').value = s.raw_inputs || '';
      document.getElementById('inp-output').value = s.output_dir || '';
      document.getElementById('chk-recursive').checked = !!s.recursive;
      document.getElementById('chk-skip').checked = !!s.skip_existing;
      document.getElementById('chk-bom').checked = !!s.bom;
      document.getElementById('chk-delete').checked = !!s.delete_original;
      document.getElementById('chk-dry').checked = !!s.dry_run;
      document.getElementById('chk-quiet').checked = !!s.quiet;
      document.getElementById('inp-ext').value = s.ext_filter || '';
      const w = s.workers || 4;
      document.getElementById('inp-workers').value = w;
      document.getElementById('workers-val').textContent = String(w);
    }}

    async function syncPreview() {{
      const s = getState();
      const parts = s.raw_inputs.split(';').map(p => p.trim().replace(/^"+|"+$/g, '')).filter(Boolean);
      document.getElementById('input-hint').textContent = parts.length ? `${{parts.length}} kaynak seçili` : '';

      const warn = document.getElementById('delete-warning');
      const cardDel = document.getElementById('card-delete');
      const showWarn = s.delete_original && !s.dry_run;
      cardDel.classList.toggle('active', s.delete_original);
      if (showWarn) {{
        warn.style.display = 'block';
        requestAnimationFrame(() => warn.classList.add('visible'));
      }} else {{
        warn.classList.remove('visible');
        setTimeout(() => {{
          if (!warn.classList.contains('visible')) warn.style.display = 'none';
        }}, 180);
      }}

      if (window.pywebview && window.pywebview.api) {{
        const cmd = await window.pywebview.api.preview_command(s);
        document.getElementById('cmd-preview').textContent = cmd;
      }}
    }}

    function setStatus(text, kind) {{
      const pill = document.getElementById('status-pill');
      const dot = document.getElementById('status-dot');
      document.getElementById('status-text').textContent = text;
      dot.className = 'status-dot' + (kind ? ' ' + kind : '');
      pill.classList.remove('pulse');
      void pill.offsetWidth;
      pill.classList.add('pulse');
    }}

    function appendLog(chunk) {{
      const box = document.getElementById('log-box');
      const lines = chunk.split(/(\\r?\\n)/);
      for (const part of lines) {{
        if (!part) continue;
        if (part === '\\n' || part === '\\r\\n') {{
          box.appendChild(document.createTextNode(part));
          continue;
        }}
        const span = document.createElement('span');
        const trimmed = part.trimStart();
        if (trimmed.startsWith('[OK]')) span.className = 'log-ok';
        else if (trimmed.startsWith('[FAIL]') || trimmed.startsWith('[ERROR]')) span.className = 'log-fail';
        else if (trimmed.startsWith('[DRY-RUN]')) span.className = 'log-dry';
        else if (trimmed.startsWith('> ')) span.className = 'log-cmd';
        span.textContent = part;
        box.appendChild(span);
      }}
      box.scrollTop = box.scrollHeight;
    }}

    function clearLog() {{
      document.getElementById('log-box').textContent = '';
    }}

    async function browseFolder() {{
      if (!window.pywebview?.api) return;
      const updated = await window.pywebview.api.browse_folder(document.getElementById('inp-inputs').value);
      if (updated !== null) {{
        document.getElementById('inp-inputs').value = updated;
        syncPreview();
      }}
    }}

    async function browseFiles() {{
      if (!window.pywebview?.api) return;
      const updated = await window.pywebview.api.browse_files(document.getElementById('inp-inputs').value);
      if (updated !== null) {{
        document.getElementById('inp-inputs').value = updated;
        syncPreview();
      }}
    }}

    async function browseOutput() {{
      if (!window.pywebview?.api) return;
      const folder = await window.pywebview.api.browse_output();
      if (folder !== null) {{
        document.getElementById('inp-output').value = folder;
        syncPreview();
      }}
    }}

    function clearInputs() {{
      document.getElementById('inp-inputs').value = '';
      syncPreview();
    }}

    function clearOutput() {{
      document.getElementById('inp-output').value = '';
      syncPreview();
    }}

    async function copyCommand() {{
      const txt = document.getElementById('cmd-preview').textContent;
      try {{
        await navigator.clipboard.writeText(txt);
      }} catch {{
        if (window.pywebview?.api) await window.pywebview.api.copy_text(txt);
      }}
      const btn = document.getElementById('btn-copy');
      btn.textContent = 'Kopyalandı';
      btn.classList.add('copied');
      setTimeout(() => {{
        btn.textContent = 'Kopyala';
        btn.classList.remove('copied');
      }}, 1400);
    }}

    function openConfirmModal() {{
      const modal = document.getElementById('confirm-modal');
      modal.style.display = 'flex';
      requestAnimationFrame(() => {{
        modal.classList.add('open');
        document.getElementById('btn-modal-cancel').focus();
      }});
    }}

    function closeConfirmModal() {{
      const modal = document.getElementById('confirm-modal');
      modal.classList.remove('open');
      setTimeout(() => {{
        if (!modal.classList.contains('open')) modal.style.display = 'none';
      }}, 200);
    }}

    function confirmDeleteAndRun() {{
      closeConfirmModal();
      executeConversion();
    }}

    function requestStart() {{
      if (isRunning) return;
      const s = getState();
      const parts = s.raw_inputs.split(';').map(p => p.trim().replace(/^"+|"+$/g, '')).filter(Boolean);
      if (!parts.length) {{
        setStatus('Önce kaynak seçin', 'error');
        document.getElementById('inp-inputs').focus();
        return;
      }}
      if (s.delete_original && !s.dry_run) {{
        openConfirmModal();
        return;
      }}
      executeConversion();
    }}

    async function executeConversion() {{
      if (isRunning || !window.pywebview?.api) return;
      isRunning = true;
      document.getElementById('btn-run').disabled = true;
      document.getElementById('progress-track').classList.add('active');
      setStatus('Dönüştürülüyor...', 'running');
      await window.pywebview.api.start_conversion(getState());
    }}

    function onConversionDone(exitCode) {{
      isRunning = false;
      document.getElementById('btn-run').disabled = false;
      document.getElementById('progress-track').classList.remove('active');
      if (exitCode === 0) {{
        setStatus('Tamamlandı (Başarılı)', '');
      }} else {{
        setStatus('Tamamlandı (Hatalar var)', 'error');
      }}
      appendLog('\\n');
    }}

    // Wire events
    ['inp-inputs', 'inp-output', 'inp-ext'].forEach(id => {{
      document.getElementById(id).addEventListener('input', syncPreview);
    }});
    ['chk-recursive', 'chk-skip', 'chk-bom', 'chk-dry', 'chk-quiet', 'chk-delete'].forEach(id => {{
      document.getElementById(id).addEventListener('change', syncPreview);
    }});
    document.getElementById('inp-workers').addEventListener('input', (e) => {{
      document.getElementById('workers-val').textContent = e.target.value;
      syncPreview();
    }});

    document.addEventListener('keydown', (e) => {{
      if (e.key === 'Escape') closeConfirmModal();
      if (e.ctrlKey && e.key === 'Enter') {{
        e.preventDefault();
        requestStart();
      }}
    }});

    window.addEventListener('pywebviewready', () => {{
      applyInitialState(INITIAL_STATE);
      syncPreview();
    }});
  </script>
</body>
</html>
"""
