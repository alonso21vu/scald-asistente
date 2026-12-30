// ==UserScript==
// @name         SCALD Asistente v5
// @namespace    https://chiapas.scald.com.mx/
// @version      6.5
// @author       Alonso Ventura
// @updateURL    https://raw.githubusercontent.com/alonso21vu/scald-asistente/main/scald-asistente.user.js
// @downloadURL  https://raw.githubusercontent.com/alonso21vu/scald-asistente/main/scald-asistente.user.js
// @description  Asistente completo para SCALD: Excel multi-formato, captura en 2° plano, ventana movible/redimensionable, perfil por usuario, modo multi-CLUES, Etapa 2 rápida, Etapa 3 masiva, descarga de PDFs, enlace directo con VPI (Validación & Post-It) e integración con PULSO MC.
// @match        https://*.scald.com.mx/*
// @grant        GM_xmlhttpRequest
// @grant        unsafeWindow
// @connect      2.24.65.84
// @connect      raw.githubusercontent.com
// @sandbox      raw
// @run-at       document-idle
// ==/UserScript==

(function () {
  'use strict';

  if (document.getElementById('scald-helper-panel')) return;

  const STORAGE_KEY = 'scald_asistente_v5_state';
  const RESUME_STAGE2_KEY = 'scald_asistente_resume_stage2';
  const SCRIPT_VERSION = '6.5';
  const pageWin = (typeof unsafeWindow !== 'undefined' && unsafeWindow) ? unsafeWindow : window;
  const UPDATE_RAW_URL = 'https://raw.githubusercontent.com/alonso21vu/scald-asistente/main/scald-asistente.user.js';
  const UPDATE_CHECK_MS = 15 * 60 * 1000; // 15 minutos
  const CTV_BASE_URL = 'http://127.0.0.1:18475';
  const CTV_PROTOCOL_URL = 'ctv-studio://open';
  const PULSO_BASE_URL = 'http://2.24.65.84:8095';
  const PULSO_TIMEOUT_MS = 4000;
  let stopFlag = false;
  let runningTask = false;
  let timerInterval = null;
  let timerStartMs = 0;
  let lastActiveOrderId = null;
  const autoSeenShps = new Set();

  // =========================================================================
  // 1. TEMPORIZADOR EN SEGUNDO PLANO (WEB WORKER)
  // =========================================================================
  let workerSleep = null;
  let sleepWorker = null;
  let sleepWorkerUrl = null;
  let sleepPending = null;
  try {
    const blob = new Blob([
      `self.onmessage = function(e) { setTimeout(function() { self.postMessage(e.data.id); }, e.data.ms); };`
    ], { type: 'application/javascript' });
    sleepWorkerUrl = URL.createObjectURL(blob);
    sleepWorker = new Worker(sleepWorkerUrl);
    sleepPending = new Map();
    let seq = 0;
    sleepWorker.onmessage = (e) => {
      const fn = sleepPending.get(e.data);
      if (fn) { sleepPending.delete(e.data); fn(); }
    };
    workerSleep = (ms) => new Promise((res) => {
      if (!sleepWorker) { setTimeout(res, ms); return; }
      const id = ++seq;
      sleepPending.set(id, res);
      sleepWorker.postMessage({ id, ms });
    });
  } catch {
    if (sleepWorkerUrl) {
      try { URL.revokeObjectURL(sleepWorkerUrl); } catch {}
      sleepWorkerUrl = null;
    }
    sleepWorker = null;
    sleepPending = null;
    workerSleep = null;
  }

  const sleep = (ms) => (workerSleep ? workerSleep(ms) : new Promise((r) => setTimeout(r, ms)));

  async function waitUntil(condFn, timeoutMs = 10000, stepMs = 150) {
    const start = Date.now();
    while (Date.now() - start < timeoutMs) {
      if (stopFlag) return false;
      try {
        if (condFn()) return true;
      } catch {}
      await sleep(stepMs);
    }
    return false;
  }

  // =========================================================================
  // 2. UTILIDADES DE TEXTO, FECHAS Y PARSEO INTELIGENTE DE EXCEL
  // =========================================================================
  const norm = (s) => String(s ?? '')
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ').trim().toUpperCase();

  // Soporta tanto DD/MM/YYYY como YYYY-MM-DD (ej. 2027-11-28 -> 28/11/2027)
  const normDate = (s) => {
    const str = String(s ?? '').trim();
    const parts = str.split(/[\sT]/)[0].split(/[\/\-]/);
    if (parts.length === 3 && parts.every((p) => /^\d+$/.test(p))) {
      if (parts[0].length === 4) {
        return `${parts[2].padStart(2, '0')}/${parts[1].padStart(2, '0')}/${parts[0]}`;
      }
      const yy = parts[2].length === 2 ? '20' + parts[2] : parts[2];
      return `${parts[0].padStart(2, '0')}/${parts[1].padStart(2, '0')}/${yy}`;
    }
    return norm(str);
  };

  const escapeReg = (s) => String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

  // Parsea cantidades enteras sin multiplicar decimales (ej. "10.00" -> 10, "1,500" -> 1500)
  function parseQty(raw) {
    let str = String(raw ?? '').trim().replace(/[^\d.,-]/g, '');
    if (!str) return NaN;
    const hasComma = str.includes(',');
    const hasDot = str.includes('.');
    if (hasComma && hasDot) {
      if (str.lastIndexOf(',') > str.lastIndexOf('.')) {
        str = str.replace(/\./g, '').replace(',', '.');
      } else {
        str = str.replace(/,/g, '');
      }
    } else if (hasComma) {
      if (/^-?\d{1,3}(,\d{3})+$/.test(str)) {
        str = str.replace(/,/g, '');
      } else {
        str = str.replace(',', '.');
      }
    }
    const num = Number(str);
    return Number.isFinite(num) ? Math.trunc(num) : NaN;
  }

  function parseTSV(text) {
    const rows = [];
    let row = [], cell = '', inQuotes = false;
    const str = String(text || '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
    for (let i = 0; i < str.length; i++) {
      const ch = str[i];
      if (inQuotes) {
        if (ch === '"' && str[i + 1] === '"') { cell += '"'; i++; }
        else if (ch === '"') { inQuotes = false; }
        else { cell += ch; }
      } else {
        if (ch === '"' && cell === '') { inQuotes = true; }
        else if (ch === '\t') { row.push(cell); cell = ''; }
        else if (ch === '\n') { row.push(cell); rows.push(row); row = []; cell = ''; }
        else { cell += ch; }
      }
    }
    if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
    return rows.filter((r) => r.some((c) => c.trim() !== ''));
  }

  function detectHeaderMap(matrix) {
    const maxCheck = Math.min(3, matrix.length);
    for (let r = 0; r < maxCheck; r++) {
      const cols = matrix[r].map(norm);
      const map = {
        clave: -1, desc: -1, qty: -1, lote: -1,
        caducidad: -1, financiamiento: -1, clues: -1, unidad: -1, folio: -1
      };
      cols.forEach((h, idx) => {
        if (!h) return;
        if (map.clave < 0 && (h === 'CLAVE' || h === 'CAUSES' || (/CLAVE/.test(h) && !/DESCRIP/.test(h)))) map.clave = idx;
        else if (map.desc < 0 && /DESCRIP/.test(h)) map.desc = idx;
        else if (map.qty < 0 && (/PIEZAS\s*SURTIDAS/.test(h) || /CANTIDAD\s*SURTIDA/.test(h) || (h === 'PIEZAS'))) map.qty = idx;
        else if (map.lote < 0 && /LOTE/.test(h) && !/PIEZAS|CANTIDAD/.test(h)) map.lote = idx;
        else if (map.caducidad < 0 && /CADUCIDAD/.test(h)) map.caducidad = idx;
        else if (map.financiamiento < 0 && /FINANCIAMIENTO/.test(h)) map.financiamiento = idx;
        else if (map.clues < 0 && /CLUES/.test(h)) map.clues = idx;
        else if (map.unidad < 0 && (/UNIDAD\s*MEDICA|HOSPITAL/.test(h))) map.unidad = idx;
        else if (map.folio < 0 && /FOLIO/.test(h)) map.folio = idx;
      });
      const hits = ['clave', 'qty', 'lote', 'caducidad', 'financiamiento'].filter((k) => map[k] >= 0).length;
      if (hits >= 3) {
        return { headerRowIdx: r, map, mode: 'encabezados' };
      }
    }
    return null;
  }

  function detectHeaderlessMap(matrix) {
    const sample = matrix.find((r) => r.length >= 16 && /^CSIMB/i.test((r[1] || '').trim()) && /^\d{3}\.\d{3}/.test((r[7] || '').trim()));
    if (sample) {
      return {
        headerRowIdx: -1,
        mode: 'formato-21col',
        map: {
          folio: 0, clues: 1, unidad: 2, clave: 7, desc: 8,
          qty: 13, lote: 14, caducidad: 15, financiamiento: 16
        }
      };
    }
    return {
      headerRowIdx: -1,
      mode: 'formato-12col',
      map: {
        clave: 0, desc: 1, qty: 3, lote: 4, caducidad: 5,
        financiamiento: 6, clues: 8, unidad: 9, folio: 10
      }
    };
  }

  function parseExcelData(rawText) {
    const matrix = parseTSV(rawText);
    if (!matrix.length) {
      return { items: [], groups: new Map(), clues: '', folio: '', mode: '' };
    }

    const detected = detectHeaderMap(matrix) || detectHeaderlessMap(matrix);
    const { headerRowIdx, map, mode } = detected;
    const items = [];

    for (let r = headerRowIdx + 1; r < matrix.length; r++) {
      const cols = matrix[r];
      const get = (idx) => (idx >= 0 && idx < cols.length ? (cols[idx] || '').trim() : '');

      const clave = get(map.clave);
      const qtyRaw = get(map.qty);
      const piezas = parseQty(qtyRaw);
      if (!clave || /^clave$/i.test(clave) || !Number.isFinite(piezas) || piezas <= 0) continue;

      items.push({
        clave,
        desc: get(map.desc),
        qty: piezas,
        lote: get(map.lote),
        caducidad: normDate(get(map.caducidad)),
        financiamiento: get(map.financiamiento),
        clues: get(map.clues),
        unidad: get(map.unidad),
        folio: get(map.folio)
      });
    }

    const groups = new Map();
    for (const it of items) {
      const k = it.financiamiento || 'SIN FINANCIAMIENTO';
      if (!groups.has(k)) groups.set(k, []);
      groups.get(k).push(it);
    }
    const firstClues = items.find((x) => x.clues)?.clues || '';
    const firstFolio = items.find((x) => x.folio)?.folio || '';
    return { items, groups, clues: firstClues, folio: firstFolio, mode };
  }

  function parseShpList(raw) {
    const matches = String(raw || '').toUpperCase().match(/SHP-\d+/g) || [];
    return [...new Set(matches)];
  }

  const CLUES_RE = /\b([A-Z]{5}\d{5,6})\b/;

  function extractCluesFromText(text) {
    const m = norm(text).match(CLUES_RE);
    return m ? m[1] : '';
  }

  function parseCluesFolioTable(raw) {
    const mapSets = new Map(); // clues -> Map<normFolio, originalFolio>
    const lines = String(raw || '').replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
    for (const rawLine of lines) {
      const line = rawLine.trim();
      if (!line) continue;
      let parts;
      if (line.includes('\t')) parts = line.split('\t');
      else if (line.includes(';')) parts = line.split(';');
      else if (line.includes(',')) parts = line.split(',');
      else if (/\s{2,}/.test(line)) parts = line.split(/\s{2,}/);
      else parts = line.split(/\s+/);

      parts = parts
        .map((c) => c.trim().replace(/^"(.*)"$/, '$1').replace(/""/g, '"').trim())
        .filter(Boolean);
      if (parts.length < 2) continue;

      let clues = '';
      let cluesIdx = -1;
      for (let i = 0; i < parts.length; i++) {
        const found = extractCluesFromText(parts[i]);
        if (found) {
          clues = found;
          cluesIdx = i;
          break;
        }
      }
      if (!clues) continue;

      const folio = parts.find((p, i) => i !== cluesIdx && p.length > 0 && !/^FOLIO(\s+SOLICITUD)?$/i.test(norm(p)));
      if (!folio) continue;

      const nFolio = norm(folio);
      if (!mapSets.has(clues)) mapSets.set(clues, new Map());
      if (!mapSets.get(clues).has(nFolio)) {
        mapSets.get(clues).set(nFolio, folio);
      }
    }

    const map = new Map();
    const conflicts = [];
    for (const [clues, folioMap] of mapSets.entries()) {
      const folios = [...folioMap.values()];
      map.set(clues, folios);
      if (folios.length > 1) conflicts.push({ clues, folios });
    }
    return { map, conflicts };
  }

  function userMatches(generadoPor, savedUser) {
    const u = norm(savedUser);
    if (!u) return true;
    const g = norm(generadoPor);
    if (!g) return false;
    if (g.includes(u)) return true;
    const tokens = u.split(' ').filter((t) => t.length >= 2);
    return tokens.length > 0 && tokens.every((t) => g.includes(t));
  }

  function setNativeInputValue(input, value, pressEnter = true) {
    if (!input) return;
    const proto = input.tagName === 'TEXTAREA'
      ? pageWin.HTMLTextAreaElement.prototype
      : pageWin.HTMLInputElement.prototype;
    const setter = Object.getOwnPropertyDescriptor(proto, 'value')?.set;
    if (setter) setter.call(input, value);
    else input.value = value;
    input.dispatchEvent(new Event('input', { bubbles: true }));
    input.dispatchEvent(new Event('change', { bubbles: true }));
    if (pressEnter) {
      input.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'Enter', code: 'Enter', keyCode: 13, which: 13 }));
      input.dispatchEvent(new KeyboardEvent('keyup', { bubbles: true, key: 'Enter', code: 'Enter', keyCode: 13, which: 13 }));
    }
    input.dispatchEvent(new Event('blur', { bubbles: true }));
  }

  function isVisible(el) {
    if (!el) return false;
    const st = window.getComputedStyle(el);
    if (st.display === 'none' || st.visibility === 'hidden' || st.opacity === '0') return false;
    const r = el.getBoundingClientRect();
    return r.width > 0 && r.height > 0;
  }

  // =========================================================================
  // 3. DETECCIÓN DE COMPONENTES VUE EN SCALD
  // =========================================================================
  function findVueComponents(predicate) {
    const out = [];
    const seen = new Set();
    const all = document.querySelectorAll('*');
    for (let i = 0; i < all.length; i++) {
      const vm = all[i].__vue__;
      if (!vm || seen.has(vm)) continue;
      seen.add(vm);
      try {
        if (predicate(vm, all[i])) out.push(vm);
      } catch {}
    }
    return out;
  }

  function getSalidasVM() {
    return findVueComponents((vm) => vm.$data && 'modelStartingOrder' in vm.$data)[0] || null;
  }

  function getPickingVM() {
    return findVueComponents((vm) => vm.$data && 'shipmentPickingList' in vm.$data && 'dialogPicking' in vm.$data)[0] || null;
  }

  function getEnviosVM() {
    return findVueComponents((vm) => vm.$data && 'shipmentsList' in vm.$data && 'dialogShipment' in vm.$data)[0] || null;
  }

  function getCardShipmentsVMs() {
    return findVueComponents((vm) => {
      const tag = vm.$options?._componentTag || vm.$options?.name || '';
      return tag === 'CardShipmentsComponent' || (vm.$data && 'searchT' in vm.$data && 'shipmentList' in vm.$data);
    });
  }

  function detectLoggedUserName() {
    const sidebar = findVueComponents((vm) => {
      const tag = vm.$options?._componentTag || vm.$options?.name || '';
      return tag === 'Sidebar' || (vm.$data && 'user' in vm.$data && 'showPicking' in vm.$data);
    })[0];
    if (!sidebar?.$data?.user) return '';
    const u = sidebar.$data.user;
    if (typeof u === 'string') return u.trim();
    const parts = [u.name || u.nombre || u.firstName, u.lastName || u.apellidoPaterno || u.apellidos, u.secondLastName || u.apellidoMaterno]
      .filter(Boolean).join(' ').trim();
    return parts || u.fullName || u.full_name || u.displayName || u.username || '';
  }

  function findItemByShp(list, shp) {
    if (!Array.isArray(list)) return null;
    const re = new RegExp(`\\b${escapeReg(shp)}\\b`, 'i');
    for (const item of list) {
      if (!item) continue;
      if (typeof item === 'string') {
        if (re.test(item)) return item;
        continue;
      }
      if (typeof item === 'object') {
        for (const val of Object.values(item)) {
          if (typeof val === 'string' && re.test(val)) return item;
        }
      }
      try {
        if (re.test(JSON.stringify(item))) return item;
      } catch {}
    }
    return null;
  }

  // =========================================================================
  // 4. ESTADO PERSISTENTE (localStorage)
  // =========================================================================
  function loadState() {
    try {
      return JSON.parse(localStorage.getItem(STORAGE_KEY) || '{}');
    } catch {
      return {};
    }
  }

  function saveState(patch) {
    const prev = loadState();
    const next = Object.assign({}, prev, patch);
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(next));
    } catch {}
    return next;
  }

  // =========================================================================
  // 5. INTERFAZ FLOTANTE MOVIBLE
  // =========================================================================
  const panel = document.createElement('div');
  panel.id = 'scald-helper-panel';
  panel.innerHTML = `
    <style>
      #scald-helper-panel {
        position: fixed;
        top: 12px;
        right: 14px;
        width: 352px;
        min-width: 280px;
        max-width: 92vw;
        min-height: 240px;
        max-height: 94vh;
        background: #141821;
        color: #e6edf3;
        border: 1px solid #2b3446;
        border-radius: 10px;
        box-shadow: 0 12px 30px rgba(0,0,0,0.55);
        font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
        font-size: 12px;
        z-index: 999999;
        display: flex;
        flex-direction: column;
        overflow: hidden;
        resize: both;
      }
      #sh-header {
        background: linear-gradient(90deg, #12489e, #1a63d8);
        color: #fff;
        padding: 8px 10px;
        display: flex;
        align-items: center;
        justify-content: space-between;
        font-weight: 700;
        font-size: 13px;
        cursor: move;
        user-select: none;
      }
      #sh-header-btns { display: flex; gap: 6px; }
      #sh-header-btns button {
        background: transparent;
        border: none;
        color: #fff;
        font-size: 15px;
        line-height: 1;
        cursor: pointer;
        padding: 0 4px;
        border-radius: 4px;
      }
      #sh-header-btns button:hover { background: rgba(255,255,255,0.18); }
      #sh-body {
        padding: 9px 10px 12px 10px;
        display: flex;
        flex-direction: column;
        gap: 7px;
        overflow-y: auto;
        flex: 1;
        min-height: 0;
      }
      #scald-helper-panel.minimized {
        resize: none;
        height: auto !important;
        min-height: 0 !important;
      }
      #scald-helper-panel.minimized #sh-body { display: none; }
      .sh-row { display: flex; align-items: center; gap: 6px; }
      .sh-between { display: flex; align-items: center; justify-content: space-between; gap: 6px; }
      .sh-label { color: #9fb0c7; font-size: 11px; font-weight: 600; }
      .sh-input, .sh-select, .sh-textarea {
        width: 100%;
        background: #0d1117;
        color: #e6edf3;
        border: 1px solid #2e394d;
        border-radius: 6px;
        padding: 5px 7px;
        font-size: 11.5px;
        outline: none;
        box-sizing: border-box;
      }
      .sh-input:focus, .sh-select:focus, .sh-textarea:focus { border-color: #3b82f6; }
      .sh-textarea { resize: vertical; font-family: ui-monospace, SFMono-Regular, Consolas, monospace; font-size: 11px; }
      .sh-btn {
        border: none;
        border-radius: 6px;
        padding: 6px 9px;
        font-weight: 700;
        font-size: 11.5px;
        cursor: pointer;
        color: #fff;
        display: inline-flex;
        align-items: center;
        justify-content: center;
        gap: 5px;
        transition: opacity 0.15s;
      }
      .sh-btn:hover { opacity: 0.9; }
      .sh-btn:disabled { opacity: 0.45; cursor: not-allowed; }
      .sh-btn-xs { padding: 3px 7px; font-size: 10.5px; font-weight: 600; background: #263042; color: #d0dceb; }
      .sh-btn-green { background: #22863a; flex: 1; padding: 8px; font-size: 12.5px; }
      .sh-btn-red { background: #c93333; padding: 8px 11px; font-size: 12.5px; }
      .sh-btn-purple { background: #7e3af2; flex: 1; }
      .sh-btn-amber { background: #d97706; flex: 1; }
      .sh-btn-blue { background: #2563eb; }
      .sh-btn-pdf { background: #b91c1c; flex: 1; }
      .sh-btn-ctv {
        background: #2563eb;
        padding: 6px 11px;
        min-width: 44px;
        position: relative;
        font-size: 13px;
      }
      .sh-ctv-dot {
        width: 8px;
        height: 8px;
        border-radius: 50%;
        background: #ef4444;
        border: 1px solid rgba(0,0,0,0.45);
        display: inline-block;
        flex-shrink: 0;
      }
      .sh-ctv-dot.online { background: #4ade80; box-shadow: 0 0 6px #4ade80; }
      .sh-ctv-opt-row {
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 6px;
        margin-top: -2px;
      }
      .sh-ctv-state {
        font-size: 10px;
        color: #f87171;
        font-weight: 600;
      }
      .sh-ctv-state.online { color: #4ade80; }
      #sh-pulso-row {
        display: none;
        align-items: center;
        gap: 6px;
      }
      #sh-pulso-row.visible { display: flex; }
      #sh-pulso-toggle {
        flex-shrink: 0;
        padding: 4px 6px;
        font-size: 10.5px;
      }
      #sh-pulso-toggle.ready {
        background: #14432a;
        color: #86efac;
        border: 1px solid #22863a;
      }
      .sh-meta {
        font-size: 11px;
        color: #60a5fa;
        font-weight: 600;
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
      }
      .sh-preview {
        font-size: 10.5px;
        color: #94a3b8;
        font-family: ui-monospace, Consolas, monospace;
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
      }
      .sh-timer {
        background: #0d1117;
        border: 1px solid #2e394d;
        border-radius: 5px;
        padding: 2px 6px;
        font-family: ui-monospace, Consolas, monospace;
        font-size: 11px;
        color: #e6edf3;
        flex-shrink: 0;
      }
      .sh-divider { height: 1px; background: #242d3d; margin: 2px 0; }
      .sh-check { display: inline-flex; align-items: center; gap: 4px; font-size: 10.5px; color: #9fb0c7; white-space: nowrap; cursor: pointer; }
      #sh-clues-folio-wrap {
        display: none;
        flex-direction: column;
        gap: 5px;
      }
      #sh-clues-folio-wrap.visible { display: flex; }
      #sh-clues-folio-body {
        display: flex;
        flex-direction: column;
        gap: 5px;
      }
      #sh-clues-folio-wrap.collapsed #sh-clues-folio-body { display: none; }
      .sh-toggle-label {
        background: transparent;
        border: none;
        padding: 0;
        color: #9fb0c7;
        font-size: 11px;
        font-weight: 600;
        cursor: pointer;
        display: inline-flex;
        align-items: center;
        gap: 5px;
        text-align: left;
      }
      .sh-toggle-label:hover { color: #e6edf3; }
      .sh-arrow {
        display: inline-block;
        width: 10px;
        font-size: 11px;
        color: #60a5fa;
        text-align: center;
      }
      #sh-clues-folio-badge { font-size: 11px; }
      #sh-clues-folio-badge.ok { color: #4ade80; }
      #sh-clues-folio-badge.warn { color: #fbbf24; }
      #sh-clues-folio-status {
        font-size: 10.5px;
        font-weight: 600;
        color: #94a3b8;
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
      }
      #sh-clues-folio-status.ok { color: #4ade80; }
      #sh-clues-folio-status.warn { color: #fbbf24; }
      #sh-log {
        background: #0b0e14;
        border: 1px solid #242d3d;
        border-radius: 6px;
        padding: 6px 7px;
        min-height: 70px;
        max-height: 140px;
        overflow-y: auto;
        font-size: 11px;
        line-height: 1.38;
        font-family: ui-monospace, Consolas, monospace;
      }
      #scald-helper-panel.custom-height #sh-log {
        flex: 1 1 110px;
        max-height: none;
      }
      .sh-stats-bar {
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 8px;
        background: #0d1117;
        border: 1px solid #242d3d;
        border-radius: 6px;
        padding: 4px 8px;
        font-family: ui-monospace, Consolas, monospace;
        font-size: 11px;
        font-weight: 600;
        color: #9fb0c7;
        flex-shrink: 0;
      }
      .sh-stats-bar.active { border-color: #1e4b8f; color: #93c5fd; }
      .sh-stats-bar.ok { border-color: #1f5c34; color: #4ade80; }
      .sh-stats-bar.warn { border-color: #785012; color: #fbbf24; }
      #sh-update-banner {
        display: none;
        align-items: center;
        justify-content: space-between;
        gap: 6px;
        background: #123524;
        border: 1px solid #22863a;
        border-radius: 6px;
        padding: 5px 7px;
        color: #bbf7d0;
        font-size: 11px;
        font-weight: 700;
      }
      #sh-update-banner.visible { display: flex; }
      #sh-update-link {
        text-decoration: none;
        padding: 3px 8px;
        font-size: 10.5px;
        flex: 0 0 auto;
      }
      #sh-title-update-dot {
        display: none;
        margin-left: 4px;
        font-size: 11px;
      }
      #sh-title-update-dot.visible { display: inline; }
      .sh-log-info { color: #cbd5e1; }
      .sh-log-ok { color: #4ade80; }
      .sh-log-warn { color: #fbbf24; }
      .sh-log-err { color: #f87171; }
      .sh-log-blue { color: #60a5fa; font-weight: 700; }
    </style>
    <div id="sh-header" title="Arrastra para mover la ventana">
      <span>SCALD Asistente v6.5<span id="sh-title-update-dot" title="Nueva versión disponible"> 🆕</span></span>
      <div id="sh-header-btns">
        <button id="sh-min" title="Minimizar / Expandir">−</button>
        <button id="sh-close" title="Cerrar panel">×</button>
      </div>
    </div>
    <div id="sh-body">
      <div id="sh-update-banner">
        <span id="sh-update-text">🆕 Nueva versión disponible</span>
        <a id="sh-update-link" class="sh-btn sh-btn-green" href="${UPDATE_RAW_URL}" target="_blank" rel="noopener">Actualizar</a>
      </div>
      <div class="sh-row">
        <input id="sh-user" class="sh-input" type="text" placeholder="Tu usuario SCALD (ej. LUIS ALONSO)" title="Nombre tal como aparece en 'Generado por'" />
        <button id="sh-pulso-toggle" type="button" class="sh-btn sh-btn-xs" title="Configurar token personal de PULSO MC">🔑 PULSO</button>
        <label class="sh-check" title="Marcado: filtra SHPs por la CLUES del Excel y usa un solo Folio. Desmarcado: modo multi-CLUES (muestra tabla CLUES y Folio para Etapa 3).">
          <input id="sh-only-clues" type="checkbox" checked /> Solo CLUES
        </label>
      </div>
      <div id="sh-pulso-row">
        <input id="sh-pulso-token" class="sh-input" type="password" placeholder="Pega tu token personal de PULSO MC..." title="Se obtiene en PULSO → Despacho → Extensión SCALD" autocomplete="off" />
        <button id="sh-pulso-save" type="button" class="sh-btn sh-btn-xs sh-btn-blue">Guardar</button>
      </div>

      <div id="sh-clues-folio-wrap">
        <div class="sh-divider"></div>
        <div class="sh-between">
          <button id="sh-toggle-clues-folio" type="button" class="sh-toggle-label" title="Mostrar / ocultar tabla de Folios por CLUES">
            <span id="sh-clues-folio-arrow" class="sh-arrow">▾</span>
            <span id="sh-clues-folio-label">Folios por CLUES (Etapa 3) (0):</span>
            <span id="sh-clues-folio-badge"></span>
          </button>
          <button id="sh-clear-clues-folio" class="sh-btn sh-btn-xs">Limpiar</button>
        </div>
        <div id="sh-clues-folio-body">
          <textarea id="sh-clues-folio" class="sh-textarea" rows="3" placeholder="Pega 2 columnas de Excel: CLUES y Folio solicitud&#10;Ej: CSIMB001802	DIST140-239-2026"></textarea>
          <div id="sh-clues-folio-status">Sin tabla cargada (los SHP sin folio quedarán vacíos).</div>
        </div>
      </div>

      <div class="sh-divider"></div>

      <div class="sh-between">
        <span class="sh-label">1. Filas de Excel (con o sin encabezados):</span>
        <button id="sh-clear-excel" class="sh-btn sh-btn-xs">Limpiar</button>
      </div>
      <textarea id="sh-excel" class="sh-textarea" rows="3" placeholder="Pega tus filas de Excel aquí (soporta cualquier formato de columnas)..."></textarea>

      <div class="sh-between">
        <span id="sh-meta" class="sh-meta">Sin Excel pegado</span>
        <span id="sh-timer" class="sh-timer">⏱ 00:00</span>
      </div>
      <div id="sh-preview" class="sh-preview"></div>

      <select id="sh-fin" class="sh-select">
        <option value="">-- Selecciona Financiamiento --</option>
      </select>

      <div class="sh-row">
        <button id="sh-start" class="sh-btn sh-btn-green">▶ Capturar</button>
        <button id="sh-stop" class="sh-btn sh-btn-red" title="Detener proceso actual">⏹</button>
      </div>

      <div class="sh-divider"></div>

      <div class="sh-between">
        <span id="sh-shp-label" class="sh-label">2. Cola de SHP (0):</span>
        <div class="sh-row">
          <button id="sh-detect-shps" class="sh-btn sh-btn-xs sh-btn-blue" title="Detectar SHPs pendientes de tu usuario en Salidas">🔄 Detectar</button>
          <button id="sh-clear-shps" class="sh-btn sh-btn-xs">Limpiar</button>
        </div>
      </div>
      <textarea id="sh-shp" class="sh-textarea" rows="2" placeholder="SHP-349409, SHP-349405... (se llenan solos al cerrar salidas o pégalos aquí)"></textarea>

      <div class="sh-row">
        <button id="sh-run-stage2" class="sh-btn sh-btn-purple" title="En Detalle de recolección: procesa todos los SHP en Recolección y Validación">☑ Recolección (Etapa 2)</button>
        <button id="sh-run-stage3" class="sh-btn sh-btn-amber" title="En Detalle de envíos: llena cada SHP y pausa para que confirmes Generar traslado">🚚 Traslado (Etapa 3)</button>
      </div>

      <div class="sh-row">
        <button id="sh-download-pdfs" class="sh-btn sh-btn-pdf" title="Solo en Salidas → Salida general (guarda en Descargas como SHP-XXXXXX.pdf)">📄 Descargar PDFs</button>
        <button id="sh-send-ctv" class="sh-btn sh-btn-ctv" title="Descargar PDFs y enviar a VPI — Validación & Post-It (si está cerrada, intenta abrirla)">
          <span>➤</span><span id="sh-ctv-dot" class="sh-ctv-dot"></span>
        </button>
      </div>
      <div class="sh-ctv-opt-row">
        <label class="sh-check" title="Al enviar un lote nuevo con ➤, limpiar los PDFs anteriores en VPI (Validación & Post-It)">
          <input id="sh-ctv-replace" type="checkbox" checked /> Limpiar lote anterior en VPI
        </label>
        <span id="sh-ctv-state" class="sh-ctv-state">● VPI cerrada</span>
      </div>

      <div id="sh-log"><div class="sh-log-info">Listo. Configura tu usuario y pega tus filas de Excel.</div></div>
      <div id="sh-stats-bar" class="sh-stats-bar">
        <span id="sh-stats-records">Registros: 0</span>
        <span id="sh-stats-pieces">Piezas: 0</span>
      </div>
    </div>
  `;
  document.body.appendChild(panel);

  // Referencias UI
  const $header = panel.querySelector('#sh-header');
  const $titleUpdateDot = panel.querySelector('#sh-title-update-dot');
  const $updateBanner = panel.querySelector('#sh-update-banner');
  const $updateText = panel.querySelector('#sh-update-text');
  const $minBtn = panel.querySelector('#sh-min');
  const $closeBtn = panel.querySelector('#sh-close');
  const $user = panel.querySelector('#sh-user');
  const $pulsoToggle = panel.querySelector('#sh-pulso-toggle');
  const $pulsoRow = panel.querySelector('#sh-pulso-row');
  const $pulsoToken = panel.querySelector('#sh-pulso-token');
  const $pulsoSave = panel.querySelector('#sh-pulso-save');
  const $onlyClues = panel.querySelector('#sh-only-clues');
  const $cluesFolioWrap = panel.querySelector('#sh-clues-folio-wrap');
  const $toggleCluesFolio = panel.querySelector('#sh-toggle-clues-folio');
  const $cluesFolioArrow = panel.querySelector('#sh-clues-folio-arrow');
  const $cluesFolioLabel = panel.querySelector('#sh-clues-folio-label');
  const $cluesFolioBadge = panel.querySelector('#sh-clues-folio-badge');
  const $cluesFolio = panel.querySelector('#sh-clues-folio');
  const $clearCluesFolio = panel.querySelector('#sh-clear-clues-folio');
  const $cluesFolioStatus = panel.querySelector('#sh-clues-folio-status');
  const $excel = panel.querySelector('#sh-excel');
  const $clearExcel = panel.querySelector('#sh-clear-excel');
  const $meta = panel.querySelector('#sh-meta');
  const $preview = panel.querySelector('#sh-preview');
  const $timer = panel.querySelector('#sh-timer');
  const $fin = panel.querySelector('#sh-fin');
  const $start = panel.querySelector('#sh-start');
  const $stop = panel.querySelector('#sh-stop');
  const $shpLabel = panel.querySelector('#sh-shp-label');
  const $shp = panel.querySelector('#sh-shp');
  const $detectShps = panel.querySelector('#sh-detect-shps');
  const $clearShps = panel.querySelector('#sh-clear-shps');
  const $runStage2 = panel.querySelector('#sh-run-stage2');
  const $runStage3 = panel.querySelector('#sh-run-stage3');
  const $downloadPdfs = panel.querySelector('#sh-download-pdfs');
  const $sendCtv = panel.querySelector('#sh-send-ctv');
  const $ctvDot = panel.querySelector('#sh-ctv-dot');
  const $ctvReplace = panel.querySelector('#sh-ctv-replace');
  const $ctvState = panel.querySelector('#sh-ctv-state');
  const $log = panel.querySelector('#sh-log');
  const $statsBar = panel.querySelector('#sh-stats-bar');
  const $statsRecords = panel.querySelector('#sh-stats-records');
  const $statsPieces = panel.querySelector('#sh-stats-pieces');

  let parsedExcel = { items: [], groups: new Map(), clues: '', folio: '', mode: '' };
  let parsedCluesFolios = { map: new Map(), conflicts: [] };
  const shpCluesCache = new Map();

  function log(msg, type = 'info') {
    const div = document.createElement('div');
    div.className = `sh-log-${type}`;
    div.textContent = msg;
    $log.appendChild(div);
    $log.scrollTop = $log.scrollHeight;
  }

  function clearLog() {
    $log.innerHTML = '';
  }

  function startTimer() {
    stopTimer();
    timerStartMs = Date.now();
    $timer.textContent = '⏱ 00:00';
    timerInterval = setInterval(() => {
      const sec = Math.floor((Date.now() - timerStartMs) / 1000);
      const m = String(Math.floor(sec / 60)).padStart(2, '0');
      const s = String(sec % 60).padStart(2, '0');
      $timer.textContent = `⏱ ${m}:${s}`;
    }, 500);
  }

  function stopTimer() {
    if (timerInterval) {
      clearInterval(timerInterval);
      timerInterval = null;
    }
  }

  function setBusy(busy) {
    runningTask = busy;
    $start.disabled = busy;
    $runStage2.disabled = busy;
    $runStage3.disabled = busy;
    $downloadPdfs.disabled = busy;
    $sendCtv.disabled = busy;
  }

  // =========================================================================
  // 6. VENTANA MOVIBLE (ARRASTRAR Y GUARDAR POSICIÓN)
  // =========================================================================
  function applyPanelSize(width, height) {
    const maxW = Math.max(280, Math.floor(window.innerWidth * 0.92));
    const maxH = Math.max(240, Math.floor(window.innerHeight * 0.94));
    if (typeof width === 'number' && width > 0) {
      panel.style.width = `${Math.min(Math.max(280, Math.round(width)), maxW)}px`;
    }
    if (typeof height === 'number' && height > 0) {
      panel.style.height = `${Math.min(Math.max(240, Math.round(height)), maxH)}px`;
      panel.classList.add('custom-height');
    }
  }

  function applyPanelPosition(left, top) {
    const rect = panel.getBoundingClientRect();
    const maxL = Math.max(0, window.innerWidth - (rect.width || 352));
    const maxT = Math.max(0, window.innerHeight - 42);
    const clampedL = Math.min(Math.max(0, left), maxL);
    const clampedT = Math.min(Math.max(0, top), maxT);
    panel.style.left = `${clampedL}px`;
    panel.style.top = `${clampedT}px`;
    panel.style.right = 'auto';
    return { left: clampedL, top: clampedT };
  }

  let dragActive = false, dragOffX = 0, dragOffY = 0;
  $header.addEventListener('mousedown', (e) => {
    if (e.target.closest('button')) return;
    dragActive = true;
    const rect = panel.getBoundingClientRect();
    dragOffX = e.clientX - rect.left;
    dragOffY = e.clientY - rect.top;
    e.preventDefault();
  });

  const onDocMouseMove = (e) => {
    if (!dragActive) return;
    applyPanelPosition(e.clientX - dragOffX, e.clientY - dragOffY);
  };

  const onDocMouseUp = () => {
    if (!dragActive) return;
    dragActive = false;
    const rect = panel.getBoundingClientRect();
    saveState({ panelPos: { left: Math.round(rect.left), top: Math.round(rect.top) } });
  };

  const onWinResize = () => {
    const st = loadState();
    if (st.panelSize && !panel.classList.contains('minimized')) {
      applyPanelSize(st.panelSize.width, st.panelSize.height);
    }
    if (st.panelPos) applyPanelPosition(st.panelPos.left, st.panelPos.top);
  };

  let resizeSaveTimeout = null;
  let panelResizeObserver = null;
  if (typeof ResizeObserver === 'function') {
    panelResizeObserver = new ResizeObserver(() => {
      if (panel.classList.contains('minimized') || !panel.isConnected) return;
      if (!panel.style.width && !panel.style.height) return;
      if (panel.style.height) panel.classList.add('custom-height');
      const rect = panel.getBoundingClientRect();
      if (rect.left + rect.width > window.innerWidth) {
        applyPanelPosition(rect.left, rect.top);
      }
      if (resizeSaveTimeout) clearTimeout(resizeSaveTimeout);
      resizeSaveTimeout = setTimeout(() => {
        if (panel.classList.contains('minimized') || !panel.isConnected) return;
        const r = panel.getBoundingClientRect();
        saveState({
          panelSize: {
            width: panel.style.width ? Math.round(r.width) : null,
            height: panel.style.height ? Math.round(r.height) : null
          }
        });
      }, 200);
    });
    panelResizeObserver.observe(panel);
  }

  document.addEventListener('mousemove', onDocMouseMove);
  document.addEventListener('mouseup', onDocMouseUp);
  window.addEventListener('resize', onWinResize);

  // =========================================================================
  // 7. SINCRONIZACIÓN DE UI Y ESTADO
  // =========================================================================
  const fmtNum = (n) => Number(n || 0).toLocaleString('es-MX');

  function updateStatsBar(recordsText, piecesText, tone = '') {
    $statsRecords.textContent = recordsText;
    $statsPieces.textContent = piecesText;
    $statsBar.className = tone ? `sh-stats-bar ${tone}` : 'sh-stats-bar';
  }

  function applyCluesFolioCollapsed(collapsed) {
    $cluesFolioWrap.classList.toggle('collapsed', Boolean(collapsed));
    $cluesFolioArrow.textContent = collapsed ? '▸' : '▾';
  }

  function refreshCluesFolioUI() {
    parsedCluesFolios = parseCluesFolioTable($cluesFolio.value);
    const total = parsedCluesFolios.map.size;
    $cluesFolioLabel.textContent = `Folios por CLUES (Etapa 3) (${total}):`;
    if (total === 0) {
      $cluesFolioBadge.className = '';
      $cluesFolioBadge.textContent = '';
      $cluesFolioStatus.className = '';
      $cluesFolioStatus.textContent = 'Sin tabla cargada (los SHP sin folio quedarán vacíos).';
      $cluesFolioStatus.title = '';
      return;
    }
    if (parsedCluesFolios.conflicts.length > 0) {
      const names = parsedCluesFolios.conflicts.map((c) => c.clues).join(', ');
      $cluesFolioBadge.className = 'warn';
      $cluesFolioBadge.textContent = '⚠';
      $cluesFolioStatus.className = 'warn';
      $cluesFolioStatus.textContent = `⚠ ${parsedCluesFolios.conflicts.length} CLUES con folios distintos: ${names}`;
      $cluesFolioStatus.title = parsedCluesFolios.conflicts
        .map((c) => `${c.clues}: ${c.folios.join(' / ')}`)
        .join('\n');
      return;
    }
    $cluesFolioBadge.className = 'ok';
    $cluesFolioBadge.textContent = '✔';
    $cluesFolioStatus.className = 'ok';
    $cluesFolioStatus.textContent = `✔ ${total} CLUES lista(s) para Etapa 3.`;
    $cluesFolioStatus.title = '';
  }

  function syncMultiCluesVisibility() {
    $cluesFolioWrap.classList.toggle('visible', !$onlyClues.checked);
  }

  function updateShpCounter() {
    const list = parseShpList($shp.value);
    $shpLabel.textContent = `2. Cola de SHP (${list.length}):`;
  }

  function addShpsToQueue(newShps, sourceNote = '') {
    const current = parseShpList($shp.value);
    const added = [];
    for (const s of newShps) {
      const up = s.toUpperCase();
      if (!current.includes(up)) {
        current.push(up);
        added.push(up);
      }
      autoSeenShps.add(up);
    }
    if (added.length > 0) {
      $shp.value = current.join(', ');
      updateShpCounter();
      saveState({ shpText: $shp.value });
      log(`✨ ${added.length} SHP agregado(s)${sourceNote ? ' ' + sourceNote : ''}: ${added.join(', ')}`, 'ok');
    }
    return added;
  }

  function updatePreviewLine() {
    const list = parsedExcel.groups.get($fin.value) || parsedExcel.items;
    if (!list || !list.length) {
      $preview.textContent = '';
      if (!runningTask) updateStatsBar('Registros: 0', 'Piezas: 0');
      return;
    }
    const f = list[0];
    $preview.textContent = `Ej (${parsedExcel.mode}): ${f.clave} | Lote ${f.lote} | ${f.caducidad} | ${f.qty} pzs`;
    if (!runningTask) {
      const totalPzs = list.reduce((s, x) => s + x.qty, 0);
      updateStatsBar(`Registros: 0/${fmtNum(list.length)}`, `Piezas: 0/${fmtNum(totalPzs)}`);
    }
  }

  function refreshExcelUI(keepSelectedFin = null) {
    parsedExcel = parseExcelData($excel.value);
    const prevFin = keepSelectedFin ?? $fin.value;
    $fin.innerHTML = '';
    if (parsedExcel.groups.size === 0) {
      $meta.textContent = 'Sin Excel pegado';
      $preview.textContent = '';
      if (!runningTask) updateStatsBar('Registros: 0', 'Piezas: 0');
      const opt = document.createElement('option');
      opt.value = '';
      opt.textContent = '-- Selecciona Financiamiento --';
      $fin.appendChild(opt);
      return;
    }
    $meta.textContent = `CLUES: ${parsedExcel.clues || 'N/A'} | Folio: ${parsedExcel.folio || 'N/A'}`;
    for (const [finName, list] of parsedExcel.groups.entries()) {
      const totalPzs = list.reduce((s, x) => s + x.qty, 0);
      const opt = document.createElement('option');
      opt.value = finName;
      opt.textContent = `${finName} (${list.length} claves / ${totalPzs} pzs)`;
      $fin.appendChild(opt);
    }
    if (prevFin && parsedExcel.groups.has(prevFin)) $fin.value = prevFin;
    updatePreviewLine();
  }

  const initState = loadState();
  if (initState.panelSize && typeof initState.panelSize === 'object') {
    applyPanelSize(initState.panelSize.width, initState.panelSize.height);
  }
  if (initState.minimized) panel.classList.add('minimized');
  if (initState.panelPos && typeof initState.panelPos.left === 'number') {
    applyPanelPosition(initState.panelPos.left, initState.panelPos.top);
  }
  if (typeof initState.onlyCurrentClues === 'boolean') $onlyClues.checked = initState.onlyCurrentClues;
  if (typeof initState.ctvReplace === 'boolean') $ctvReplace.checked = initState.ctvReplace;
  syncMultiCluesVisibility();
  if (typeof initState.cluesFolioCollapsed === 'boolean') {
    applyCluesFolioCollapsed(initState.cluesFolioCollapsed);
  }
  if (typeof initState.cluesFolioText === 'string' && initState.cluesFolioText) {
    $cluesFolio.value = initState.cluesFolioText;
    refreshCluesFolioUI();
  }
  if (initState.shpCluesMap && typeof initState.shpCluesMap === 'object') {
    for (const [k, v] of Object.entries(initState.shpCluesMap)) {
      if (k && v) shpCluesCache.set(k, v);
    }
  }
  let autoUserTimeout = null;
  let autoDetectInterval = null;
  let updateCheckTimeout = null;
  let updateCheckInterval = null;
  let updateFound = false;
  let ctvPingInterval = null;
  let ctvOnline = false;

  async function pingCtv(timeoutMs = 1200) {
    const ctrl = typeof AbortController === 'function' ? new AbortController() : null;
    const t = ctrl ? setTimeout(() => ctrl.abort(), timeoutMs) : null;
    try {
      const res = await fetch(`${CTV_BASE_URL}/api/ping`, {
        method: 'GET',
        cache: 'no-store',
        signal: ctrl ? ctrl.signal : undefined
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();
      ctvOnline = Boolean(data && data.ok && data.app === 'ctv-studio');
      $ctvDot.classList.toggle('online', ctvOnline);
      $ctvState.classList.toggle('online', ctvOnline);
      $ctvState.textContent = ctvOnline ? '● VPI conectada' : '● VPI cerrada';
      return data;
    } catch {
      ctvOnline = false;
      $ctvDot.classList.remove('online');
      $ctvState.classList.remove('online');
      $ctvState.textContent = '● VPI cerrada';
      return null;
    } finally {
      if (t) clearTimeout(t);
    }
  }

  function triggerCtvLaunch() {
    try {
      const a = document.createElement('a');
      a.href = CTV_PROTOCOL_URL;
      a.style.display = 'none';
      document.body.appendChild(a);
      a.click();
      setTimeout(() => a.remove(), 1000);
    } catch {}
  }

  async function focusCtvWindow() {
    try {
      await fetch(`${CTV_BASE_URL}/api/focus`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: '{}'
      });
    } catch {}
  }

  async function uploadBlobToCtv(blob, filename, { replace = false, folio = '' } = {}) {
    const fd = new FormData();
    fd.append('files', blob, filename);
    const params = new URLSearchParams({
      replace: replace ? 'true' : 'false',
      deduplicate: 'true',
      source: 'scald'
    });
    if (folio) params.set('folio', folio);
    const res = await fetch(`${CTV_BASE_URL}/api/pdfs/upload?${params.toString()}`, {
      method: 'POST',
      body: fd
    });
    if (!res.ok) {
      let detail = `HTTP ${res.status}`;
      try {
        const j = await res.json();
        if (j?.detail) detail = j.detail;
      } catch {}
      throw new Error(detail);
    }
    return await res.json();
  }

  pingCtv();
  ctvPingInterval = setInterval(() => {
    if (!document.hidden && panel.isConnected && !runningTask) pingCtv();
  }, 8000);

  function compareVersions(a, b) {
    const pa = String(a || '').split('.').map((n) => parseInt(n, 10) || 0);
    const pb = String(b || '').split('.').map((n) => parseInt(n, 10) || 0);
    const len = Math.max(pa.length, pb.length);
    for (let i = 0; i < len; i++) {
      const diff = (pa[i] || 0) - (pb[i] || 0);
      if (diff !== 0) return diff;
    }
    return 0;
  }

  function fetchRemoteText(url, timeoutMs = 6000) {
    return new Promise((resolve) => {
      if (typeof GM_xmlhttpRequest === 'function') {
        try {
          GM_xmlhttpRequest({
            method: 'GET',
            url,
            timeout: timeoutMs,
            headers: { 'Cache-Control': 'no-cache' },
            onload: (res) => resolve(res.status >= 200 && res.status < 300 ? (res.responseText || '') : ''),
            onerror: () => resolve(''),
            ontimeout: () => resolve('')
          });
          return;
        } catch {}
      }
      fetch(url, { cache: 'no-store' })
        .then((r) => (r.ok ? r.text() : ''))
        .then((t) => resolve(t || ''))
        .catch(() => resolve(''));
    });
  }

  async function checkForScriptUpdate() {
    if (updateFound || runningTask || document.hidden || !panel.isConnected) return;
    try {
      const text = await fetchRemoteText(`${UPDATE_RAW_URL}?t=${Date.now()}`);
      if (!text) return;
      const m = text.match(/\/\/\s*@version\s+([^\s]+)/i);
      const remoteVer = m ? m[1].trim() : '';
      if (remoteVer && compareVersions(remoteVer, SCRIPT_VERSION) > 0) {
        updateFound = true;
        $updateText.textContent = `🆕 Nueva versión v${remoteVer} disponible`;
        $updateBanner.classList.add('visible');
        $titleUpdateDot.classList.add('visible');
        if (updateCheckInterval) {
          clearInterval(updateCheckInterval);
          updateCheckInterval = null;
        }
      }
    } catch {}
  }

  updateCheckTimeout = setTimeout(() => {
    checkForScriptUpdate();
    updateCheckInterval = setInterval(checkForScriptUpdate, UPDATE_CHECK_MS);
  }, 8000);
  if (initState.userName) {
    $user.value = initState.userName;
  } else {
    autoUserTimeout = setTimeout(() => {
      if (panel.isConnected && !$user.value.trim()) {
        const autoU = detectLoggedUserName();
        if (autoU) {
          $user.value = autoU;
          saveState({ userName: autoU });
        }
      }
    }, 1500);
  }
  if (initState.excelText) {
    $excel.value = initState.excelText;
    refreshExcelUI(initState.selectedFin || null);
  }
  if (initState.shpText) {
    $shp.value = initState.shpText;
    parseShpList($shp.value).forEach((s) => autoSeenShps.add(s));
    updateShpCounter();
  }

  $minBtn.addEventListener('click', () => {
    panel.classList.toggle('minimized');
    saveState({ minimized: panel.classList.contains('minimized') });
  });

  $closeBtn.addEventListener('click', () => {
    stopFlag = true;
    stopTimer();
    if (autoUserTimeout) { clearTimeout(autoUserTimeout); autoUserTimeout = null; }
    if (autoDetectInterval) { clearInterval(autoDetectInterval); autoDetectInterval = null; }
    if (updateCheckTimeout) { clearTimeout(updateCheckTimeout); updateCheckTimeout = null; }
    if (updateCheckInterval) { clearInterval(updateCheckInterval); updateCheckInterval = null; }
    if (ctvPingInterval) { clearInterval(ctvPingInterval); ctvPingInterval = null; }
    if (resizeSaveTimeout) { clearTimeout(resizeSaveTimeout); resizeSaveTimeout = null; }
    if (panelResizeObserver) { try { panelResizeObserver.disconnect(); } catch {} panelResizeObserver = null; }
    document.removeEventListener('mousemove', onDocMouseMove);
    document.removeEventListener('mouseup', onDocMouseUp);
    window.removeEventListener('resize', onWinResize);
    if (sleepPending) {
      for (const resolve of sleepPending.values()) {
        try { resolve(); } catch {}
      }
      sleepPending.clear();
      sleepPending = null;
    }
    if (sleepWorker) {
      try { sleepWorker.terminate(); } catch {}
      sleepWorker = null;
    }
    if (sleepWorkerUrl) {
      try { URL.revokeObjectURL(sleepWorkerUrl); } catch {}
      sleepWorkerUrl = null;
    }
    workerSleep = null;
    panel.remove();
  });

  function updatePulsoButtonState() {
    const hasToken = Boolean(($pulsoToken.value || '').trim());
    $pulsoToggle.classList.toggle('ready', hasToken);
    $pulsoToggle.textContent = hasToken ? '🔑 PULSO ●' : '🔑 PULSO';
    $pulsoToggle.title = hasToken
      ? 'Token PULSO configurado (clic para ver/cambiar)'
      : 'Configurar token personal de PULSO MC';
  }

  function pulsoPost(path, payload, token, timeoutMs = PULSO_TIMEOUT_MS) {
    return new Promise((resolve) => {
      if (typeof GM_xmlhttpRequest !== 'function') {
        resolve({ ok: false, status: 0, data: null, error: 'GM_xmlhttpRequest no disponible' });
        return;
      }
      try {
        GM_xmlhttpRequest({
          method: 'POST',
          url: `${PULSO_BASE_URL}${path}`,
          headers: {
            'Content-Type': 'application/json',
            'X-Pulso-Ext-Token': token
          },
          data: JSON.stringify(payload),
          timeout: timeoutMs,
          onload: (res) => {
            let data = null;
            try { data = JSON.parse(res.responseText || 'null'); } catch {}
            resolve({ ok: res.status >= 200 && res.status < 300, status: res.status, data, error: '' });
          },
          onerror: () => resolve({ ok: false, status: 0, data: null, error: 'Error de red' }),
          ontimeout: () => resolve({ ok: false, status: 0, data: null, error: 'Timeout' })
        });
      } catch (err) {
        resolve({ ok: false, status: 0, data: null, error: err?.message || 'Error inesperado' });
      }
    });
  }

  if (typeof initState.pulsoToken === 'string' && initState.pulsoToken) {
    $pulsoToken.value = initState.pulsoToken;
  }
  updatePulsoButtonState();

  $pulsoToggle.addEventListener('click', () => {
    $pulsoRow.classList.toggle('visible');
  });

  $pulsoSave.addEventListener('click', () => {
    const tok = ($pulsoToken.value || '').trim();
    saveState({ pulsoToken: tok });
    updatePulsoButtonState();
    $pulsoRow.classList.remove('visible');
    log(tok ? '🔑 Token de PULSO guardado.' : '🔑 Token de PULSO eliminado.', tok ? 'ok' : 'info');
  });

  $user.addEventListener('input', () => saveState({ userName: $user.value.trim() }));
  $onlyClues.addEventListener('change', () => {
    syncMultiCluesVisibility();
    saveState({ onlyCurrentClues: $onlyClues.checked });
  });

  $ctvReplace.addEventListener('change', () => {
    saveState({ ctvReplace: $ctvReplace.checked });
  });

  $toggleCluesFolio.addEventListener('click', () => {
    const collapsed = !$cluesFolioWrap.classList.contains('collapsed');
    applyCluesFolioCollapsed(collapsed);
    saveState({ cluesFolioCollapsed: collapsed });
  });

  $cluesFolio.addEventListener('input', () => {
    refreshCluesFolioUI();
    saveState({ cluesFolioText: $cluesFolio.value });
  });

  $clearCluesFolio.addEventListener('click', () => {
    $cluesFolio.value = '';
    refreshCluesFolioUI();
    saveState({ cluesFolioText: '' });
    log('Tabla CLUES / Folio limpiada.', 'info');
  });

  $excel.addEventListener('input', () => {
    refreshExcelUI();
    saveState({ excelText: $excel.value, selectedFin: $fin.value });
  });

  $fin.addEventListener('change', () => {
    updatePreviewLine();
    saveState({ selectedFin: $fin.value });
  });

  $clearExcel.addEventListener('click', () => {
    $excel.value = '';
    refreshExcelUI();
    saveState({ excelText: '', selectedFin: '' });
    log('Excel limpiado.', 'info');
  });

  $shp.addEventListener('input', () => {
    updateShpCounter();
    saveState({ shpText: $shp.value });
  });

  $clearShps.addEventListener('click', () => {
    $shp.value = '';
    autoSeenShps.clear();
    updateShpCounter();
    saveState({ shpText: '' });
    log('Cola de SHP limpiada.', 'info');
  });

  $stop.addEventListener('click', () => {
    stopFlag = true;
    stopTimer();
    log('⏹ Deteniendo proceso...', 'warn');
  });

  // =========================================================================
  // 8. AUTO-DETECCIÓN DE SHPs EN SALIDAS → SALIDA GENERAL
  // =========================================================================
  function isSalidasTableVisible() {
    const tables = [...document.querySelectorAll('table')];
    return tables.find((t) => {
      const headers = [...t.querySelectorAll('thead th')].map((th) => norm(th.innerText));
      return headers.some((h) => h.includes('ID ENVIO')) && headers.some((h) => h.includes('GENERADO POR'));
    }) || null;
  }

  function readSalidasTableRows(table) {
    if (!table) return [];
    const headers = [...table.querySelectorAll('thead th')].map((th) => norm(th.innerText));
    const idxShp = headers.findIndex((h) => h.includes('ID ENVIO'));
    const idxOrd = headers.findIndex((h) => h.includes('ID ORDEN'));
    const idxUser = headers.findIndex((h) => h.includes('GENERADO POR'));
    const idxDest = headers.findIndex((h) => h.includes('DESTINO'));
    const idxStatus = headers.findIndex((h) => h.includes('ESTATUS'));

    const rows = [];
    let cacheUpdated = false;
    for (const tr of table.querySelectorAll('tbody tr')) {
      const tds = [...tr.querySelectorAll('td')];
      if (tds.length < 5) continue;
      const shpMatch = (tds[idxShp >= 0 ? idxShp : 0]?.innerText || '').toUpperCase().match(/SHP-\d+/);
      if (!shpMatch) continue;
      const shpCode = shpMatch[0];
      const destino = (tds[idxDest >= 0 ? idxDest : 3]?.innerText || '').trim();
      const destClues = extractCluesFromText(destino);
      if (destClues && shpCluesCache.get(shpCode) !== destClues) {
        shpCluesCache.set(shpCode, destClues);
        cacheUpdated = true;
      }
      rows.push({
        tr,
        shp: shpCode,
        orden: (tds[idxOrd >= 0 ? idxOrd : 1]?.innerText || '').trim().toUpperCase(),
        generadoPor: (tds[idxUser >= 0 ? idxUser : 2]?.innerText || '').trim(),
        destino,
        estatus: (tds[idxStatus >= 0 ? idxStatus : 6]?.innerText || '').trim()
      });
    }
    if (cacheUpdated) {
      const entries = [...shpCluesCache.entries()].slice(-200);
      saveState({ shpCluesMap: Object.fromEntries(entries) });
    }
    return rows;
  }

  function isPendingStatus(estatus) {
    const st = norm(estatus);
    if (!st) return false;
    if (/TRANSITO|ENTREGADO|CANCELADO|RECHAZADO|EN PROCESO|CREACION|BORRADOR/.test(st)) return false;
    return true;
  }

  function detectPendingShpsFromSalidas(manualClick = false) {
    const table = isSalidasTableVisible();
    if (!table) {
      if (manualClick) log('⚠ Entra a "Salidas → Salida general" para detectar tus SHP.', 'warn');
      return;
    }
    const savedUser = $user.value.trim();
    if (!savedUser && manualClick) {
      log('⚠ Escribe tu nombre en el campo "Usuario" arriba para filtrar solo tus SHP.', 'warn');
      return;
    }
    if (!savedUser) return;

    const filterClues = $onlyClues.checked && parsedExcel.clues ? norm(parsedExcel.clues) : '';
    const rows = readSalidasTableRows(table);
    const matched = [];

    for (const r of rows) {
      if (!isPendingStatus(r.estatus)) continue;
      const ordMatch = lastActiveOrderId && r.orden.includes(`ORD-${lastActiveOrderId}`);
      if (!ordMatch && !userMatches(r.generadoPor, savedUser)) continue;
      if (!ordMatch && filterClues && !norm(r.destino).includes(filterClues)) continue;
      if (!manualClick && autoSeenShps.has(r.shp)) continue;
      matched.push(r.shp);
    }

    if (matched.length > 0) {
      addShpsToQueue(matched, manualClick ? '(detectados)' : '(auto-detectado al cerrar salida)');
    } else if (manualClick) {
      log(`No se encontraron SHP pendientes (Picking) visibles para "${savedUser}"${filterClues ? ` y CLUES ${parsedExcel.clues}` : ''}.`, 'warn');
    }
  }

  $detectShps.addEventListener('click', () => detectPendingShpsFromSalidas(true));

  autoDetectInterval = setInterval(() => {
    if (!panel.isConnected || document.hidden) return;
    try {
      const svm = getSalidasVM();
      if (svm?.$data?.idOrder) {
        lastActiveOrderId = svm.$data.idOrder;
      }
      if (!runningTask && isSalidasTableVisible()) {
        detectPendingShpsFromSalidas(false);
      }
    } catch {}
  }, 2500);

  // =========================================================================
  // 9. ETAPA 1 — CAPTURA EN 2° PLANO (ESPERA REAL DE CATÁLOGO Y LOTES)
  // =========================================================================
  function stockKey(clave, lote, cad) {
    return `${norm(clave)}|${norm(lote)}|${normDate(cad)}`;
  }

  function countQtyInScald(vm, clave, lote, cad) {
    const target = stockKey(clave, lote, cad);
    const list = vm.$data.orderStockProducts || [];
    let sum = 0;
    for (const row of list) {
      if (stockKey(row.productKey, row.lot, row.expirationDate) === target) {
        sum += Number(row.quantity) || 0;
      }
    }
    return sum;
  }

  function parseLotEntry(entry) {
    const parts = String(entry.text || '').split('|').map((s) => s.trim());
    const lot = parts[0] || '';
    const location = parts[1] || '';
    const cad = normDate(parts[2] || '');
    const stockNum = parseQty(parts[3]) || 0;
    return {
      value: entry.value,
      text: entry.text,
      lot,
      location,
      cad,
      stock: stockNum,
      isPiso: /piso/i.test(location)
    };
  }

  async function ensureProductsReady(vm, m, fundObj) {
    if (m.loadingProducts) {
      await waitUntil(() => !m.loadingProducts && Array.isArray(m.productsList) && m.productsList.length > 0, 15000, 120);
    }
    if (String(m.idFiscalFund) !== String(fundObj.value) || !Array.isArray(m.productsList) || m.productsList.length === 0) {
      m.idFiscalFund = fundObj.value;
      vm.getProductsByFiscalFound();
      await sleep(180);
      await waitUntil(() => !m.loadingProducts && Array.isArray(m.productsList) && m.productsList.length > 0, 15000, 120);
    }
    return Array.isArray(m.productsList) && m.productsList.length > 0;
  }

  async function runStage1Capture() {
    const finSelected = $fin.value;
    if (!finSelected || !parsedExcel.groups.has(finSelected)) {
      log('⚠ Pega tus filas de Excel y selecciona un Financiamiento.', 'warn');
      return;
    }
    const vm = getSalidasVM();
    if (!vm || !vm.$data.modelStartingOrder) {
      log('⚠ Abre primero una Salida (+ Crear salida / Agregar productos) antes de capturar.', 'err');
      return;
    }

    stopFlag = false;
    setBusy(true);
    clearLog();
    startTimer();

    // Candado PULSO MC (Fail-Open: solo HTTP 403 real bloquea la captura)
    const pulsoToken = ($pulsoToken.value || '').trim();
    if (pulsoToken && (parsedExcel.folio || parsedExcel.clues)) {
      log('🔒 Verificando folio en PULSO MC...', 'info');
      const vRes = await pulsoPost('/api/ext/pickings/verify', {
        folio: parsedExcel.folio || '',
        clues: parsedExcel.clues || ''
      }, pulsoToken);
      if (vRes.status === 403) {
        const reason = vRes.data?.reason || vRes.data?.detail || 'Folio bloqueado por PULSO MC.';
        log(`⛔ ${reason}`, 'err');
        stopTimer();
        setBusy(false);
        return;
      }
      if (vRes.ok) {
        log('✔ PULSO: folio verificado.', 'ok');
      } else if (vRes.status === 401) {
        log('⚠ PULSO: token inválido o vencido (401). Actualízalo en 🔑 PULSO. Capturando normal...', 'warn');
      } else {
        log(`⚠ PULSO no respondió (${vRes.status || vRes.error || 'sin conexión'}). Capturando normal...`, 'warn');
      }
    } else if (!pulsoToken) {
      log('ℹ Sin token de PULSO configurado — capturando normal.', 'info');
    }

    const rows = parsedExcel.groups.get(finSelected);
    const m = vm.$data.modelStartingOrder;
    const issues = [];
    let okCount = 0;

    const targetTotals = new Map();
    let targetPieces = 0;
    for (const r of rows) {
      targetPieces += r.qty;
      const k = stockKey(r.clave, r.lote, r.caducidad);
      if (!targetTotals.has(k)) targetTotals.set(k, { clave: r.clave, lote: r.lote, cad: r.caducidad });
    }
    const refreshCaptureStats = (tone = 'active') => {
      let scaldPieces = 0;
      for (const entry of targetTotals.values()) {
        scaldPieces += countQtyInScald(vm, entry.clave, entry.lote, entry.cad);
      }
      updateStatsBar(
        `Registros: ${fmtNum(okCount)}/${fmtNum(rows.length)}`,
        `Piezas: ${fmtNum(scaldPieces)}/${fmtNum(targetPieces)}`,
        tone
      );
    };

    try {
      refreshCaptureStats('active');
      log(`▶ Iniciando captura: ${finSelected} (${rows.length} filas)...`, 'blue');

      const funds = m.fiscalFoundList || [];
      const fundObj = funds.find((f) => norm(f.text) === norm(finSelected))
        || funds.find((f) => norm(f.text).includes(norm(finSelected)));
      if (!fundObj) {
        log(`❌ Financiamiento no encontrado en SCALD: ${finSelected}`, 'err');
        return;
      }

      const initialReady = await ensureProductsReady(vm, m, fundObj);
      if (!initialReady) {
        log('❌ No cargó la lista de productos para este financiamiento.', 'err');
        return;
      }

      const cumulativeTarget = new Map();

      for (let i = 0; i < rows.length; i++) {
        if (stopFlag) {
          log('⏹ Captura detenida por el usuario.', 'warn');
          break;
        }
        const row = rows[i];
        const k = stockKey(row.clave, row.lote, row.caducidad);
        const targetNow = (cumulativeTarget.get(k) || 0) + row.qty;
        cumulativeTarget.set(k, targetNow);

        const existingQty = countQtyInScald(vm, row.clave, row.lote, row.caducidad);
        const needed = targetNow - existingQty;

        if (needed <= 0) {
          log(`[${i + 1}/${rows.length}] ⏭ Ya capturada: ${row.clave} | Lote ${row.lote} (${existingQty} pzs)`, 'info');
          okCount++;
          refreshCaptureStats('active');
          continue;
        }

        log(`[${i + 1}/${rows.length}] ${row.clave} | Lote: ${row.lote} | Cad: ${row.caducidad} | Cant: ${needed}`, 'info');

        const catalogReady = await ensureProductsReady(vm, m, fundObj);
        if (!catalogReady || stopFlag) {
          if (!stopFlag) {
            const msg = `${row.clave} (catálogo de ${finSelected} no respondió)`;
            log(`❌ ${msg}`, 'err');
            issues.push(msg);
          }
          continue;
        }

        const findProd = () => (m.productsList || []).find((p) => {
          const code = norm(String(p.text || '').split('|')[0]);
          return code === norm(row.clave);
        });

        let prod = findProd();
        if (!prod) {
          await sleep(450);
          await waitUntil(() => !m.loadingProducts, 6000, 120);
          prod = findProd();
        }
        if (!prod) {
          const msg = `${row.clave} (no existe en el catálogo de ${finSelected})`;
          log(`❌ ${msg}`, 'err');
          issues.push(msg);
          continue;
        }

        m.idProduct = prod.value;
        m.idStock = null;
        m.lotList = [];
        vm.getLotsByProduct();
        await sleep(220);
        const lotsLoaded = await waitUntil(() => !m.loadingLot, 12000, 120);
        if (lotsLoaded && (!m.lotList || m.lotList.length === 0)) {
          await sleep(350);
          await waitUntil(() => !m.loadingLot, 5000, 120);
        }
        if (!lotsLoaded || stopFlag) {
          if (!stopFlag) {
            const msg = `${row.clave} (timeout cargando lotes)`;
            log(`❌ ${msg}`, 'err');
            issues.push(msg);
          }
          continue;
        }

        const matchingPallets = (m.lotList || [])
          .map(parseLotEntry)
          .filter((p) => norm(p.lot) === norm(row.lote) && p.cad === row.caducidad && p.stock > 0);

        const totalStock = matchingPallets.reduce((s, p) => s + p.stock, 0);
        if (totalStock < needed) {
          const msg = `${row.clave} | Lote ${row.lote} | Cad ${row.caducidad} (stock ${totalStock} < pedido ${needed})`;
          log(`❌ Omitida sin captura parcial: ${msg}`, 'err');
          issues.push(msg);
          continue;
        }

        matchingPallets.sort((a, b) => (b.isPiso - a.isPiso) || (b.stock - a.stock));

        const single = matchingPallets.find((p) => p.stock >= needed);
        const allocations = [];
        if (single) {
          allocations.push({ pallet: single, qty: needed });
        } else {
          let rem = needed;
          for (const p of matchingPallets) {
            if (rem <= 0) break;
            const take = Math.min(rem, p.stock);
            if (take > 0) {
              allocations.push({ pallet: p, qty: take });
              rem -= take;
            }
          }
        }

        let itemFailed = false;
        for (const alloc of allocations) {
          if (stopFlag) break;
          const beforeQty = countQtyInScald(vm, row.clave, row.lote, row.caducidad);

          m.idStock = alloc.pallet.value;
          m.quantity = String(alloc.qty);
          await vm.addStockInOrder();

          let confirmed = await waitUntil(
            () => !vm.$data.processing
              && countQtyInScald(vm, row.clave, row.lote, row.caducidad) >= beforeQty + alloc.qty,
            7000,
            180
          );

          if (!confirmed && !stopFlag && typeof vm.orderDetail === 'function' && vm.$data.idOrder) {
            try { await vm.orderDetail({ idOrder: vm.$data.idOrder }); } catch {}
            await sleep(450);
            confirmed = countQtyInScald(vm, row.clave, row.lote, row.caducidad) >= beforeQty + alloc.qty;
          }

          if (!confirmed && !stopFlag) {
            itemFailed = true;
            const msg = `${row.clave} (SCALD no confirmó tarima "${alloc.pallet.location}", cant ${alloc.qty})`;
            log(`❌ ${msg}`, 'err');
            issues.push(msg);
            break;
          }

          refreshCaptureStats('active');
          await sleep(180);
          await waitUntil(() => !vm.$data.processing && !m.loadingProducts, 8000, 120);
        }

        if (!itemFailed && !stopFlag) {
          okCount++;
          refreshCaptureStats('active');
        }
      }

      log('──────────────────────────────', 'info');
      const finalTotals = new Map();
      for (const r of rows) {
        const k = stockKey(r.clave, r.lote, r.caducidad);
        const prev = finalTotals.get(k) || { clave: r.clave, lote: r.lote, cad: r.caducidad, qty: 0 };
        prev.qty += r.qty;
        finalTotals.set(k, prev);
      }
      const mismatches = [];
      for (const entry of finalTotals.values()) {
        const inScald = countQtyInScald(vm, entry.clave, entry.lote, entry.cad);
        if (inScald !== entry.qty) {
          mismatches.push(`${entry.clave} (Lote ${entry.lote}): Excel ${entry.qty} vs SCALD ${inScald}`);
        }
      }

      refreshCaptureStats(mismatches.length || stopFlag ? 'warn' : 'ok');
      log(`✔ Terminado: ${okCount}/${rows.length} filas procesadas.`, mismatches.length ? 'warn' : 'ok');
      if (issues.length) {
        log(`⚠ Revisar manualmente (${issues.length}):`, 'warn');
        issues.forEach((x) => log(`  - ${x}`, 'err'));
      }
      if (mismatches.length) {
        log(`⚠ Diferencias detectadas en tabla (${mismatches.length}):`, 'warn');
        mismatches.forEach((x) => log(`  - ${x}`, 'warn'));
      } else if (!stopFlag) {
        log('✔ Auditoría 100% cuadrada: piezas y claves coinciden con Excel.', 'ok');
      }
      log('⏸ PAUSA: Revisa "Productos de la salida" antes de dar clic en "Finalizar salida".', 'blue');
    } catch (err) {
      log(`❌ Error inesperado en captura: ${err.message}`, 'err');
    } finally {
      stopTimer();
      setBusy(false);
    }
  }

  $start.addEventListener('click', runStage1Capture);

  // =========================================================================
  // 10. ETAPA 2 MASIVA — DETALLE DE RECOLECCIÓN (CASILLA GENERAL + CIERRE REAL)
  // =========================================================================
  function getActiveDialog() {
    const dialogs = [...document.querySelectorAll('.v-dialog--active')].filter(isVisible);
    return dialogs[dialogs.length - 1] || null;
  }

  function getModalPaginatorText(dialog) {
    const el = dialog?.querySelector('.v-data-footer__pagination');
    return el ? el.innerText.trim() : '';
  }

  function isHeaderCheckboxFullyChecked(headerBox) {
    if (!headerBox) return false;
    const icon = headerBox.querySelector('.v-icon');
    if (icon) {
      const cls = icon.className || '';
      if (cls.includes('mdi-checkbox-marked') && !cls.includes('mdi-minus')) return true;
      return false;
    }
    const inp = headerBox.tagName === 'INPUT' ? headerBox : headerBox.querySelector('input[type="checkbox"]');
    return !!(inp && inp.checked && !inp.indeterminate);
  }

  async function trySetItemsPerPage100(dialog) {
    const pag = getModalPaginatorText(dialog);
    const m = pag.match(/(\d+)\s*-\s*(\d+)\s+(?:of|de)\s+(\d+)/i);
    if (!m) return;
    const shown = parseInt(m[2], 10);
    const total = parseInt(m[3], 10);
    if (total <= 15 || shown >= total || shown >= 100) return;

    const selectSlot = dialog.querySelector('.v-data-footer__select .v-select__slot, .v-data-footer__select .v-input__slot');
    if (!selectSlot) return;
    selectSlot.click();

    const menuReady = await waitUntil(
      () => document.querySelectorAll('.menuable__content__active .v-list-item').length > 0,
      1500,
      50
    );
    if (!menuReady) return false;

    const options = [...document.querySelectorAll('.menuable__content__active .v-list-item')].filter(isVisible);
    let targetOpt = options.find((el) => el.innerText.trim() === '100');
    if (!targetOpt) {
      targetOpt = options.find((el) => /^(todos|all)$/i.test(el.innerText.trim()));
    }
    if (!targetOpt) {
      const numeric = options
        .map((el) => ({ el, n: parseInt(el.innerText.trim(), 10) }))
        .filter((x) => Number.isFinite(x.n) && x.n > shown)
        .sort((a, b) => b.n - a.n);
      if (numeric.length) targetOpt = numeric[0].el;
    }

    if (targetOpt) {
      targetOpt.click();
      const changed = await waitUntil(() => getModalPaginatorText(dialog) !== pag, 2000, 50);
      if (changed) await sleep(60);
      return changed;
    }

    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', code: 'Escape', bubbles: true }));
    return false;
  }

  function getRowCheckboxes(dialog) {
    return [...dialog.querySelectorAll('tbody .v-simple-checkbox, tbody .v-data-table__checkbox, tbody input[type="checkbox"]')];
  }

  function isRowCheckboxChecked(el) {
    if (!el) return false;
    const icon = el.querySelector?.('.v-icon');
    if (icon) return (icon.className || '').includes('mdi-checkbox-marked');
    const inp = el.tagName === 'INPUT' ? el : el.querySelector?.('input[type="checkbox"]');
    return Boolean(inp && inp.checked);
  }

  function countUncheckedRows(dialog) {
    const checks = getRowCheckboxes(dialog);
    if (!checks.length) return -1;
    return checks.filter((el) => !isRowCheckboxChecked(el)).length;
  }

  async function closeDialogSafely(dialog, pageVm, dialogProp) {
    if (!dialog) return true;
    const closeBtn = [...dialog.querySelectorAll('button')].find((b) => {
      if (!isVisible(b)) return false;
      const txt = norm(b.innerText || '');
      const hasCloseIcon = Boolean(b.querySelector('.mdi-close, .fa-times, .mdi-window-close'));
      return hasCloseIcon || txt === 'CERRAR' || txt === 'CANCELAR';
    });
    if (closeBtn) {
      try { closeBtn.click(); } catch {}
    } else {
      document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', code: 'Escape', keyCode: 27, which: 27, bubbles: true }));
    }
    const closed = await waitUntil(
      () => !dialog.isConnected || !isVisible(dialog) || !dialog.classList.contains('v-dialog--active'),
      3000,
      80
    );
    if (!closed && pageVm && dialogProp && dialogProp in (pageVm.$data || {})) {
      try { pageVm.$data[dialogProp] = false; } catch {}
      await sleep(150);
    }
    return closed;
  }

  async function markAllModalPages(dialog, expectedShp = '') {
    let pagesMarked = 0;
    let allChecked = true;
    let pageNum = 1;
    const shpRe = expectedShp ? new RegExp(`\\b${escapeReg(expectedShp)}\\b`, 'i') : null;

    const waitTableReady = async () => {
      await waitUntil(() => {
        const loadingBar = dialog.querySelector('.v-data-table__progress .v-progress-linear');
        const hasChecks = getRowCheckboxes(dialog).length > 0;
        const shpOk = !shpRe || shpRe.test(dialog.innerText || '');
        return (!loadingBar || !isVisible(loadingBar)) && hasChecks && shpOk;
      }, 10000, 70);
      await sleep(120);
    };

    await waitTableReady();

    // Si hay más de 15 productos, cambia Elementos por página a 100 para marcar en 1 o 2 clics
    const pageSizeChanged = await trySetItemsPerPage100(dialog);
    if (pageSizeChanged) {
      await waitTableReady();
    }

    while (!stopFlag) {
      if (pageNum > 1) {
        await waitTableReady();
      }

      const rowChecksBefore = getRowCheckboxes(dialog);
      if (!rowChecksBefore.length) {
        allChecked = false;
        break;
      }

      // Intento 1: clic en la casilla del encabezado (izquierda de "Financiamiento")
      const headerBox = dialog.querySelector(
        'thead .v-simple-checkbox, thead .v-data-table__checkbox, thead th:first-child .v-input--selection-controls__input, thead input[type="checkbox"]'
      );

      if (headerBox) {
        let tries = 0;
        while ((!isHeaderCheckboxFullyChecked(headerBox) || countUncheckedRows(dialog) > 0) && tries < 2 && !stopFlag) {
          headerBox.click();
          tries++;
          await waitUntil(() => isHeaderCheckboxFullyChecked(headerBox) && countUncheckedRows(dialog) === 0, 500, 50);
        }
      }

      // Intento 2 (respaldo infalible): si alguna fila siguió sin marcar, marcar fila por fila
      if (countUncheckedRows(dialog) !== 0 && !stopFlag) {
        const rowChecks = getRowCheckboxes(dialog);
        for (const el of rowChecks) {
          if (stopFlag) return { pagesMarked, allChecked: false };
          if (!isRowCheckboxChecked(el)) {
            const target = el.querySelector?.('.v-input--selection-controls__input, input[type="checkbox"]') || el;
            target.click();
            await sleep(30);
          }
        }
        await waitUntil(() => countUncheckedRows(dialog) === 0, 1200, 60);
      }

      if (countUncheckedRows(dialog) !== 0) {
        allChecked = false;
      }
      pagesMarked++;

      const prevPag = getModalPaginatorText(dialog);
      const nextBtn = dialog.querySelector(
        '.v-data-footer__icons-after button, button[aria-label*="Next"], button[aria-label*="Siguiente"]'
      );
      if (!nextBtn || nextBtn.disabled || nextBtn.classList.contains('v-btn--disabled')) {
        break;
      }

      nextBtn.click();
      pageNum++;
      const changed = await waitUntil(() => {
        const cur = getModalPaginatorText(dialog);
        return cur && cur !== prevPag;
      }, 6000, 60);

      if (!changed) break;
      if (pageNum > 100) break;
    }

    return { pagesMarked, allChecked };
  }

  async function openShpInCardComponent(cardVm, pageVm, dialogProp, shp, item) {
    const prevDlg = getActiveDialog();
    const isNewDialogOpen = () => {
      const active = getActiveDialog();
      return Boolean(pageVm.$data[dialogProp]) && active !== null && active !== prevDlg;
    };

    // Intento 1 (instantáneo): llamada directa a Vue sin escribir en "Buscar..."
    if (item) {
      let called = false;
      if (cardVm && typeof cardVm.getDetailOrder === 'function') {
        try { cardVm.getDetailOrder(item); called = true; } catch {}
      } else if (pageVm && typeof pageVm.getDetailOrder === 'function') {
        try { pageVm.getDetailOrder(item); called = true; } catch {}
      }
      if (called) {
        const openedDirect = await waitUntil(isNewDialogOpen, 1800, 60);
        if (openedDirect) return true;
      }
    }

    // Intento 2 (respaldo): usar el buscador local "Buscar..." de la sección y dar clic a la tarjeta del SHP
    if (cardVm && cardVm.$el) {
      const inp = cardVm.$el.querySelector('input');
      if (inp) {
        const setter = Object.getOwnPropertyDescriptor(pageWin.HTMLInputElement.prototype, 'value')?.set;
        if (setter) setter.call(inp, shp);
        else inp.value = shp;
        inp.dispatchEvent(new Event('input', { bubbles: true }));
      } else {
        cardVm.$data.searchT = shp;
      }
      if (typeof cardVm.search === 'function') {
        try { cardVm.search(); } catch {}
      }

      const re = new RegExp(`\\b${escapeReg(shp)}\\b`, 'i');
      const findCard = () => [...cardVm.$el.querySelectorAll('.v-card, [role="button"], .card')]
        .find((el) => isVisible(el) && re.test(el.innerText || ''));

      await waitUntil(() => findCard() !== undefined, 2000, 60);
      const cardEl = findCard();
      if (cardEl) {
        cardEl.click();
        return await waitUntil(isNewDialogOpen, 3000, 60);
      }
    }

    return false;
  }

  function findCardVmForList(cards, targetList, shp, phaseLabel = '') {
    // 1. Coincidencia exacta por referencia de lista (prop o data)
    for (const c of cards) {
      const dataList = c.$data?.shipmentList || c.$data?.shipments;
      const propList = c.$props?.shipmentList || c.$props?.shipments;
      if (dataList === targetList || propList === targetList) return c;
    }
    // 2. Coincidencia por título de sección / orden (evita elegir Recolección durante Validación)
    if (phaseLabel) {
      const wantVal = /VALIDA/.test(norm(phaseLabel));
      const byTitle = cards.find((c) => {
        const container = c.$el?.closest('.v-card, section, .container') || c.$el?.parentElement;
        const txt = norm(container?.innerText || '').slice(0, 120);
        return wantVal ? txt.includes('VALIDACION') : (txt.includes('RECOLECCION') && !txt.includes('VALIDACION'));
      });
      if (byTitle) return byTitle;
      if (cards.length >= 2) return wantVal ? cards[1] : cards[0];
    }
    // 3. Respaldo por contenido del SHP
    for (const c of cards) {
      const list = c.$data?.shipmentList || c.$data?.shipments || [];
      if (findItemByShp(list, shp)) return c;
    }
    return null;
  }

  function getPickingPhaseLists(pvm, cards, listKey, phaseLabel) {
    const lists = [];
    const mainList = pvm?.$data?.[listKey];
    if (Array.isArray(mainList)) lists.push(mainList);
    const phaseCard = findCardVmForList(cards, mainList, '', phaseLabel);
    if (phaseCard) {
      const cData = phaseCard.$data?.shipmentList || phaseCard.$data?.shipments;
      const cProp = phaseCard.$props?.shipmentList || phaseCard.$props?.shipments;
      if (Array.isArray(cData) && !lists.includes(cData)) lists.push(cData);
      if (Array.isArray(cProp) && !lists.includes(cProp)) lists.push(cProp);
    }
    return { lists, phaseCard };
  }

  function isShpVisibleInCardDom(cardVm, shp) {
    if (!cardVm?.$el || !shp) return false;
    const re = new RegExp(`\\b${escapeReg(shp)}\\b`, 'i');
    return [...cardVm.$el.querySelectorAll('.v-card, [role="button"], .card')]
      .some((el) => isVisible(el) && re.test(el.innerText || ''));
  }

  function findPickingEntry(pvm, cards, listKey, phaseLabel, shp) {
    const { lists, phaseCard } = getPickingPhaseLists(pvm, cards, listKey, phaseLabel);
    for (const l of lists) {
      const item = findItemByShp(l, shp);
      if (item) return { found: true, item, cardVm: phaseCard || findCardVmForList(cards, l, shp, phaseLabel) };
    }
    if (phaseCard && isShpVisibleInCardDom(phaseCard, shp)) {
      return { found: true, item: null, cardVm: phaseCard };
    }
    return { found: false, item: null, cardVm: phaseCard };
  }

  async function processPickingPhase(pvm, shps, phaseLabel, listKey) {
    let ok = 0;
    let cachedCards = getCardShipmentsVMs();
    updateStatsBar(`${phaseLabel}: 0/${shps.length} SHP`, 'En proceso...', 'active');
    log(`▶ ${phaseLabel} (${shps.length} SHP)...`, 'blue');

    for (let i = 0; i < shps.length; i++) {
      if (stopFlag) break;
      const shp = shps[i];

      cachedCards = cachedCards.filter((c) => c?.$el?.isConnected);
      if (!cachedCards.length) cachedCards = getCardShipmentsVMs();

      let entry = findPickingEntry(pvm, cachedCards, listKey, phaseLabel, shp);
      if (!entry.found) {
        await waitUntil(
          () => {
            if (!pvm.$data.loading) {
              const eNow = findPickingEntry(pvm, cachedCards, listKey, phaseLabel, shp);
              return eNow.found;
            }
            return false;
          },
          2200,
          90
        );
        if (stopFlag) break;
        cachedCards = getCardShipmentsVMs();
        entry = findPickingEntry(pvm, cachedCards, listKey, phaseLabel, shp);
      }

      if (!entry.found) {
        log(`[${i + 1}/${shps.length}] ⏭ ${shp} no está en ${phaseLabel}.`, 'info');
        continue;
      }

      const item = entry.item;
      const cardVm = entry.cardVm;

      log(`[${i + 1}/${shps.length}] Abriendo ${shp} en ${phaseLabel}...`, 'info');
      const opened = await openShpInCardComponent(cardVm, pvm, 'dialogPicking', shp, item);
      if (!opened) {
        log(`❌ No abrió la ficha de ${shp} en ${phaseLabel}.`, 'err');
        continue;
      }

      const dlg = getActiveDialog();
      if (!dlg) continue;

      const markRes = await markAllModalPages(dlg, shp);
      if (stopFlag) break;

      if (!markRes.allChecked) {
        log(`⚠ ${shp}: Quedaron filas sin marcar en ${phaseLabel}; no se cerró para evitar error. Cerrando ficha...`, 'warn');
        await closeDialogSafely(dlg, pvm, 'dialogPicking');
        continue;
      }

      // Reconoce tanto "Finalizar recolección" como "Finalizar validación de recolección"
      const finBtn = [...dlg.querySelectorAll('button')].find(
        (b) => isVisible(b) && /FINALIZAR.*RECOLECCI/.test(norm(b.innerText || ''))
      );
      if (!finBtn) {
        log(`❌ No encontré el botón Finalizar en ${shp}.`, 'err');
        await closeDialogSafely(dlg, pvm, 'dialogPicking');
        continue;
      }

      const finEnabled = await waitUntil(() => !finBtn.disabled && !finBtn.classList.contains('v-btn--disabled'), 5000, 60);
      if (stopFlag) break;
      if (!finEnabled) {
        log(`❌ ${shp}: El botón Finalizar siguió deshabilitado; revisa en pantalla.`, 'err');
        await closeDialogSafely(dlg, pvm, 'dialogPicking');
        continue;
      }
      finBtn.click();

      const isThisDialogClosed = () =>
        !dlg.isConnected || !isVisible(dlg) || !dlg.classList.contains('v-dialog--active');

      const closed = await waitUntil(isThisDialogClosed, 8000, 60);
      if (stopFlag) break;
      if (closed) {
        // Esperar brevemente a que SCALD actualice la lista y retire el SHP cerrado (máx. 2s)
        await waitUntil(() => !findItemByShp(pvm.$data[listKey] || [], shp), 2000, 80);
        ok++;
        updateStatsBar(`${phaseLabel}: ${ok}/${shps.length} SHP`, `Último: ${shp}`, 'active');
        log(`✔ ${shp}: ${phaseLabel} finalizada (${markRes.pagesMarked} pág.).`, 'ok');
        await sleep(100);
      } else {
        log(
          `⚠ ${shp}: La ventana tardó en cerrar (dialogPicking=${Boolean(pvm.$data.dialogPicking)}, loading=${Boolean(pvm.$data.loading)}). Cerrando ficha...`,
          'warn'
        );
        await closeDialogSafely(dlg, pvm, 'dialogPicking');
      }
    }
    return ok;
  }

  function getCurrentWarehouseName() {
    const sel = document.querySelector(
      'header .v-select__selection, .v-app-bar .v-select__selection, .v-toolbar .v-select__selection'
    );
    if (sel?.innerText?.trim()) return sel.innerText.trim();
    const inp = document.querySelector(
      'header .v-select input, .v-app-bar .v-select input, .v-toolbar .v-select input'
    );
    return (inp?.value || '').trim();
  }

  function isDefaultMacrocedisWarehouse(name) {
    const n = norm(name);
    return !n || n.includes('CC0002') || n.includes('PENSIV MACROCEDIS');
  }

  async function runStage2Batch() {
    const pvm = getPickingVM();

    const existingDialog = getActiveDialog();
    if (existingDialog && (!pvm || pvm.$data.dialogPicking)) {
      stopFlag = false;
      setBusy(true);
      try {
        log('☑ Marcando todas las páginas de la ventana abierta...', 'blue');
        const markRes = await markAllModalPages(existingDialog);
        log(
          markRes.allChecked
            ? `✔ Listo: ${markRes.pagesMarked} página(s) marcada(s).`
            : `⚠ Revisado (${markRes.pagesMarked} pág.), pero quedaron filas sin marcar.`,
          markRes.allChecked ? 'ok' : 'warn'
        );
      } catch (err) {
        log(`❌ Error marcando páginas: ${err.message}`, 'err');
      } finally {
        setBusy(false);
      }
      return;
    }

    if (!pvm) {
      log('⚠ Entra a "Recolección → Detalle de recolección" para ejecutar la Etapa 2.', 'warn');
      return;
    }

    const shps = parseShpList($shp.value);
    if (!shps.length) {
      log('⚠ No hay SHP en la cola. Detecta o pega al menos un SHP.', 'warn');
      return;
    }

    stopFlag = false;
    setBusy(true);
    clearLog();
    startTimer();

    try {
      const recOk = await processPickingPhase(pvm, shps, 'Recolección', 'shipmentPickingList');
      let valOk = 0;
      if (!stopFlag) {
        if (recOk > 0) {
          const countInVal = () => {
            const cards = getCardShipmentsVMs();
            return shps.filter((s) => findPickingEntry(pvm, cards, 'shipmentPickingValidateList', 'Validación', s).found).length;
          };

          log('⏳ Esperando que SCALD actualice Validación de Recolección...', 'info');
          await waitUntil(() => countInVal() > 0, 2500, 120);

          // Opción 1: llamar al método interno updateOrigin() de SCALD sin recargar toda la página
          if (!stopFlag && countInVal() < recOk && typeof pvm.updateOrigin === 'function') {
            log('🔄 Refrescando lista de Validación desde SCALD...', 'info');
            try { await pvm.updateOrigin(); } catch {}
            await waitUntil(() => countInVal() > 0, 4500, 120);
            if (!stopFlag && countInVal() > 0 && countInVal() < recOk) {
              await waitUntil(() => countInVal() >= recOk, 2500, 120);
            }
          }

          // Opción 2 (respaldo): solo recargar si está en PENSIV MACROCEDIS (CC0002);
          // en otros almacenes (ej. UMM1) NUNCA hacer F5 porque SCALD los regresaría a CC0002
          if (!stopFlag && countInVal() === 0) {
            const currentWh = getCurrentWarehouseName();
            if (!isDefaultMacrocedisWarehouse(currentWh)) {
              log(`⚠ Almacén "${currentWh}": no se recarga la página para no cambiar tu almacén. Refresca la sección manualmente y vuelve a pulsar Etapa 2.`, 'warn');
            } else {
              try {
                sessionStorage.setItem(RESUME_STAGE2_KEY, JSON.stringify({
                  shps,
                  recOk,
                  ts: Date.now()
                }));
                log('🔄 Recargando página para cargar Validación (continuará automáticamente)...', 'warn');
                await sleep(300);
                pageWin.location.reload();
                return;
              } catch {}
            }
          }
        }
        valOk = await processPickingPhase(pvm, shps, 'Validación', 'shipmentPickingValidateList');
      }
      updateStatsBar(`Etapa 2: ${recOk} Rec / ${valOk} Val`, `Cola: ${shps.length} SHP`, stopFlag ? 'warn' : 'ok');
      log(`🏁 Etapa 2 terminada: ${recOk} Recolección, ${valOk} Validación.`, 'ok');
    } catch (err) {
      log(`❌ Error en Etapa 2: ${err.message}`, 'err');
    } finally {
      stopTimer();
      setBusy(false);
    }
  }

  $runStage2.addEventListener('click', runStage2Batch);

  // Reanudación automática de Validación tras recarga (F5) de Etapa 2
  async function tryResumeStage2Validation() {
    let saved = null;
    try {
      const raw = sessionStorage.getItem(RESUME_STAGE2_KEY);
      if (!raw) return;
      sessionStorage.removeItem(RESUME_STAGE2_KEY);
      saved = JSON.parse(raw);
    } catch {
      return;
    }
    if (!saved || !Array.isArray(saved.shps) || !saved.shps.length) return;
    if (Date.now() - (saved.ts || 0) > 90000) return;

    stopFlag = false;
    setBusy(true);
    clearLog();
    startTimer();
    try {
      log('🔄 Página recargada: esperando lista de Validación de Recolección...', 'blue');
      let pvm = null;
      await waitUntil(() => {
        pvm = getPickingVM();
        if (!pvm) return false;
        const cards = getCardShipmentsVMs();
        return saved.shps.some((s) => findPickingEntry(pvm, cards, 'shipmentPickingValidateList', 'Validación', s).found);
      }, 15000, 200);

      if (!pvm || stopFlag) {
        if (!stopFlag) log('⚠ No se detectó la pantalla de Recolección tras recargar.', 'warn');
        return;
      }

      const valOk = await processPickingPhase(pvm, saved.shps, 'Validación', 'shipmentPickingValidateList');
      const recOk = Number(saved.recOk) || 0;
      updateStatsBar(`Etapa 2: ${recOk} Rec / ${valOk} Val`, `Cola: ${saved.shps.length} SHP`, stopFlag ? 'warn' : 'ok');
      log(`🏁 Etapa 2 terminada: ${recOk} Recolección, ${valOk} Validación.`, 'ok');
    } catch (err) {
      log(`❌ Error al reanudar Validación: ${err.message}`, 'err');
    } finally {
      stopTimer();
      setBusy(false);
    }
  }
  setTimeout(tryResumeStage2Validation, 1200);

  // =========================================================================
  // 11. ETAPA 3 MASIVA — DETALLE DE ENVÍOS (PAUSA EN CADA MODAL PARA ETIQUETA)
  // =========================================================================
  function extractCluesFromItem(item, shp, cardEnv, dlg) {
    if (item && typeof item === 'object') {
      for (const val of Object.values(item)) {
        if (typeof val === 'string') {
          const c = extractCluesFromText(val);
          if (c) return c;
        }
      }
      try {
        const c = extractCluesFromText(JSON.stringify(item));
        if (c) return c;
      } catch {}
    }
    if (shp && shpCluesCache.has(shp)) {
      return shpCluesCache.get(shp);
    }
    if (shp && cardEnv?.$el) {
      const re = new RegExp(`\\b${escapeReg(shp)}\\b`, 'i');
      const cardEl = [...cardEnv.$el.querySelectorAll('.v-card, [role="button"], .card')]
        .find((el) => re.test(el.innerText || ''));
      if (cardEl) {
        const c = extractCluesFromText(cardEl.innerText || '');
        if (c) return c;
      }
    }
    if (dlg) {
      const dlgText = dlg.innerText || '';
      const c = extractCluesFromText(dlgText);
      if (c) return c;
      if (!shp) {
        const m = dlgText.toUpperCase().match(/SHP-\d+/);
        if (m && shpCluesCache.has(m[0])) return shpCluesCache.get(m[0]);
      }
    }
    return '';
  }

  function resolveStage3Folio(shp, item, cardEnv, dlg) {
    if ($onlyClues.checked) {
      return {
        status: parsedExcel.folio ? 'single' : 'none',
        folio: parsedExcel.folio || '',
        clues: parsedExcel.clues || '',
        folios: parsedExcel.folio ? [parsedExcel.folio] : []
      };
    }
    const clues = extractCluesFromItem(item, shp, cardEnv, dlg);
    if (!clues) return { status: 'no-clues', folio: '', clues: '', folios: [] };
    const folios = parsedCluesFolios.map.get(clues) || [];
    if (folios.length === 1) return { status: 'ok', folio: folios[0], clues, folios };
    if (folios.length > 1) return { status: 'conflict', folio: '', clues, folios };
    return { status: 'missing', folio: '', clues, folios: [] };
  }

  function stage3OutlineForStatus(status) {
    if (status === 'ok' || status === 'single') return '#4ade80';
    if (status === 'conflict') return '#fbbf24';
    if (status === 'missing' || status === 'no-clues') return '#f87171';
    return '';
  }

  async function fillTransferModal(dialog, folio, outlineColor = '#4ade80') {
    const ready = await waitUntil(() => {
      const inputs = [...dialog.querySelectorAll('input')].filter(isVisible);
      return inputs.length >= 3;
    }, 10000, 50);
    if (!ready) return false;
    await sleep(60);

    const findInputByLabel = (regex) => {
      const wraps = [...dialog.querySelectorAll('.v-input')];
      for (const w of wraps) {
        const lbl = w.querySelector('label')?.innerText || '';
        const inp = w.querySelector('input');
        if (inp && isVisible(inp) && regex.test(norm(lbl))) return inp;
      }
      return null;
    };

    const inpConductor = findInputByLabel(/CONDUCTOR/);
    const inpPlaca = findInputByLabel(/PLACA/);
    const inpEconomico = findInputByLabel(/ECONOMICO/);
    const inpEtiqueta = findInputByLabel(/ETIQUETA/);

    if (inpConductor) setNativeInputValue(inpConductor, 'NA', false);
    if (inpPlaca) setNativeInputValue(inpPlaca, 'NA', false);
    if (inpEconomico) setNativeInputValue(inpEconomico, '0', false);
    if (inpEtiqueta && folio) {
      const needsEnter = Boolean(inpEtiqueta.closest('.v-combobox, .v-autocomplete'));
      setNativeInputValue(inpEtiqueta, folio, needsEnter);
      if (outlineColor) {
        inpEtiqueta.style.outline = `2px solid ${outlineColor}`;
        setTimeout(() => { inpEtiqueta.style.outline = ''; }, 4000);
      }
    } else if (inpEtiqueta && !folio && outlineColor) {
      inpEtiqueta.style.outline = `2px solid ${outlineColor}`;
      setTimeout(() => { inpEtiqueta.style.outline = ''; }, 5000);
    }
    return true;
  }

  async function runStage3Batch() {
    const evm = getEnviosVM();
    const folio = parsedExcel.folio || '';

    const openDlg = getActiveDialog();
    if (openDlg && (!evm || evm.$data.dialogShipment)) {
      stopFlag = false;
      setBusy(true);
      try {
        const cardEnv = getCardShipmentsVMs()[0] || null;
        const resolved = resolveStage3Folio('', null, cardEnv, openDlg);
        await fillTransferModal(openDlg, resolved.folio, stage3OutlineForStatus(resolved.status));
        if (resolved.status === 'ok' || resolved.status === 'single') {
          log(`✔ Campos llenados${resolved.clues ? ` (${resolved.clues})` : ''} — Etiqueta: ${resolved.folio}. Verifica y da clic en "Generar traslado".`, 'ok');
        } else if (resolved.status === 'conflict') {
          log(`⚠ ${resolved.clues} tiene folios distintos en tu tabla (${resolved.folios.join(' / ')}). Etiqueta vacía: revisa y escríbela manualmente.`, 'warn');
        } else if (resolved.status === 'missing') {
          log(`❌ ${resolved.clues} no está en tu tabla CLUES / Folio. Etiqueta vacía: escríbela manualmente.`, 'err');
        } else if (resolved.status === 'no-clues') {
          log('⚠ No se detectó la CLUES en esta ventana. Etiqueta vacía: escríbela manualmente.', 'warn');
        } else {
          log('✔ Campos llenados (sin Excel pegado: escribe la Etiqueta manualmente).', 'ok');
        }
      } catch (err) {
        log(`❌ Error llenando traslado: ${err.message}`, 'err');
      } finally {
        setBusy(false);
      }
      return;
    }

    if (!evm) {
      log('⚠ Entra a "Envíos → Detalle de envíos" para ejecutar la Etapa 3.', 'warn');
      return;
    }

    const shps = parseShpList($shp.value);
    if (!shps.length) {
      log('⚠ No hay SHP en la cola. Detecta o pega al menos un SHP.', 'warn');
      return;
    }

    stopFlag = false;
    setBusy(true);
    clearLog();
    startTimer();

    let done = 0;
    const completedByFolio = new Map();
    try {
      let cardEnv = getCardShipmentsVMs()[0] || null;
      const getEnviosItem = (shp) => {
        const cardList = cardEnv?.$data?.shipmentList || cardEnv?.$data?.shipments || [];
        const pageList = evm.$data.shipmentsList || [];
        return findItemByShp(cardList, shp) || findItemByShp(pageList, shp);
      };

      const headerNote = $onlyClues.checked
        ? (folio ? `Etiqueta: ${folio}` : 'Sin Folio en Excel')
        : `Modo multi-CLUES (${parsedCluesFolios.map.size} CLUES en tabla)`;
      updateStatsBar(`Traslados: 0/${shps.length} SHP`, `Pendientes: ${shps.length}`, 'active');
      log(`▶ Etapa 3 — Traslados (${shps.length} SHP) | ${headerNote}`, 'blue');

      for (let i = 0; i < shps.length; i++) {
        if (stopFlag) break;
        const shp = shps[i];

        if (!cardEnv?.$el?.isConnected) {
          cardEnv = getCardShipmentsVMs()[0] || null;
        }

        let item = getEnviosItem(shp);
        if (!item) {
          await waitUntil(
            () => Boolean(getEnviosItem(shp)) || (!evm.$data.loading && !evm.$data.sending),
            4000,
            80
          );
          if (stopFlag) break;
          item = getEnviosItem(shp);
        }
        if (!item) {
          log(`[${i + 1}/${shps.length}] ⏭ ${shp} no está pendiente de traslado.`, 'info');
          continue;
        }

        log(`[${i + 1}/${shps.length}] Abriendo ${shp}...`, 'info');
        const opened = await openShpInCardComponent(cardEnv, evm, 'dialogShipment', shp, item);
        if (!opened) {
          log(`❌ No abrió la ficha de ${shp}.`, 'err');
          continue;
        }

        const dlg = getActiveDialog();
        if (!dlg) continue;

        const resolved = resolveStage3Folio(shp, item, cardEnv, dlg);
        await fillTransferModal(dlg, resolved.folio, stage3OutlineForStatus(resolved.status));
        if (resolved.status === 'ok') {
          log(`⏸ [${i + 1}/${shps.length}] ${shp} (${resolved.clues}) → ${resolved.folio} — Revisa y da clic en "Generar traslado" (o ⏹).`, 'ok');
        } else if (resolved.status === 'conflict') {
          log(`⚠ [${i + 1}/${shps.length}] ${shp} (${resolved.clues}): 2+ folios distintos (${resolved.folios.join(' / ')}). Etiqueta vacía — revisa antes de generar.`, 'warn');
        } else if (resolved.status === 'missing') {
          log(`❌ [${i + 1}/${shps.length}] ${shp} (${resolved.clues}): no está en tu tabla CLUES / Folio. Etiqueta vacía — escríbela manual.`, 'err');
        } else if (resolved.status === 'no-clues') {
          log(`⚠ [${i + 1}/${shps.length}] ${shp}: no se detectó la CLUES. Etiqueta vacía — escríbela manual.`, 'warn');
        } else {
          log(`⏸ [${i + 1}/${shps.length}] ${shp} listo — Revisa la Etiqueta y da clic en "Generar traslado" (o ⏹ para salir).`, 'blue');
        }

        const isThisDialogClosed = () =>
          !dlg.isConnected || !isVisible(dlg) || !dlg.classList.contains('v-dialog--active');

        while (!stopFlag && !isThisDialogClosed()) {
          await sleep(120);
        }

        if (stopFlag) {
          log('⏹ Etapa 3 detenida por el usuario.', 'warn');
          break;
        }

        done++;
        if (resolved.folio) {
          const gKey = `${norm(resolved.folio)}||${norm(resolved.clues || '')}`;
          if (!completedByFolio.has(gKey)) {
            completedByFolio.set(gKey, {
              folio: resolved.folio,
              clues: resolved.clues || '',
              shps: []
            });
          }
          completedByFolio.get(gKey).shps.push(shp);
        }
        updateStatsBar(`Traslados: ${done}/${shps.length} SHP`, `Pendientes: ${Math.max(0, shps.length - done)}`, 'active');
        log(`✔ ${shp} cerrado. Avanzando...`, 'ok');
        await sleep(150);
      }

      if (!stopFlag) {
        updateStatsBar(`Traslados: ${done}/${shps.length} SHP`, 'Completado', done === shps.length ? 'ok' : 'warn');
        log(`🏁 Etapa 3 terminada (${done}/${shps.length} SHP procesados).`, 'ok');

        // Reporte automático a PULSO MC (1 POST /complete por cada folio único cerrado)
        const pulsoToken = ($pulsoToken.value || '').trim();
        if (pulsoToken && done > 0 && completedByFolio.size > 0) {
          const hadWarnings = done < shps.length;
          for (const grp of completedByFolio.values()) {
            const cRes = await pulsoPost('/api/ext/pickings/complete', {
              folio: grp.folio,
              clues: grp.clues,
              scald_orden_id: grp.shps.join(', '),
              had_warnings: hadWarnings
            }, pulsoToken);
            if (cRes.ok && cRes.data) {
              const cred = cRes.data.credits_awarded ?? 0;
              const pct = cRes.data.event_progress_pct != null ? ` | Avance: ${cRes.data.event_progress_pct}%` : '';
              log(`🏆 PULSO (${grp.folio}): +${cred} crédito(s)${pct}`, 'ok');
            } else {
              log(`⚠ PULSO no registró cierre de ${grp.folio} (${cRes.status || cRes.error || 'sin conexión'}).`, 'warn');
            }
          }
        }
      } else {
        updateStatsBar(`Traslados: ${done}/${shps.length} SHP`, 'Detenido', 'warn');
      }
    } catch (err) {
      log(`❌ Error en Etapa 3: ${err.message}`, 'err');
    } finally {
      stopTimer();
      setBusy(false);
    }
  }

  $runStage3.addEventListener('click', runStage3Batch);

  // =========================================================================
  // 12. DESCARGA RÁPIDA DE PDFs RENOMBRADOS A SHP (1 BÚSQUEDA + SIN RECARGA FINAL)
  // =========================================================================
  function findSalidasSearchInput(table) {
    const card = table?.closest('.v-card, .container, main') || document;
    const wraps = [...card.querySelectorAll('.v-input')];
    for (const w of wraps) {
      const lbl = norm(w.querySelector('label')?.innerText || '');
      const inp = w.querySelector('input');
      if (inp && isVisible(inp) && lbl.includes('BUSCAR')) return inp;
    }
    return null;
  }

  function findPdfButtonInRow(tr) {
    if (!tr) return null;
    const actionCell = tr.querySelector('td:last-child') || tr;
    const pdfIcon = actionCell.querySelector('.mdi-file-pdf, .mdi-file-pdf-box, [class*="pdf"], .fa-file-pdf');
    if (pdfIcon) return pdfIcon.closest('button, a') || pdfIcon;
    const btns = [...actionCell.querySelectorAll('button, a, i')].filter(isVisible);
    return btns[1] || btns[0] || null;
  }

  function resolveFolioForPdf(shp, rowObj) {
    if ($onlyClues.checked) {
      return parsedExcel.folio || '';
    }
    const clues = extractCluesFromText(rowObj?.destino || '') || shpCluesCache.get(shp) || '';
    if (!clues) return '';
    const folios = parsedCluesFolios.map.get(clues) || [];
    return folios.length === 1 ? folios[0] : '';
  }

  function triggerDirectPdfSave(url, filename, fallbackOpen, onBlobReady = null) {
    const downloadBlobUrl = (blobUrl, revokeAfter = false) => {
      const a = document.createElement('a');
      a.__shDirectDownload = true;
      a.href = blobUrl;
      a.download = filename;
      a.style.display = 'none';
      document.body.appendChild(a);
      a.click();
      setTimeout(() => {
        a.remove();
        if (revokeAfter) {
          try { URL.revokeObjectURL(blobUrl); } catch {}
        }
      }, 3000);
    };

    const isInline = String(url).startsWith('blob:') || String(url).startsWith('data:');
    if (isInline && typeof onBlobReady !== 'function') {
      downloadBlobUrl(url, false);
      return Promise.resolve();
    }

    return fetch(url, isInline ? {} : { credentials: 'include' })
      .then((res) => {
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        return res.blob();
      })
      .then(async (blob) => {
        const objUrl = URL.createObjectURL(blob);
        downloadBlobUrl(objUrl, true);
        if (typeof onBlobReady === 'function') {
          await onBlobReady(blob);
        }
      })
      .catch(() => {
        if (isInline) {
          downloadBlobUrl(url, false);
        } else if (typeof fallbackOpen === 'function') {
          fallbackOpen(url, '_blank');
        }
      });
  }

  async function runDownloadPdfs(sendToCtv = false) {
    const table = isSalidasTableVisible();
    if (!table) {
      log('⚠ Ve primero a "Salidas → Salida general" para descargar los PDFs rápidamente.', 'warn');
      return;
    }

    const shps = parseShpList($shp.value);
    if (!shps.length) {
      log('⚠ No hay SHP en la cola para descargar.', 'warn');
      return;
    }

    stopFlag = false;
    setBusy(true);
    clearLog();
    startTimer();

    let ctvReady = false;
    let ctvSent = 0;
    let firstCtvUpload = true;

    if (sendToCtv) {
      log('🔌 Verificando conexión con VPI (Validación & Post-It)...', 'blue');
      let ping = await pingCtv(1500);
      if (!ping) {
        log('🚀 VPI está cerrada. Intentando abrirla automáticamente...', 'info');
        triggerCtvLaunch();
        const startWait = Date.now();
        while (!stopFlag && Date.now() - startWait < 16000) {
          await sleep(700);
          ping = await pingCtv(1200);
          if (ping) break;
        }
      }
      if (ping && ping.ok) {
        ctvReady = true;
        log('🟢 VPI conectada. Se guardarán en Descargas y se enviarán directo.', 'ok');
      } else if (!stopFlag) {
        log('⚠ No se detectó VPI. Se guardarán solo en Descargas.', 'warn');
      }
    }

    let ok = 0;
    const searchInput = findSalidasSearchInput(table);

    let activePdfShp = null;
    let activePdfFolio = '';
    let interceptedCount = 0;
    let pendingUploadPromise = null;
    const origWindowOpen = pageWin.open;
    const origAnchorClick = pageWin.HTMLAnchorElement.prototype.click;

    const handleBlobForCtv = async (blob, targetShp, targetFolio) => {
      if (!ctvReady) return;
      try {
        const doReplace = firstCtvUpload && $ctvReplace.checked;
        await uploadBlobToCtv(blob, `${targetShp}.pdf`, {
          replace: doReplace,
          folio: targetFolio
        });
        firstCtvUpload = false;
        ctvSent++;
        log(`➤ ${targetShp}.pdf enviado a VPI${targetFolio ? ` (Folio: ${targetFolio})` : ''}.`, 'ok');
      } catch (err) {
        log(`⚠ ${targetShp}.pdf guardado en Descargas, pero falló envío a VPI: ${err.message}`, 'warn');
      }
    };

    pageWin.open = function (url, target, features) {
      if (activePdfShp && url) {
        const targetShp = activePdfShp;
        const targetFolio = activePdfFolio;
        activePdfShp = null;
        interceptedCount++;
        pendingUploadPromise = triggerDirectPdfSave(
          url,
          `${targetShp}.pdf`,
          origWindowOpen.bind(pageWin),
          ctvReady ? (blob) => handleBlobForCtv(blob, targetShp, targetFolio) : null
        );
        return null;
      }
      return origWindowOpen.call(pageWin, url, target, features);
    };

    pageWin.HTMLAnchorElement.prototype.click = function () {
      if (activePdfShp && !this.__shDirectDownload && this.href && (this.href.startsWith('blob:') || /\.pdf(\?|$)/i.test(this.href) || this.hasAttribute('download'))) {
        const targetShp = activePdfShp;
        const targetFolio = activePdfFolio;
        const href = this.href;
        activePdfShp = null;
        interceptedCount++;
        this.download = `${targetShp}.pdf`;
        this.removeAttribute('target');
        if (ctvReady) {
          const isInline = href.startsWith('blob:') || href.startsWith('data:');
          pendingUploadPromise = fetch(href, isInline ? {} : { credentials: 'include' })
            .then((r) => (r.ok ? r.blob() : Promise.reject(new Error(`HTTP ${r.status}`))))
            .then((blob) => handleBlobForCtv(blob, targetShp, targetFolio))
            .catch((err) => {
              log(`⚠ ${targetShp}.pdf guardado en Descargas, pero falló envío a VPI: ${err.message}`, 'warn');
            });
        }
      }
      return origAnchorClick.call(this);
    };

    try {
      updateStatsBar(`PDFs: 0/${shps.length}`, `Restantes: ${shps.length}`, 'active');
      log(
        ctvReady
          ? `▶ Descargando y enviando ${shps.length} PDF(s) a VPI...`
          : `▶ Guardando ${shps.length} PDF(s) directo en Descargas...`,
        'blue'
      );

      for (let i = 0; i < shps.length; i++) {
        if (stopFlag) break;
        const shp = shps[i];

        let rowObj = readSalidasTableRows(table).find((r) => r.shp === shp);

        if (!rowObj && searchInput) {
          const isSalidasBusy = () => {
            const bar = table.closest('.v-data-table')?.querySelector('.v-data-table__progress .v-progress-linear');
            if (bar && isVisible(bar)) return true;
            return [...document.querySelectorAll('.v-overlay--active')].some(isVisible);
          };

          for (let attempt = 0; attempt < 2 && !rowObj && !stopFlag; attempt++) {
            await waitUntil(() => !isSalidasBusy(), 6000, 150);
            if (stopFlag) break;
            setNativeInputValue(searchInput, shp);
            const found = await waitUntil(
              () => !isSalidasBusy() && readSalidasTableRows(table).some((r) => r.shp === shp),
              attempt === 0 ? 15000 : 10000,
              180
            );
            if (found) {
              await sleep(180);
              rowObj = readSalidasTableRows(table).find((r) => r.shp === shp);
            }
          }
        }

        if (!rowObj) {
          log(`[${i + 1}/${shps.length}] ❌ No encontré ${shp} en la tabla de Salidas.`, 'err');
          continue;
        }

        const pdfBtn = findPdfButtonInRow(rowObj.tr);
        if (!pdfBtn) {
          log(`[${i + 1}/${shps.length}] ❌ No encontré botón PDF en ${shp}.`, 'err');
          continue;
        }

        const beforeIntercept = interceptedCount;
        pendingUploadPromise = null;
        activePdfShp = shp;
        activePdfFolio = resolveFolioForPdf(shp, rowObj);
        log(`📄 [${i + 1}/${shps.length}] Solicitando ${shp}.pdf (${rowObj.estatus})...`, 'info');
        pdfBtn.click();

        const gotPdf = await waitUntil(() => interceptedCount > beforeIntercept, 20000, 150);
        activePdfShp = null;
        if (stopFlag) break;

        if (gotPdf) {
          if (pendingUploadPromise) {
            try { await pendingUploadPromise; } catch {}
            pendingUploadPromise = null;
          }
          ok++;
          updateStatsBar(
            `PDFs: ${ok}/${shps.length}`,
            ctvReady ? `VPI: ${ctvSent}/${shps.length}` : `Restantes: ${Math.max(0, shps.length - ok)}`,
            'active'
          );
          log(`✔ [${i + 1}/${shps.length}] ${shp}.pdf guardado.`, 'ok');
          await sleep(250);
        } else {
          log(`⚠ [${i + 1}/${shps.length}] ${shp}: No se detectó la descarga del PDF en 20s.`, 'warn');
        }
      }

      // Nota: no limpiamos Buscar... a vacío para evitar que SCALD recargue los 236,000 registros y se trabe
      if (ctvReady && ctvSent > 0 && !stopFlag) {
        await focusCtvWindow();
      }
      updateStatsBar(
        `PDFs: ${ok}/${shps.length}`,
        ctvReady ? `VPI: ${ctvSent} enviado(s)` : (stopFlag ? 'Detenido' : 'Completado'),
        ok === shps.length && !stopFlag ? 'ok' : 'warn'
      );
      log(
        ctvReady
          ? `🏁 Terminado: ${ok}/${shps.length} en Descargas | ${ctvSent} enviados a VPI.`
          : `🏁 Descarga terminada: ${ok}/${shps.length} PDF(s).`,
        ok === shps.length ? 'ok' : 'warn'
      );
    } catch (err) {
      log(`❌ Error descargando PDFs: ${err.message}`, 'err');
    } finally {
      if (pendingUploadPromise) {
        try { await pendingUploadPromise; } catch {}
      }
      if (ok > 0 && interceptedCount < ok) {
        await waitUntil(() => interceptedCount >= ok, 18000, 200);
      }
      await sleep(400);
      activePdfShp = null;
      pageWin.open = origWindowOpen;
      pageWin.HTMLAnchorElement.prototype.click = origAnchorClick;
      stopTimer();
      setBusy(false);
    }
  }

  $downloadPdfs.addEventListener('click', () => runDownloadPdfs(false));
  $sendCtv.addEventListener('click', () => runDownloadPdfs(true));
})();
