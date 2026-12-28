/*!
 * Hub Evolución — Módulo enchufable para Luis Gabriel Rizzo (luisrizzo.com.ar)
 * 100% cliente (sin tocar astro.config.mjs ni el build estático de Cloudflare Pages).
 * Incluye:
 *   1. Dropzone Inteligente global + Paleta de Comandos (Ctrl + K)
 *   2. Generador de Pedido al Cliente (Email formal + WhatsApp)
 *   3. Fábrica de Asientos (Recetas guardables por banco/cliente + rango de fechas)
 *      + Cruce rápido Gastos/Tarjeta vs. Mis Comprobantes (IVA potencial perdido)
 *   4. Legajo Vivo ("Mini-Caseware"): Sumas y Saldos, Comercial vs. Sin Fines de Lucro,
 *      asientos de ajuste activables en vivo, IndexedDB/localStorage, Export .xlsx con fórmulas y PDF
 *   5. Copiloto Auditor local (métricas anonimizadas + botón para consultar a /api/chat si está activo)
 *
 * Para desactivarlo en cualquier momento: borrá la línea <script src="/js/hub-evolucion.js" defer></script>
 */
(function () {
  'use strict';

  if (window.__HUB_EVOLUCION_CARGADO__) return;
  window.__HUB_EVOLUCION_CARGADO__ = true;

  // =========================================================================
  // UTILIDADES SEGURAS
  // =========================================================================
  const escH = (s) =>
    String(s ?? '').replace(/[&<>"']/g, (c) => ({
      '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
    }[c]));

  const normTxt = (s) =>
    String(s ?? '')
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .trim();

  const fmtARS = (n) =>
    new Intl.NumberFormat('es-AR', {
      style: 'currency',
      currency: 'ARS',
      minimumFractionDigits: 2,
      maximumFractionDigits: 2
    }).format(Number(n) || 0);

  const fmtNum = (n) =>
    new Intl.NumberFormat('es-AR', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2
    }).format(Number(n) || 0);

  const parseNum = (v) => {
    if (typeof v === 'number') return isNaN(v) ? 0 : v;
    if (v == null || v === '') return 0;
    let s = String(v).trim().replace(/[^0-9.,-]/g, '');
    if (!s) return 0;
    if (s.includes(',') && s.includes('.')) {
      if (s.lastIndexOf(',') > s.lastIndexOf('.')) {
        s = s.replace(/\./g, '').replace(',', '.');
      } else {
        s = s.replace(/,/g, '');
      }
    } else if (s.includes(',')) {
      s = s.replace(',', '.');
    }
    const n = parseFloat(s);
    return isNaN(n) ? 0 : n;
  };

  const parseFechaLocal = (v) => {
    if (!v) return null;
    if (v instanceof Date && !isNaN(v.getTime())) {
      return new Date(v.getFullYear(), v.getMonth(), v.getDate());
    }
    if (typeof v === 'number' && v > 20000 && v < 60000) {
      const utc = new Date(Math.round((v - 25569) * 86400 * 1000));
      return new Date(utc.getUTCFullYear(), utc.getUTCMonth(), utc.getUTCDate());
    }
    const str = String(v).trim();
    const iso = str.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (iso) return new Date(+iso[1], +iso[2] - 1, +iso[3]);
    const ar = str.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})/);
    if (ar) {
      const y = ar[3].length === 2 ? 2000 + +ar[3] : +ar[3];
      return new Date(y, +ar[2] - 1, +ar[1]);
    }
    const d = new Date(str);
    return isNaN(d.getTime()) ? null : new Date(d.getFullYear(), d.getMonth(), d.getDate());
  };

  const isoFecha = (d) => {
    if (!d) return '';
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  };

  const fechaAR = (d) => {
    if (!d) return '-';
    return `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`;
  };

  const rnd2 = (n) => Math.round((Number(n) || 0) * 100) / 100;

  const toast = (msg, tipo = 'ok') => {
    let cont = document.getElementById('hubx-toast-wrap');
    if (!cont) {
      cont = document.createElement('div');
      cont.id = 'hubx-toast-wrap';
      cont.className = 'hubx-no-print';
      document.body.appendChild(cont);
    }
    const el = document.createElement('div');
    el.className = `hubx-toast hubx-toast-${tipo}`;
    el.textContent = msg;
    cont.appendChild(el);
    setTimeout(() => { el.classList.add('out'); setTimeout(() => el.remove(), 300); }, 2800);
  };

  const copiarTexto = async (texto, okMsg = 'Copiado al portapapeles') => {
    try {
      if (navigator.clipboard && window.isSecureContext) {
        await navigator.clipboard.writeText(texto);
      } else {
        const ta = document.createElement('textarea');
        ta.value = texto;
        ta.style.cssText = 'position:fixed;opacity:0;pointer-events:none;';
        document.body.appendChild(ta);
        ta.select();
        document.execCommand('copy');
        ta.remove();
      }
      toast(okMsg, 'ok');
    } catch (_) {
      toast('No se pudo copiar automáticamente', 'warn');
    }
  };

  const leerArchivoTabla = (file) =>
    new Promise((resolve, reject) => {
      if (typeof XLSX === 'undefined') {
        reject(new Error('La librería Excel (XLSX) todavía no terminó de cargar. Esperá un segundo y reintentá.'));
        return;
      }
      const reader = new FileReader();
      reader.onerror = () => reject(new Error('No se pudo leer el archivo.'));
      reader.onload = (e) => {
        try {
          const wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array' });
          const sheetName = wb.SheetNames[0];
          const filas = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: '' });
          let headerRowIdx = 0;
          for (let r = 0; r < Math.min(15, filas.length); r++) {
            const noVacias = (filas[r] || []).filter((c) => String(c).trim() !== '');
            if (noVacias.length >= 2) { headerRowIdx = r; break; }
          }
          const headers = (filas[headerRowIdx] || []).map((h, i) => String(h || `Columna ${i + 1}`).trim());
          const rows = filas.slice(headerRowIdx + 1).filter((r) => (r || []).some((c) => String(c).trim() !== ''));
          resolve({ fileName: file.name, sheetName, headerRowIdx, headers, rows });
        } catch (err) {
          reject(err);
        }
      };
      reader.readAsArrayBuffer(file);
    });

  // Lectura segura de variables globales del script principal de index.astro
  const leerForenseActual = () => {
    try {
      if (typeof ultimoInformeForense !== 'undefined' && ultimoInformeForense) {
        const u = ultimoInformeForense;
        return {
          registros: Number(u.registros || 0),
          sumaTotal: Number(u.sumaTotal || 0),
          score: Number(u.score || 0),
          scoreLabel: u.scoreLabel || '-',
          mad: Number(u.mad || 0),
          madLabel: u.madLabel || '-',
          cantRedondos: Number(u.cantRedondos || 0),
          cantFinde: Number(u.cantFinde || 0),
          cantOutliers: Number(u.cantOutliers || 0),
          cantDuplicados: Number(u.cantDuplicados || 0)
        };
      }
    } catch (_) {}
    const resEl = document.getElementById('forense-resultados');
    if (resEl && resEl.style.display !== 'none') {
      const regTxt = document.getElementById('forense-total-reg')?.innerText || '';
      const regs = parseInt(regTxt.replace(/\D/g, ''), 10) || 0;
      if (regs > 0) {
        const suma = parseNum(document.getElementById('forense-suma-total')?.innerText || '0');
        const score = parseInt((document.getElementById('forense-riesgo-score')?.innerText || '0').replace(/\D/g, ''), 10) || 0;
        const mad = parseNum(document.getElementById('forense-mad')?.innerText || '0');
        return {
          registros: regs,
          sumaTotal: suma,
          score,
          scoreLabel: document.getElementById('forense-riesgo-label')?.innerText?.trim() || '-',
          mad,
          madLabel: document.getElementById('forense-mad-label')?.innerText?.trim() || '-',
          cantRedondos: 0,
          cantFinde: 0,
          cantOutliers: 0,
          cantDuplicados: 0
        };
      }
    }
    return null;
  };

  const leerConcilActual = () => {
    try {
      if (typeof ultimaConciliacion !== 'undefined' && ultimaConciliacion) return ultimaConciliacion;
    } catch (_) {}
    const resEl = document.getElementById('concil-resultados');
    if (resEl && resEl.style.display !== 'none') {
      const leerFilasTabla = (id) => Array.from(document.querySelectorAll(`#${id} tr`)).map((tr) => {
        const tds = tr.querySelectorAll('td');
        return tds.length >= 2 ? { detalle: tds[0].innerText.trim(), importe: parseNum(tds[1].innerText) } : null;
      }).filter(Boolean);
      const sb = leerFilasTabla('tabla-solo-banco');
      const sm = leerFilasTabla('tabla-solo-mayor');
      const okN = parseInt((document.getElementById('concil-ok')?.innerText || '0').replace(/\D/g, ''), 10) || 0;
      if (okN || sb.length || sm.length) {
        return { conciliados: new Array(okN).fill({}), soloBanco: sb, soloMayor: sm, asientoAjuste: [] };
      }
    }
    return null;
  };

  const leerBancoRawActual = () => {
    try {
      if (typeof datosConcilRaw !== 'undefined' && datosConcilRaw && datosConcilRaw.banco) return datosConcilRaw.banco;
    } catch (_) {}
    return null;
  };

  // =========================================================================
  // ESTILOS CSS (respecta variables de tema claro, oscuro y modo auditor)
  // =========================================================================
  function inyectarEstilos() {
    if (document.getElementById('hubx-styles')) return;
    const style = document.createElement('style');
    style.id = 'hubx-styles';
    style.textContent = `
      .hubx-card {
        background: var(--superficie);
        border: 1px solid var(--borde);
        border-radius: 12px;
        padding: 20px;
        margin-bottom: 20px;
        box-shadow: 0 4px 14px rgba(15, 23, 42, 0.04);
      }
      .hubx-card h3 {
        color: var(--azul-corporativo);
        font-size: 1.08rem;
        margin: 0 0 10px;
        display: flex;
        align-items: center;
        gap: 8px;
        flex-wrap: wrap;
      }
      .hubx-dropzone {
        border: 2px dashed var(--celeste-acento);
        background: linear-gradient(135deg, rgba(8,145,178,0.06), rgba(139,92,246,0.05));
        border-radius: 14px;
        padding: 22px 20px;
        margin-bottom: 24px;
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 18px;
        flex-wrap: wrap;
        cursor: pointer;
        transition: all 0.2s ease;
      }
      .hubx-dropzone:hover, .hubx-dropzone.dragover {
        border-color: var(--azul-claro);
        background: linear-gradient(135deg, rgba(8,145,178,0.13), rgba(139,92,246,0.10));
        transform: translateY(-1px);
      }
      .hubx-dz-left { display: flex; align-items: center; gap: 14px; min-width: 220px; flex: 1; }
      .hubx-dz-icon {
        width: 48px; height: 48px; border-radius: 12px; flex-shrink: 0;
        background: linear-gradient(135deg, var(--azul-claro), var(--violeta));
        color: #fff; display: flex; align-items: center; justify-content: center; font-size: 1.35rem;
      }
      .hubx-dz-left strong { display: block; color: var(--azul-corporativo); font-size: 1rem; font-family: var(--fuente-titulos); }
      .hubx-dz-left small { display: block; color: var(--texto-suave); font-size: 0.84rem; }
      .hubx-dz-actions { display: flex; gap: 8px; flex-wrap: wrap; align-items: center; }

      .hubx-btn {
        border: none; border-radius: 8px; padding: 9px 14px; font-weight: 600; font-size: 0.86rem;
        cursor: pointer; display: inline-flex; align-items: center; gap: 7px; font-family: inherit;
        transition: transform 0.15s, opacity 0.15s, box-shadow 0.15s;
      }
      .hubx-btn:hover { transform: translateY(-1px); box-shadow: 0 5px 12px rgba(15,23,42,0.14); }
      .hubx-btn-pri { background: linear-gradient(135deg, var(--azul-claro), #0e7490); color: #fff; }
      .hubx-btn-ok { background: linear-gradient(135deg, #10b981, #059669); color: #fff; }
      .hubx-btn-wa { background: linear-gradient(135deg, #22c55e, #15803d); color: #fff; }
      .hubx-btn-vio { background: linear-gradient(135deg, #8b5cf6, #6d28d9); color: #fff; }
      .hubx-btn-warn { background: linear-gradient(135deg, #f59e0b, #d97706); color: #fff; }
      .hubx-btn-dark { background: #0F172A; color: #fff; }
      .hubx-btn-sec {
        background: transparent; color: var(--texto-principal); border: 1px solid var(--borde);
      }
      .hubx-btn-sec:hover { border-color: var(--celeste-acento); color: var(--azul-claro); box-shadow: none; }
      .hubx-btn-danger { background: rgba(239,68,68,0.12); color: #ef4444; border: 1px solid rgba(239,68,68,0.28); padding: 5px 9px; }
      .hubx-btn-sm { padding: 6px 10px; font-size: 0.8rem; }

      .hubx-kbd-btn {
        background: var(--gris-fondo); border: 1px solid var(--borde); color: var(--texto-suave);
        padding: 4px 10px; border-radius: 8px; font-size: 0.78rem; font-weight: 600;
        cursor: pointer; display: inline-flex; align-items: center; gap: 6px; font-family: inherit;
      }
      .hubx-kbd-btn:hover { border-color: var(--celeste-acento); color: var(--azul-claro); }
      .hubx-kbd {
        font-family: ui-monospace, monospace; font-size: 0.72rem; padding: 1px 5px;
        border: 1px solid var(--borde); border-radius: 4px; background: var(--superficie);
      }

      .hubx-badge {
        display: inline-flex; align-items: center; gap: 4px; font-size: 0.72rem; font-weight: 700;
        padding: 2px 8px; border-radius: 999px; background: rgba(6,182,212,0.14); color: var(--azul-claro);
      }
      .hubx-badge-ok { background: rgba(16,185,129,0.14); color: #10b981; }
      .hubx-badge-warn { background: rgba(245,158,11,0.16); color: #d97706; }
      .hubx-badge-err { background: rgba(239,68,68,0.14); color: #ef4444; }
      .hubx-badge-vio { background: rgba(139,92,246,0.14); color: #8b5cf6; }

      .hubx-subtabs { display: flex; gap: 8px; flex-wrap: wrap; border-bottom: 1px solid var(--borde); padding-bottom: 10px; margin-bottom: 16px; }
      .hubx-subtab {
        background: var(--gris-fondo); color: var(--texto-principal); border: 1px solid var(--borde);
        padding: 7px 14px; border-radius: 8px; font-size: 0.85rem; font-weight: 600; cursor: pointer;
        font-family: inherit;
      }
      .hubx-subtab.active { background: var(--azul-claro); color: #fff; border-color: var(--azul-claro); }

      .hubx-grid-2 { display: grid; grid-template-columns: 1fr 1fr; gap: 14px; }
      .hubx-grid-3 { display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 12px; }
      .hubx-field { display: flex; flex-direction: column; gap: 4px; }
      .hubx-field label { font-size: 0.8rem; font-weight: 600; color: var(--azul-corporativo); }
      .hubx-field input, .hubx-field select, .hubx-field textarea {
        padding: 8px 10px; border: 1px solid var(--borde); border-radius: 8px; font-size: 0.88rem;
        background: var(--superficie); color: var(--texto-principal); font-family: inherit; outline: none;
      }
      .hubx-field input:focus, .hubx-field select:focus, .hubx-field textarea:focus {
        border-color: var(--celeste-acento); box-shadow: 0 0 0 3px rgba(6,182,212,0.15);
      }

      .hubx-table-wrap { overflow-x: auto; max-height: 360px; overflow-y: auto; border: 1px solid var(--borde); border-radius: 8px; }
      .hubx-table { width: 100%; border-collapse: collapse; font-size: 0.84rem; }
      .hubx-table thead th {
        position: sticky; top: 0; background: var(--gris-fondo); color: var(--azul-corporativo);
        text-align: left; padding: 8px 10px; border-bottom: 2px solid var(--borde); z-index: 1; white-space: nowrap;
      }
      .hubx-table td { padding: 7px 10px; border-bottom: 1px solid var(--borde); vertical-align: middle; }
      .hubx-table td.num, .hubx-table th.num { text-align: right; white-space: nowrap; font-variant-numeric: tabular-nums; }
      .hubx-table tr.diff-nonzero { background: rgba(245,158,11,0.08); }
      .hubx-table tfoot td { font-weight: 700; background: var(--gris-fondo); border-top: 2px solid var(--borde); }

      .hubx-bar-row { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; margin-top: 12px; }
      .hubx-chip-rule {
        display: grid; grid-template-columns: 1.2fr 1.5fr auto; gap: 8px; align-items: center;
        padding: 8px; background: var(--gris-fondo); border: 1px solid var(--borde); border-radius: 8px; margin-bottom: 8px;
      }
      .hubx-adj-item {
        background: var(--gris-fondo); border: 1px solid var(--borde); border-left: 4px solid var(--azul-claro);
        border-radius: 8px; padding: 10px 12px; margin-bottom: 10px;
      }
      .hubx-adj-item.off { opacity: 0.52; border-left-color: #94a3b8; }

      .hubx-modal-bg {
        position: fixed; inset: 0; background: rgba(15,23,42,0.6); backdrop-filter: blur(3px);
        z-index: 3000; display: flex; align-items: center; justify-content: center; padding: 16px;
      }
      .hubx-modal-bg.oculto { display: none; }
      .hubx-modal {
        background: var(--superficie); border: 1px solid var(--borde); border-radius: 14px;
        width: 100%; max-width: 680px; max-height: 88vh; overflow-y: auto;
        box-shadow: 0 24px 60px rgba(0,0,0,0.35); color: var(--texto-principal);
      }
      .hubx-modal-head {
        display: flex; justify-content: space-between; align-items: center;
        padding: 16px 20px; border-bottom: 1px solid var(--borde);
        position: sticky; top: 0; background: var(--superficie); z-index: 2;
      }
      .hubx-modal-head h3 { margin: 0; font-size: 1.08rem; color: var(--azul-corporativo); display: flex; align-items: center; gap: 8px; }
      .hubx-modal-body { padding: 18px 20px; }
      .hubx-close {
        background: transparent; border: none; color: var(--texto-suave); font-size: 1.2rem; cursor: pointer; padding: 4px 8px;
      }

      .hubx-cmd-item {
        width: 100%; text-align: left; background: transparent; border: none; padding: 10px 12px;
        border-radius: 8px; color: var(--texto-principal); cursor: pointer;
        display: flex; align-items: center; justify-content: space-between; gap: 10px; font-family: inherit;
        font-size: 0.9rem;
      }
      .hubx-cmd-item:hover, .hubx-cmd-item:focus { background: var(--gris-fondo); color: var(--azul-claro); outline: none; }
      .hubx-cmd-item i { width: 20px; text-align: center; color: var(--azul-claro); }

      #hubx-global-drop {
        position: fixed; inset: 0; z-index: 3500; background: rgba(8,145,178,0.88);
        color: #fff; display: none; align-items: center; justify-content: center; flex-direction: column;
        gap: 12px; pointer-events: none; text-align: center; padding: 24px;
      }
      #hubx-global-drop.show { display: flex; }

      #hubx-toast-wrap { position: fixed; top: 18px; right: 18px; z-index: 4000; display: flex; flex-direction: column; gap: 8px; }
      .hubx-toast {
        background: #0F172A; color: #fff; padding: 10px 16px; border-radius: 10px; font-size: 0.86rem;
        border-left: 4px solid var(--celeste-acento); box-shadow: 0 10px 25px rgba(0,0,0,0.25);
        transition: opacity 0.25s, transform 0.25s;
      }
      .hubx-toast-ok { border-left-color: #10b981; }
      .hubx-toast-warn { border-left-color: #f59e0b; }
      .hubx-toast-err { border-left-color: #ef4444; }
      .hubx-toast.out { opacity: 0; transform: translateX(20px); }

      .hubx-print-head { display: none; }
      body.auditor-mode .hubx-card, body.auditor-mode .hubx-modal, body.auditor-mode .hubx-table td, body.auditor-mode .hubx-table th,
      body.auditor-mode .hubx-field input, body.auditor-mode .hubx-field select, body.auditor-mode .hubx-field textarea {
        background: #000 !important; color: #22c55e !important; border-color: rgba(34,197,94,0.45) !important;
        font-family: 'Courier New', monospace !important;
      }
      @media (max-width: 780px) {
        .hubx-grid-2 { grid-template-columns: 1fr; }
        .hubx-chip-rule { grid-template-columns: 1fr; }
      }
      @media print {
        .sidebar, .ticker-bar, .chat-container, .sidebar-overlay, #sello-auditoria, .hubx-no-print,
        button, .hubx-subtabs, input[type="file"] { display: none !important; }
        .main-wrapper, .content-area { padding: 0 !important; margin: 0 !important; max-width: 100% !important; }
        body { background: #fff !important; color: #000 !important; }
        .hubx-print-head {
          display: block !important; border-bottom: 2px solid #0F172A; padding-bottom: 10px; margin-bottom: 16px;
        }
        .hubx-card, .panel-box, .kpi-card { box-shadow: none !important; break-inside: avoid; }
        .hubx-table-wrap { max-height: none !important; overflow: visible !important; }
      }
    `;
    document.head.appendChild(style);
  }

  // =========================================================================
  // 1. PEDIDO AL CLIENTE (Email + WhatsApp) + COPILOTO AUDITOR LOCAL
  // =========================================================================
  function construirContextoAnonimizado(origen) {
    const f = leerForenseActual();
    const c = leerConcilActual();
    const lines = [];
    const alertas = [];

    if ((origen === 'forense' || origen === 'auto') && f) {
      lines.push(`Revisión Analítica: ${f.registros} registros por un total de ${fmtARS(f.sumaTotal)}.`);
      lines.push(`Índice de Riesgo: ${f.score}/100 (${f.scoreLabel}). Conformidad Benford MAD: ${Number(f.mad).toFixed(4)} (${f.madLabel}).`);
      lines.push(`Hallazgos: ${f.cantRedondos} importes redondos (múltiplos de $1.000), ${f.cantFinde} registros en fin de semana, ${f.cantOutliers} outliers (>3σ), ${f.cantDuplicados} grupos de importes duplicados (>=3 veces).`);
      if (f.mad > 0.015) alertas.push('Desvío crítico en Ley de Benford: revisar fraccionamiento de facturas, topes de autorización y asientos manuales.');
      if (f.cantFinde > 0) alertas.push(`Hay ${f.cantFinde} movimientos con fecha de sábado/domingo: pedir respaldo y confirmar si corresponden a cierres automáticos o cargas manuales.`);
      if (f.cantDuplicados > 0) alertas.push(`Existen ${f.cantDuplicados} grupos de importes exactos repetidos (3+ veces): cotejar contra facturas para descartar doble contabilización.`);
      if (f.cantOutliers > 0) alertas.push(`Hay ${f.cantOutliers} valores extremos (>3σ): aplicar prueba sustantiva sobre el 100% de esas partidas.`);
    }

    if ((origen === 'conciliador' || origen === 'auto') && c) {
      const sb = c.soloBanco || [];
      const sm = c.soloMayor || [];
      const totB = sb.reduce((a, b) => a + b.importe, 0);
      const totM = sm.reduce((a, b) => a + b.importe, 0);
      lines.push(`Conciliación Bancaria: ${(c.conciliados || []).length} partidas conciliadas.`);
      lines.push(`Solo en Banco: ${sb.length} partidas (neto ${fmtARS(totB)}). Solo en Contabilidad: ${sm.length} partidas (neto ${fmtARS(totM)}).`);
      if (sb.length > 0) alertas.push(`Registrar/revisar ${sb.length} movimientos presentes en el extracto que faltan en el mayor (comisiones, impuestos, débitos automáticos o acreditaciones sin imputar).`);
      if (sm.length > 0) alertas.push(`Verificar antigüedad y clearing de las ${sm.length} partidas registradas solo en el mayor (cheques en tránsito, depósitos a acreditar o posibles errores de imputación).`);
    }

    if (origen === 'legajo' && legajoState.activoId) {
      const leg = obtenerLegajoActivo();
      if (leg && leg.cuentas.length) {
        const res = calcularLegajo(leg);
        lines.push(`Legajo "${leg.nombre}" (${leg.tipoEnte === 'ong' ? 'Ente sin fines de lucro' : 'Ente comercial'}): ${leg.cuentas.length} cuentas, ${leg.ajustes.filter((a) => a.activo).length} ajustes activos.`);
        lines.push(`Ecuación patrimonial ajustada: diferencia ${fmtARS(res.ecuacionDiff)}. Resultado ajustado: ${res.etiquetaResultado} de ${fmtARS(res.resultadoAjustado)}.`);
        if (Math.abs(res.ecuacionDiff) > 0.05) alertas.push('La ecuación patrimonial presenta diferencia: verificar clasificación de rubros (Activo/Pasivo/PN/Resultados) y balanceo de asientos.');
        if (res.hayDesbalanceAjuste) alertas.push('Al menos un asiento de ajuste activo no balancea (Debe != Haber).');
      }
    }

    if (!lines.length) {
      lines.push('Todavía no se ejecutó ninguna revisión ni conciliación en esta sesión.');
      alertas.push('Corré primero un Demo o subí un archivo en Revisión Analítica, Conciliador o Legajo Vivo para que el copiloto detecte los focos concretos.');
    }
    return { resumen: lines.join('\n'), alertas };
  }

  function generarTextosPedido(origen, cliente, periodo) {
    const cli = cliente ? ` ${cliente}` : '';
    const per = periodo ? ` correspondiente al período ${periodo}` : '';
    const items = [];

    if (origen === 'conciliador' || origen === 'auto') {
      const c = leerConcilActual();
      if (c) {
        const sb = c.soloBanco || [];
        const sm = c.soloMayor || [];
        if (sb.length) {
          items.push(`• Movimientos que figuran en el extracto bancario y no en la contabilidad (${sb.length} partidas — neto ${fmtARS(sb.reduce((a, b) => a + b.importe, 0))}):`);
          sb.slice(0, 12).forEach((x) => items.push(`   - ${x.detalle}: ${fmtARS(x.importe)}`));
          if (sb.length > 12) items.push(`   - (... y ${sb.length - 12} partidas más en el Excel adjunto)`);
        }
        if (sm.length) {
          items.push(`• Partidas registradas en el mayor pendientes en banco (${sm.length} partidas — neto ${fmtARS(sm.reduce((a, b) => a + b.importe, 0))}):`);
          sm.slice(0, 12).forEach((x) => items.push(`   - ${x.detalle}: ${fmtARS(x.importe)} (confirmar si siguen en tránsito o fecha de acreditación)`));
          if (sm.length > 12) items.push(`   - (... y ${sm.length - 12} partidas más en el Excel adjunto)`);
        }
      }
    }

    if (origen === 'forense' || origen === 'auto') {
      const f = leerForenseActual();
      if (f) {
        items.push(`• Revisión analítica del mayor (${f.registros} movimientos analizados — ${f.scoreLabel}):`);
        if (f.cantFinde > 0) items.push(`   - Respaldo y confirmación de ${f.cantFinde} registro(s) con fecha de fin de semana.`);
        if (f.cantDuplicados > 0) items.push(`   - Comprobantes respaldatorios para descartar duplicaciones en ${f.cantDuplicados} grupo(s) de importes repetidos.`);
        if (f.cantOutliers > 0) items.push(`   - Facturas o documentación de soporte de ${f.cantOutliers} partida(s) de monto elevado/inusual.`);
        if (f.mad > 0.015) items.push(`   - Detalle de autorizaciones y criterio de carga por desvío detectado en la distribución de importes.`);
      }
    }

    if (origen === 'tarjetas' && lastTarjetaCruce && lastTarjetaCruce.faltantes.length) {
      const fal = lastTarjetaCruce.faltantes;
      items.push(`• Comprobantes faltantes respecto al resumen de gastos / tarjeta (${fal.length} consumos sin factura recibida — IVA potencial estimado ${fmtARS(lastTarjetaCruce.ivaPerdido)}):`);
      fal.slice(0, 12).forEach((x) => items.push(`   - ${x.detalle}: ${fmtARS(x.monto)}`));
      if (fal.length > 12) items.push(`   - (... y ${fal.length - 12} consumos más en el detalle adjunto)`);
    }

    if (!items.length) {
      items.push('• (No se detectaron partidas pendientes en este módulo todavía. Corré primero una conciliación, revisión analítica o cruce de tarjeta.)');
    }

    const bloqueItems = items.join('\n');
    const asunto = `Documentación pendiente de auditoría${cli}${periodo ? ` — ${periodo}` : ''}`;

    const email = [
      `Estimados${cli ? ' ' + cliente : ''}:`,
      ``,
      `En el marco de la revisión contable y auditoría${per}, les detallamos la documentación y aclaraciones pendientes que necesitamos para avanzar con el cierre:`,
      ``,
      bloqueItems,
      ``,
      `Agradecemos si pueden enviarnos el respaldo (PDF de comprobantes, extracto o aclaración breve) respondiendo a este correo.`,
      ``,
      `Saludos cordiales,`,
      `Luis Gabriel Rizzo`,
      `Contador Público`
    ].join('\n');

    const wa = [
      `Hola${cli ? ' ' + cliente : ''}, ¿cómo están?`,
      `Les escribo por la revisión${per}. Para poder cerrar estos puntos nos faltaría confirmar o mandar respaldo de:`,
      ``,
      bloqueItems,
      ``,
      `Cualquier duda me avisan por acá. ¡Gracias!`
    ].join('\n');

    return { asunto, email, wa };
  }

  function abrirModalPedido(origen = 'auto') {
    let bg = document.getElementById('hubx-modal-pedido');
    if (!bg) {
      bg = document.createElement('div');
      bg.id = 'hubx-modal-pedido';
      bg.className = 'hubx-modal-bg hubx-no-print';
      bg.innerHTML = `
        <div class="hubx-modal">
          <div class="hubx-modal-head">
            <h3><i class="fa-solid fa-paper-plane" style="color: var(--azul-claro);"></i> Pedido al Cliente &amp; Copiloto Auditor</h3>
            <button type="button" class="hubx-close" data-close="hubx-modal-pedido">&times;</button>
          </div>
          <div class="hubx-modal-body">
            <div class="hubx-grid-2" style="margin-bottom: 12px;">
              <div class="hubx-field">
                <label>Cliente / Razón Social (opcional)</label>
                <input id="hubx-ped-cli" placeholder="Ej: Distribuidora del Norte SRL" />
              </div>
              <div class="hubx-field">
                <label>Período (opcional)</label>
                <input id="hubx-ped-per" placeholder="Ej: Septiembre 2025 – Agosto 2026" />
              </div>
            </div>
            <div class="hubx-subtabs">
              <button type="button" class="hubx-subtab active" data-pedtab="email"><i class="fa-regular fa-envelope"></i> Correo Formal</button>
              <button type="button" class="hubx-subtab" data-pedtab="wa"><i class="fa-brands fa-whatsapp"></i> WhatsApp</button>
              <button type="button" class="hubx-subtab" data-pedtab="copiloto"><i class="fa-solid fa-robot"></i> Foco de Auditoría (Local)</button>
            </div>
            <div id="hubx-ped-pane-email">
              <div class="hubx-field" style="margin-bottom: 8px;">
                <label>Asunto</label>
                <input id="hubx-ped-asunto" />
              </div>
              <div class="hubx-field">
                <label>Cuerpo del Correo</label>
                <textarea id="hubx-ped-email" rows="10"></textarea>
              </div>
              <div class="hubx-bar-row">
                <button type="button" class="hubx-btn hubx-btn-pri" id="hubx-btn-copy-email"><i class="fa-regular fa-copy"></i> Copiar correo</button>
                <a class="hubx-btn hubx-btn-sec" id="hubx-btn-mailto" href="#"><i class="fa-regular fa-envelope-open"></i> Abrir en app de correo</a>
              </div>
            </div>
            <div id="hubx-ped-pane-wa" style="display:none;">
              <div class="hubx-field">
                <label>Mensaje para WhatsApp</label>
                <textarea id="hubx-ped-wa" rows="10"></textarea>
              </div>
              <div class="hubx-bar-row">
                <button type="button" class="hubx-btn hubx-btn-ok" id="hubx-btn-copy-wa"><i class="fa-regular fa-copy"></i> Copiar mensaje</button>
                <a class="hubx-btn hubx-btn-wa" id="hubx-btn-wa-link" target="_blank" rel="noopener noreferrer" href="#"><i class="fa-brands fa-whatsapp"></i> Abrir WhatsApp</a>
              </div>
            </div>
            <div id="hubx-ped-pane-copiloto" style="display:none;">
              <div id="hubx-copiloto-box" style="background: var(--gris-fondo); border:1px solid var(--borde); border-radius:10px; padding:14px; font-size:0.88rem;"></div>
              <div class="hubx-bar-row">
                <button type="button" class="hubx-btn hubx-btn-vio" id="hubx-btn-copiloto-ia"><i class="fa-solid fa-sparkles"></i> Consultar al Chatbot IA (anonimizado)</button>
                <small style="color:var(--texto-suave);">No envía nombres, CUITs ni filas individuales: solo totales y cantidades.</small>
              </div>
            </div>
          </div>
        </div>
      `;
      document.body.appendChild(bg);
      bg.addEventListener('click', (e) => { if (e.target === bg) bg.classList.add('oculto'); });
      bg.querySelector('[data-close]').addEventListener('click', () => bg.classList.add('oculto'));

      bg.querySelectorAll('[data-pedtab]').forEach((btn) => {
        btn.addEventListener('click', () => {
          bg.querySelectorAll('[data-pedtab]').forEach((b) => b.classList.remove('active'));
          btn.classList.add('active');
          const t = btn.dataset.pedtab;
          document.getElementById('hubx-ped-pane-email').style.display = t === 'email' ? 'block' : 'none';
          document.getElementById('hubx-ped-pane-wa').style.display = t === 'wa' ? 'block' : 'none';
          document.getElementById('hubx-ped-pane-copiloto').style.display = t === 'copiloto' ? 'block' : 'none';
        });
      });

      const refreshLinks = () => {
        const asunto = document.getElementById('hubx-ped-asunto').value;
        const email = document.getElementById('hubx-ped-email').value;
        const wa = document.getElementById('hubx-ped-wa').value;
        document.getElementById('hubx-btn-mailto').href =
          `mailto:?subject=${encodeURIComponent(asunto)}&body=${encodeURIComponent(email)}`;
        document.getElementById('hubx-btn-wa-link').href =
          `https://wa.me/?text=${encodeURIComponent(wa)}`;
      };
      document.getElementById('hubx-ped-asunto').addEventListener('input', refreshLinks);
      document.getElementById('hubx-ped-email').addEventListener('input', refreshLinks);
      document.getElementById('hubx-ped-wa').addEventListener('input', refreshLinks);

      document.getElementById('hubx-btn-copy-email').addEventListener('click', () => {
        const txt = `Asunto: ${document.getElementById('hubx-ped-asunto').value}\n\n${document.getElementById('hubx-ped-email').value}`;
        copiarTexto(txt, 'Correo copiado');
      });
      document.getElementById('hubx-btn-copy-wa').addEventListener('click', () => {
        copiarTexto(document.getElementById('hubx-ped-wa').value, 'Mensaje de WhatsApp copiado');
      });
      document.getElementById('hubx-btn-copiloto-ia').addEventListener('click', () => {
        const ctx = construirContextoAnonimizado(bg.dataset.origen || 'auto');
        const prompt = `Actuá como auditor externo senior. Con estas métricas anonimizadas de un cliente, decime en 4 bullets breves dónde pondrías el foco de auditoría y qué pruebas sustantivas harías:\n\n${ctx.resumen}`;
        bg.classList.add('oculto');
        const winCh = document.getElementById('chat-window');
        const btnAb = document.getElementById('abrir-chat');
        if (winCh) winCh.classList.remove('oculto');
        if (btnAb) btnAb.style.transform = 'scale(0)';
        if (typeof window.enviarPreguntaRapida === 'function') {
          window.enviarPreguntaRapida(prompt);
        } else {
          copiarTexto(prompt, 'Resumen anonimizado copiado para pegar en el chat');
        }
      });

      const recalcular = () => {
        const cli = document.getElementById('hubx-ped-cli').value.trim();
        const per = document.getElementById('hubx-ped-per').value.trim();
        const { asunto, email, wa } = generarTextosPedido(bg.dataset.origen || 'auto', cli, per);
        document.getElementById('hubx-ped-asunto').value = asunto;
        document.getElementById('hubx-ped-email').value = email;
        document.getElementById('hubx-ped-wa').value = wa;
        refreshLinks();
      };
      document.getElementById('hubx-ped-cli').addEventListener('input', recalcular);
      document.getElementById('hubx-ped-per').addEventListener('input', recalcular);
      bg._recalcular = recalcular;
    }

    bg.dataset.origen = origen;
    bg._recalcular();

    const ctx = construirContextoAnonimizado(origen);
    const box = document.getElementById('hubx-copiloto-box');
    box.innerHTML = `
      <div style="white-space:pre-line;margin-bottom:10px;color:var(--azul-corporativo);font-weight:600;">${escH(ctx.resumen)}</div>
      <div style="font-weight:700;margin-bottom:6px;color:var(--azul-claro);">Focos sugeridos:</div>
      <ul style="margin:0;padding-left:18px;display:flex;flex-direction:column;gap:6px;">
        ${ctx.alertas.map((a) => `<li>${escH(a)}</li>`).join('')}
      </ul>
    `;

    bg.classList.remove('oculto');
  }

  function inyectarBotonesPedidoEnTabs() {
    const fRes = document.getElementById('forense-resultados');
    if (fRes && !document.getElementById('hubx-bar-forense')) {
      const bar = document.createElement('div');
      bar.id = 'hubx-bar-forense';
      bar.className = 'hubx-card hubx-no-print';
      bar.style.marginTop = '18px';
      bar.innerHTML = `
        <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;">
          <div>
            <strong style="color:var(--azul-corporativo);"><i class="fa-solid fa-paper-plane" style="color:var(--azul-claro);"></i> Siguiente paso de auditoría</strong>
            <div style="font-size:0.84rem;color:var(--texto-suave);">Armá el pedido formal o WhatsApp con estos hallazgos exactos y sugerencia de foco.</div>
          </div>
          <div class="hubx-dz-actions">
            <button type="button" class="hubx-btn hubx-btn-pri" id="hubx-f-ped-btn"><i class="fa-regular fa-envelope"></i> Redactar Pedido al Cliente</button>
            <button type="button" class="hubx-btn hubx-btn-vio" id="hubx-f-cop-btn"><i class="fa-solid fa-robot"></i> Ver Foco Auditor</button>
          </div>
        </div>
      `;
      fRes.appendChild(bar);
      bar.querySelector('#hubx-f-ped-btn').addEventListener('click', () => abrirModalPedido('forense'));
      bar.querySelector('#hubx-f-cop-btn').addEventListener('click', () => {
        abrirModalPedido('forense');
        document.querySelector('#hubx-modal-pedido [data-pedtab="copiloto"]')?.click();
      });
    }

    const cRes = document.getElementById('concil-resultados');
    if (cRes && !document.getElementById('hubx-bar-concil')) {
      const bar = document.createElement('div');
      bar.id = 'hubx-bar-concil';
      bar.className = 'hubx-card hubx-no-print';
      bar.style.marginTop = '18px';
      bar.innerHTML = `
        <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;">
          <div>
            <strong style="color:var(--azul-corporativo);"><i class="fa-solid fa-bolt" style="color:var(--dorado);"></i> Acciones con esta conciliación</strong>
            <div style="font-size:0.84rem;color:var(--texto-suave);">Enviá el asiento de ajuste al Legajo Vivo o redactá el pedido de aclaraciones al cliente.</div>
          </div>
          <div class="hubx-dz-actions">
            <button type="button" class="hubx-btn hubx-btn-ok" id="hubx-c-to-legajo"><i class="fa-solid fa-folder-plus"></i> Mandar Ajuste al Legajo</button>
            <button type="button" class="hubx-btn hubx-btn-pri" id="hubx-c-ped-btn"><i class="fa-brands fa-whatsapp"></i> Pedido al Cliente (Email/WA)</button>
          </div>
        </div>
      `;
      cRes.appendChild(bar);
      bar.querySelector('#hubx-c-ped-btn').addEventListener('click', () => abrirModalPedido('conciliador'));
      bar.querySelector('#hubx-c-to-legajo').addEventListener('click', () => {
        const c = leerConcilActual();
        if (!c || !(c.asientoAjuste || []).length) {
          toast('No hay asiento de ajuste para enviar.', 'warn');
          return;
        }
        agregarAjusteDesdeLineas(
          `Ajuste Conciliación Bancaria (${fechaAR(new Date())})`,
          c.asientoAjuste.map((r) => ({ cuenta: r.cuenta.split(' (')[0], debe: rnd2(r.debe), haber: rnd2(r.haber) }))
        );
        if (typeof window.cambiarTab === 'function') window.cambiarTab('legajo');
      });
    }
  }

  // =========================================================================
  // 2. DROPZONE INTELIGENTE GLOBAL + PALETA CTRL+K
  // =========================================================================
  function clasificarPlanilla(headers) {
    const hs = headers.map(normTxt);
    const join = hs.join(' | ');
    const tiene = (re) => re.test(join);

    if (tiene(/punto de venta|pto\.?\s*vta|nro\.?\s*desde|codigo de autorizacion|\bcae\b|doc\.?\s*emisor|doc\.?\s*receptor|imp\.?\s*neto gravado/)) {
      return {
        tipo: 'arca',
        titulo: 'Mis Comprobantes (ARCA)',
        color: '#8b5cf6',
        desc: 'Se detectaron columnas fiscales de AFIP/ARCA (comprobante, CAE, netos/IVA).'
      };
    }
    if (tiene(/sumas|saldos|deudor|acreedor|rubro|tipo de cuenta|patrimonio/) && tiene(/cuenta|descripcion|codigo/)) {
      return {
        tipo: 'sumasysaldos',
        titulo: 'Balance de Sumas y Saldos',
        color: '#10b981',
        desc: 'Ideal para abrir directamente en el Legajo Vivo ("Mini-Caseware").'
      };
    }
    if (tiene(/debito/) && tiene(/credito/) || tiene(/fecha valor|sucursal|saldo/) && tiene(/movimiento|concepto|referencia/)) {
      return {
        tipo: 'banco',
        titulo: 'Extracto Bancario',
        color: '#0891B2',
        desc: 'Podés pre-cargarlo en el Conciliador Bancario o aplicarle una receta en la Fábrica de Asientos.'
      };
    }
    if (tiene(/asiento|leyenda|debe|haber|mayor|comprobante/) && tiene(/importe|monto|debe|haber/)) {
      return {
        tipo: 'mayor',
        titulo: 'Mayor Contable / Diario',
        color: '#f59e0b',
        desc: 'Podés auditar anomalías (Benford, duplicados, findes) o usarlo como Mayor en el Conciliador.'
      };
    }
    return {
      tipo: 'otro',
      titulo: 'Planilla Excel / CSV',
      color: '#64748B',
      desc: 'No se identificó un formato único automáticamente; elegí a qué módulo enviarla.'
    };
  }

  function pasarArchivoAInput(inputId, handlerName, file) {
    const inp = document.getElementById(inputId);
    if (inp) {
      try {
        const dt = new DataTransfer();
        dt.items.add(file);
        inp.files = dt.files;
      } catch (_) {}
    }
    const fn = window[handlerName];
    if (typeof fn === 'function') {
      fn({ target: { files: [file], value: '' } });
    }
  }

  function resumenRapidoARCA(parsed) {
    const hs = parsed.headers.map(normTxt);
    const findCol = (re) => hs.findIndex((h) => re.test(h));
    const idxTipo = findCol(/tipo/);
    const idxPto = findCol(/pto|punto de venta/);
    const idxNro = findCol(/numero desde|nro\.?\s*desde|numero$/);
    const idxCuit = findCol(/doc\.?\s*emisor|cuit|doc\.?\s*receptor|nro\.?\s*doc/);
    const idxNeto = findCol(/neto gravado/);
    const idxIva = findCol(/\biva\b|total iva/);
    const idxTot = findCol(/imp\.?\s*total|\btotal\b/);

    let neto = 0, iva = 0, tot = 0, dupCount = 0;
    const seen = new Set();
    parsed.rows.forEach((r) => {
      const tipoTxt = idxTipo >= 0 ? normTxt(r[idxTipo]) : '';
      const mult = /nota de credito|\bnc\b/.test(tipoTxt) ? -1 : 1;
      neto += (idxNeto >= 0 ? parseNum(r[idxNeto]) : 0) * mult;
      iva += (idxIva >= 0 ? parseNum(r[idxIva]) : 0) * mult;
      tot += (idxTot >= 0 ? parseNum(r[idxTot]) : 0) * mult;
      if (idxCuit >= 0 && idxNro >= 0) {
        const key = `${r[idxCuit]}|${idxPto >= 0 ? r[idxPto] : ''}|${r[idxNro]}|${tipoTxt}`;
        if (seen.has(key)) dupCount++; else seen.add(key);
      }
    });
    return { cant: parsed.rows.length, neto, iva, tot, dupCount };
  }

  async function manejarArchivoDrop(file) {
    if (!file) return;
    const ext = file.name.toLowerCase();
    if (/^image\//.test(file.type) || /\.(png|jpg|jpeg|webp)$/.test(ext)) {
      if (typeof window.cambiarTab === 'function') window.cambiarTab('escaner');
      pasarArchivoAInput('inputFactura', 'escanearFactura', file);
      toast('Imagen enviada al Escáner IA', 'ok');
      return;
    }
    if (!/\.(xlsx|xls|csv)$/.test(ext)) {
      toast('Formato no soportado. Soltá .xlsx, .xls, .csv o imagen de factura.', 'warn');
      return;
    }

    let parsed;
    try {
      parsed = await leerArchivoTabla(file);
    } catch (err) {
      toast(err.message || 'No se pudo leer el archivo', 'err');
      return;
    }

    const clas = clasificarPlanilla(parsed.headers);
    let bg = document.getElementById('hubx-modal-drop');
    if (!bg) {
      bg = document.createElement('div');
      bg.id = 'hubx-modal-drop';
      bg.className = 'hubx-modal-bg hubx-no-print';
      bg.addEventListener('click', (e) => { if (e.target === bg) bg.classList.add('oculto'); });
      document.body.appendChild(bg);
    }

    let extraHtml = '';
    if (clas.tipo === 'arca') {
      const r = resumenRapidoARCA(parsed);
      extraHtml = `
        <div class="hubx-grid-3" style="margin:12px 0;">
          <div style="background:var(--gris-fondo);padding:10px;border-radius:8px;border:1px solid var(--borde);"><small style="color:var(--texto-suave);">Comprobantes</small><div style="font-size:1.25rem;font-weight:800;">${r.cant}</div></div>
          <div style="background:var(--gris-fondo);padding:10px;border-radius:8px;border:1px solid var(--borde);"><small style="color:var(--texto-suave);">Neto / IVA</small><div style="font-size:0.9rem;font-weight:700;">${fmtARS(r.neto)} / ${fmtARS(r.iva)}</div></div>
          <div style="background:var(--gris-fondo);padding:10px;border-radius:8px;border:1px solid var(--borde);"><small style="color:var(--texto-suave);">Total (${r.dupCount} dup.)</small><div style="font-size:1rem;font-weight:800;color:var(--azul-claro);">${fmtARS(r.tot)}</div></div>
        </div>
      `;
    }

    bg.innerHTML = `
      <div class="hubx-modal" style="max-width:560px;">
        <div class="hubx-modal-head">
          <h3><i class="fa-solid fa-wand-magic-sparkles" style="color:${clas.color};"></i> Archivo detectado automáticamente</h3>
          <button type="button" class="hubx-close" onclick="document.getElementById('hubx-modal-drop').classList.add('oculto')">&times;</button>
        </div>
        <div class="hubx-modal-body">
          <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:8px;">
            <span class="hubx-badge" style="background:${clas.color}22;color:${clas.color};">${escH(clas.titulo)}</span>
            <strong>${escH(parsed.fileName)}</strong>
            <small style="color:var(--texto-suave);">(${parsed.rows.length} filas)</small>
          </div>
          <p style="margin:0 0 10px;font-size:0.88rem;color:var(--texto-suave);">${escH(clas.desc)}</p>
          <div style="font-size:0.78rem;color:var(--texto-suave);margin-bottom:12px;">
            Columnas: ${parsed.headers.slice(0, 8).map((h) => `<code>${escH(h)}</code>`).join(', ')}${parsed.headers.length > 8 ? '…' : ''}
          </div>
          ${extraHtml}
          <div class="hubx-bar-row">
            <button type="button" class="hubx-btn hubx-btn-pri" id="hubx-go-concil-b"><i class="fa-solid fa-landmark"></i> Conciliador (Banco)</button>
            <button type="button" class="hubx-btn hubx-btn-warn" id="hubx-go-concil-m"><i class="fa-solid fa-book"></i> Conciliador (Mayor)</button>
            <button type="button" class="hubx-btn hubx-btn-vio" id="hubx-go-forense"><i class="fa-solid fa-magnifying-glass-chart"></i> Revisión Analítica</button>
            <button type="button" class="hubx-btn hubx-btn-ok" id="hubx-go-legajo"><i class="fa-solid fa-folder-open"></i> Legajo Vivo (SyS)</button>
            <button type="button" class="hubx-btn hubx-btn-dark" id="hubx-go-fabrica"><i class="fa-solid fa-gears"></i> Fábrica de Asientos</button>
            <button type="button" class="hubx-btn hubx-btn-sec" id="hubx-go-arca"><i class="fa-solid fa-credit-card"></i> Usar en IVA Tarjetas</button>
          </div>
        </div>
      </div>
    `;
    bg.classList.remove('oculto');
    const cerrar = () => bg.classList.add('oculto');

    bg.querySelector('#hubx-go-concil-b').onclick = () => {
      cerrar();
      window.cambiarTab?.('conciliador');
      const inp = document.getElementById('fileBanco');
      if (inp) {
        try { const dt = new DataTransfer(); dt.items.add(file); inp.files = dt.files; } catch (_) {}
      }
      window.cargarEncabezadosConcil?.('banco', { target: { files: [file], value: '' } });
      toast('Extracto cargado en Conciliador (Banco)', 'ok');
    };
    bg.querySelector('#hubx-go-concil-m').onclick = () => {
      cerrar();
      window.cambiarTab?.('conciliador');
      const inp = document.getElementById('fileMayor');
      if (inp) {
        try { const dt = new DataTransfer(); dt.items.add(file); inp.files = dt.files; } catch (_) {}
      }
      window.cargarEncabezadosConcil?.('mayor', { target: { files: [file], value: '' } });
      toast('Mayor cargado en Conciliador', 'ok');
    };
    bg.querySelector('#hubx-go-forense').onclick = () => {
      cerrar();
      window.cambiarTab?.('forense');
      pasarArchivoAInput('inputForense', 'procesarArchivoForense', file);
      toast('Mayor enviado a Revisión Analítica', 'ok');
    };
    bg.querySelector('#hubx-go-legajo').onclick = () => {
      cerrar();
      window.cambiarTab?.('legajo');
      cargarSumasYSaldosParsed(parsed);
    };
    bg.querySelector('#hubx-go-fabrica').onclick = () => {
      cerrar();
      window.cambiarTab?.('conciliador');
      fabricaCargarParsed(parsed);
      document.getElementById('hubx-fabrica-card')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    };
    bg.querySelector('#hubx-go-arca').onclick = () => {
      cerrar();
      window.cambiarTab?.('conciliador');
      activarSubtabFabrica('iva');
      cargarArchivoIvaTarjeta(clas.tipo === 'arca' ? 'arca' : 'gastos', parsed);
      document.getElementById('hubx-fabrica-card')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    };
  }

  function inyectarDropzoneGlobal() {
    const panel = document.getElementById('tab-panel');
    const kpi = document.getElementById('kpi-grid');
    if (panel && kpi && !document.getElementById('hubx-dropzone-panel')) {
      const dz = document.createElement('div');
      dz.id = 'hubx-dropzone-panel';
      dz.className = 'hubx-dropzone hubx-no-print';
      dz.innerHTML = `
        <input type="file" id="hubx-dz-file" accept=".xlsx,.xls,.csv,image/*" style="display:none;" />
        <div class="hubx-dz-left">
          <div class="hubx-dz-icon"><i class="fa-solid fa-cloud-arrow-up"></i></div>
          <div>
            <strong>Dropzone Inteligente — Arrastrá cualquier archivo</strong>
            <small>Extracto bancario, Mayor, Sumas y Saldos, Mis Comprobantes (ARCA) o foto de factura. Se detecta solo y corre 100% local.</small>
          </div>
        </div>
        <div class="hubx-dz-actions">
          <button type="button" class="hubx-btn hubx-btn-pri" id="hubx-dz-pick"><i class="fa-solid fa-file-arrow-up"></i> Elegir archivo</button>
          <button type="button" class="hubx-btn hubx-btn-sec" id="hubx-dz-cmd"><i class="fa-solid fa-magnifying-glass"></i> Comandos <span class="hubx-kbd">Ctrl+K</span></button>
        </div>
      `;
      panel.insertBefore(dz, kpi);

      const fileInput = dz.querySelector('#hubx-dz-file');
      dz.addEventListener('click', (e) => {
        if (e.target.closest('#hubx-dz-cmd')) return;
        fileInput.click();
      });
      dz.querySelector('#hubx-dz-cmd').addEventListener('click', (e) => {
        e.stopPropagation();
        abrirPaletaCmd();
      });
      fileInput.addEventListener('change', (e) => {
        if (e.target.files?.[0]) manejarArchivoDrop(e.target.files[0]);
        e.target.value = '';
      });
      dz.addEventListener('dragover', (e) => { e.preventDefault(); dz.classList.add('dragover'); });
      dz.addEventListener('dragleave', () => dz.classList.remove('dragover'));
      dz.addEventListener('drop', (e) => {
        e.preventDefault();
        dz.classList.remove('dragover');
        const f = e.dataTransfer?.files?.[0];
        if (f) manejarArchivoDrop(f);
      });
    }

    // Drag & drop en toda la pantalla
    if (!document.getElementById('hubx-global-drop')) {
      const ov = document.createElement('div');
      ov.id = 'hubx-global-drop';
      ov.className = 'hubx-no-print';
      ov.innerHTML = `<i class="fa-solid fa-wand-magic-sparkles" style="font-size:3rem;"></i><h2 style="margin:0;color:#fff;">Soltá tu archivo para clasificarlo</h2><p style="margin:0;">Excel, CSV o foto de factura — procesamiento 100% en tu navegador</p>`;
      document.body.appendChild(ov);

      let depth = 0;
      window.addEventListener('dragenter', (e) => {
        if (!e.dataTransfer?.types?.includes('Files')) return;
        depth++;
        ov.classList.add('show');
      });
      window.addEventListener('dragover', (e) => {
        if (e.dataTransfer?.types?.includes('Files')) e.preventDefault();
      });
      window.addEventListener('dragleave', () => {
        depth = Math.max(0, depth - 1);
        if (depth === 0) ov.classList.remove('show');
      });
      window.addEventListener('drop', (e) => {
        if (!e.dataTransfer?.files?.length) return;
        e.preventDefault();
        depth = 0;
        ov.classList.remove('show');
        if (!e.target.closest('#hubx-dropzone-panel')) {
          manejarArchivoDrop(e.dataTransfer.files[0]);
        }
      });
    }

    // Botón Ctrl+K en barra superior
    const meta = document.querySelector('.ticker-meta');
    if (meta && !document.getElementById('hubx-ticker-cmd')) {
      const b = document.createElement('button');
      b.type = 'button';
      b.id = 'hubx-ticker-cmd';
      b.className = 'hubx-kbd-btn hubx-no-print';
      b.innerHTML = `<i class="fa-solid fa-magnifying-glass"></i> <span class="hubx-kbd">Ctrl+K</span>`;
      b.onclick = abrirPaletaCmd;
      meta.insertBefore(b, meta.firstChild);
    }
  }

  function abrirPaletaCmd() {
    let bg = document.getElementById('hubx-modal-cmd');
    if (!bg) {
      bg = document.createElement('div');
      bg.id = 'hubx-modal-cmd';
      bg.className = 'hubx-modal-bg hubx-no-print';
      bg.innerHTML = `
        <div class="hubx-modal" style="max-width:520px;">
          <div style="padding:12px 16px;border-bottom:1px solid var(--borde);display:flex;align-items:center;gap:10px;">
            <i class="fa-solid fa-magnifying-glass" style="color:var(--azul-claro);"></i>
            <input id="hubx-cmd-input" placeholder="Buscá una herramienta o escribí un monto (ej: 121000)..." style="flex:1;border:none;outline:none;background:transparent;color:var(--texto-principal);font-size:0.95rem;font-family:inherit;" />
            <button type="button" class="hubx-close" onclick="document.getElementById('hubx-modal-cmd').classList.add('oculto')">&times;</button>
          </div>
          <div id="hubx-cmd-list" style="padding:8px;max-height:360px;overflow-y:auto;"></div>
        </div>
      `;
      document.body.appendChild(bg);
      bg.addEventListener('click', (e) => { if (e.target === bg) bg.classList.add('oculto'); });
      bg.querySelector('#hubx-cmd-input').addEventListener('input', renderCmdList);
    }
    bg.classList.remove('oculto');
    const inp = bg.querySelector('#hubx-cmd-input');
    inp.value = '';
    renderCmdList();
    setTimeout(() => inp.focus(), 40);
  }

  const CMD_ITEMS = [
    { icon: 'fa-gauge-high', label: 'Ir a Panel Principal', hint: 'Inicio', run: () => window.cambiarTab?.('panel') },
    { icon: 'fa-folder-open', label: 'Ir a Legajo Vivo (Mini-Caseware)', hint: 'Nuevo', run: () => window.cambiarTab?.('legajo') },
    { icon: 'fa-building-columns', label: 'Ir a Conciliador & Fábrica de Asientos', hint: 'Excel', run: () => window.cambiarTab?.('conciliador') },
    { icon: 'fa-magnifying-glass-chart', label: 'Ir a Revisión Analítica (Benford)', hint: 'Auditoría', run: () => window.cambiarTab?.('forense') },
    { icon: 'fa-arrow-trend-up', label: 'Ir a Ajuste por Inflación RT 6 / NUA', hint: 'Índices', run: () => window.cambiarTab?.('inflacion') },
    { icon: 'fa-camera-retro', label: 'Ir a Escáner IA de Comprobantes', hint: 'IA', run: () => window.cambiarTab?.('escaner') },
    { icon: 'fa-calculator', label: 'Ir a Calculadoras Fiscales y CUIT/CBU', hint: 'Fiscal', run: () => window.cambiarTab?.('calculadoras') },
    { icon: 'fa-user-tie', label: 'Ir a Perfil / CV', hint: 'Contacto', run: () => window.cambiarTab?.('cv') },
    { icon: 'fa-paper-plane', label: 'Abrir Pedido al Cliente (Email / WhatsApp)', hint: 'Acción', run: () => abrirModalPedido('auto') },
    { icon: 'fa-play', label: 'Cargar Demo: Legajo Comercial', hint: 'Demo', run: () => { window.cambiarTab?.('legajo'); cargarDemoLegajo('comercial'); } },
    { icon: 'fa-hands-holding-child', label: 'Cargar Demo: Legajo Fundación (Superávit/Déficit)', hint: 'Demo', run: () => { window.cambiarTab?.('legajo'); cargarDemoLegajo('ong'); } },
    { icon: 'fa-triangle-exclamation', label: 'Cargar Demo: Mayor con Desvíos', hint: 'Demo', run: () => { window.cambiarTab?.('forense'); window.cargarDemoForense?.('fraude'); } },
    { icon: 'fa-moon', label: 'Alternar Tema Claro / Oscuro', hint: 'UI', run: () => document.getElementById('btn-dark-mode')?.click() }
  ];

  function renderCmdList() {
    const inp = document.getElementById('hubx-cmd-input');
    const list = document.getElementById('hubx-cmd-list');
    if (!inp || !list) return;
    const q = inp.value.trim();
    const qn = normTxt(q);
    list.innerHTML = '';

    // Cálculo rápido de IVA si escriben un número
    const mNum = q.replace(/\$/g, '').trim().replace(/\./g, '').replace(',', '.').match(/^(?:iva\s+)?(\d+(?:\.\d+)?)$/);
    if (mNum) {
      const monto = parseFloat(mNum[1]);
      if (monto > 0) {
        const neto = monto / 1.21;
        const ivaD = monto - neto;
        const box = document.createElement('div');
        box.style.cssText = 'padding:10px 12px;margin:4px 4px 8px;border-radius:8px;background:rgba(8,145,178,0.1);border:1px solid rgba(8,145,178,0.3);font-size:0.84rem;';
        box.innerHTML = `
          <div style="font-weight:700;color:var(--azul-claro);margin-bottom:4px;">Cálculo rápido IVA 21% sobre ${fmtARS(monto)}</div>
          <div>Si es TOTAL → Neto: <strong>${fmtARS(neto)}</strong> | IVA: <strong>${fmtARS(ivaD)}</strong></div>
          <div>Si es NETO → IVA: <strong>${fmtARS(monto * 0.21)}</strong> | Total: <strong>${fmtARS(monto * 1.21)}</strong></div>
        `;
        list.appendChild(box);
      }
    }

    const filtrados = qn ? CMD_ITEMS.filter((it) => normTxt(it.label + ' ' + it.hint).includes(qn)) : CMD_ITEMS;
    filtrados.forEach((it) => {
      const b = document.createElement('button');
      b.type = 'button';
      b.className = 'hubx-cmd-item';
      b.innerHTML = `<span><i class="fa-solid ${it.icon}"></i> ${escH(it.label)}</span><span class="hubx-badge">${escH(it.hint)}</span>`;
      b.onclick = () => {
        document.getElementById('hubx-modal-cmd')?.classList.add('oculto');
        it.run();
      };
      list.appendChild(b);
    });
    if (!filtrados.length && !mNum) {
      list.innerHTML = `<div style="padding:14px;color:var(--texto-suave);font-size:0.86rem;">Sin resultados para "${escH(q)}".</div>`;
    }
  }

  document.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') {
      e.preventDefault();
      abrirPaletaCmd();
    } else if (e.key === 'Escape') {
      document.querySelectorAll('.hubx-modal-bg').forEach((m) => m.classList.add('oculto'));
    }
  });

  // =========================================================================
  // 3. FÁBRICA DE ASIENTOS (Recetas guardables) + IVA TARJETAS VS ARCA
  // =========================================================================
  const LS_RECETAS = 'hubx_recetas_v1';
  const RECETAS_DEFAULT = [
    {
      nombre: 'Banco Argentino Estándar (Base)',
      bancoCuenta: 'Banco Cuenta Corriente',
      reglas: [
        { patron: '25.413', cuenta: 'Impuesto Ley 25.413 (Déb/Créd)' },
        { patron: 'ley', cuenta: 'Impuesto Ley 25.413 (Déb/Créd)' },
        { patron: 'sircreb', cuenta: 'Retenciones IIBB - SIRCREB' },
        { patron: 'iibb', cuenta: 'Retenciones/Percepciones IIBB' },
        { patron: 'comis', cuenta: 'Comisiones y Gastos Bancarios' },
        { patron: 'mantenim', cuenta: 'Comisiones y Gastos Bancarios' },
        { patron: 'iva', cuenta: 'IVA Crédito Fiscal Bancario' },
        { patron: 'sellos', cuenta: 'Impuesto de Sellos' },
        { patron: 'interes', cuenta: 'Intereses Financieros' },
        { patron: 'plazo fijo', cuenta: 'Plazo Fijo / Inversiones' }
      ]
    }
  ];

  const leerRecetas = () => {
    try {
      const raw = localStorage.getItem(LS_RECETAS);
      if (raw) {
        const arr = JSON.parse(raw);
        if (Array.isArray(arr) && arr.length) return arr;
      }
    } catch (_) {}
    return JSON.parse(JSON.stringify(RECETAS_DEFAULT));
  };

  const guardarRecetas = (arr) => {
    try { localStorage.setItem(LS_RECETAS, JSON.stringify(arr)); } catch (_) {}
  };

  let fabricaDataset = null; // { fuente, movs: [{ fecha, detalle, importe }] }
  let fabricaAsiento = [];
  let tarjetaData = { gastos: null, arca: null };
  let lastTarjetaCruce = null;

  function activarSubtabFabrica(cual) {
    const card = document.getElementById('hubx-fabrica-card');
    if (!card) return;
    card.querySelectorAll('[data-ftab]').forEach((b) => b.classList.toggle('active', b.dataset.ftab === cual));
    const pRec = document.getElementById('hubx-fpane-recetas');
    const pIva = document.getElementById('hubx-fpane-iva');
    if (pRec) pRec.style.display = cual === 'recetas' ? 'block' : 'none';
    if (pIva) pIva.style.display = cual === 'iva' ? 'block' : 'none';
  }

  function fabricaCargarParsed(parsed) {
    const hs = parsed.headers.map(normTxt);
    const iFec = hs.findIndex((h) => /fecha|date/.test(h));
    const iDet = hs.findIndex((h) => /concepto|detalle|descrip|leyenda|movimiento|referencia/.test(h));
    const iDeb = hs.findIndex((h) => /debito|\bdebe\b|egreso|cargo|salida/.test(h));
    const iCred = hs.findIndex((h) => /credito|\bhaber\b|ingreso|abono|entrada/.test(h));
    const iImp = hs.findIndex((h) => /importe|monto|valor/.test(h) && !/saldo/.test(h));

    const movs = [];
    parsed.rows.forEach((r) => {
      const det = String(iDet >= 0 ? r[iDet] : r[1] || '').trim();
      if (/^saldo\s*(anterior|inicial|final|actual)/i.test(det)) return;
      let imp = 0;
      if (iDeb >= 0 && iCred >= 0) {
        imp = Math.abs(parseNum(r[iCred])) - Math.abs(parseNum(r[iDeb]));
      } else if (iImp >= 0) {
        imp = parseNum(r[iImp]);
      }
      imp = rnd2(imp);
      if (Math.abs(imp) >= 0.01) {
        movs.push({ fecha: iFec >= 0 ? parseFechaLocal(r[iFec]) : null, detalle: det || 'Movimiento', importe: imp });
      }
    });
    fabricaDataset = { fuente: parsed.fileName, movs };
    const info = document.getElementById('hubx-fab-src-info');
    if (info) info.textContent = `Cargado: ${parsed.fileName} (${movs.length} movimientos)`;
    toast(`Fábrica de Asientos lista con ${movs.length} movimientos`, 'ok');
  }

  function renderRecetasSelect() {
    const sel = document.getElementById('hubx-rec-select');
    if (!sel) return;
    const arr = leerRecetas();
    const cur = sel.value;
    sel.innerHTML = arr.map((r, i) => `<option value="${i}">${escH(r.nombre)}</option>`).join('');
    if (cur && arr[+cur]) sel.value = cur;
    renderReglasReceta();
  }

  function renderReglasReceta() {
    const sel = document.getElementById('hubx-rec-select');
    const wrap = document.getElementById('hubx-rec-reglas');
    const bancoInp = document.getElementById('hubx-rec-banco');
    if (!sel || !wrap) return;
    const arr = leerRecetas();
    const rec = arr[+sel.value || 0] || arr[0];
    if (bancoInp) bancoInp.value = rec.bancoCuenta || 'Banco Cuenta Corriente';
    wrap.innerHTML = rec.reglas.map((rg, idx) => `
      <div class="hubx-chip-rule">
        <input data-ridx="${idx}" data-rf="patron" value="${escH(rg.patron)}" placeholder="Si detalle contiene..." style="padding:6px 8px;border:1px solid var(--borde);border-radius:6px;background:var(--superficie);color:var(--texto-principal);" />
        <input data-ridx="${idx}" data-rf="cuenta" value="${escH(rg.cuenta)}" placeholder="Cuenta contable" style="padding:6px 8px;border:1px solid var(--borde);border-radius:6px;background:var(--superficie);color:var(--texto-principal);" />
        <button type="button" class="hubx-btn hubx-btn-danger hubx-btn-sm" data-rdel="${idx}"><i class="fa-solid fa-trash"></i></button>
      </div>
    `).join('');

    wrap.querySelectorAll('[data-rf]').forEach((inp) => {
      inp.addEventListener('change', () => {
        const list = leerRecetas();
        const rIdx = +sel.value || 0;
        list[rIdx].reglas[+inp.dataset.ridx][inp.dataset.rf] = inp.value;
        guardarRecetas(list);
      });
    });
    wrap.querySelectorAll('[data-rdel]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const list = leerRecetas();
        const rIdx = +sel.value || 0;
        list[rIdx].reglas.splice(+btn.dataset.rdel, 1);
        guardarRecetas(list);
        renderReglasReceta();
      });
    });
  }

  function ejecutarFabricaAsientos() {
    if (!fabricaDataset || !fabricaDataset.movs.length) {
      const c = leerConcilActual();
      if (c && (c.soloBanco || []).length) {
        fabricaDataset = {
          fuente: 'Partidas Solo en Banco (Conciliador)',
          movs: c.soloBanco.map((x) => ({ fecha: null, detalle: x.detalle, importe: x.importe }))
        };
      } else {
        toast('Cargá un extracto o primero corré el Conciliador (o su Demo).', 'warn');
        return;
      }
    }
    const sel = document.getElementById('hubx-rec-select');
    const arr = leerRecetas();
    const rec = arr[+sel.value || 0] || arr[0];
    const bancoCuenta = document.getElementById('hubx-rec-banco').value.trim() || 'Banco Cuenta Corriente';
    const dDesde = parseFechaLocal(document.getElementById('hubx-fab-desde').value);
    const dHasta = parseFechaLocal(document.getElementById('hubx-fab-hasta').value);
    const sinRegla = document.getElementById('hubx-fab-fallback').value.trim() || 'Partidas Bancarias a Imputar';

    const filtrados = fabricaDataset.movs.filter((m) => {
      if (m.fecha && dDesde && m.fecha < dDesde) return false;
      if (m.fecha && dHasta && m.fecha > dHasta) return false;
      return true;
    });

    const agrupado = new Map();
    let netoBanco = 0;
    filtrados.forEach((m) => {
      const dn = normTxt(m.detalle);
      const hit = rec.reglas.find((rg) => rg.patron.trim() && dn.includes(normTxt(rg.patron)));
      const cta = hit ? hit.cuenta.trim() : sinRegla;
      const cur = agrupado.get(cta) || 0;
      agrupado.set(cta, rnd2(cur + m.importe));
      netoBanco = rnd2(netoBanco + m.importe);
    });

    const lineas = [];
    agrupado.forEach((neto, cta) => {
      if (Math.abs(neto) < 0.01) return;
      lineas.push({
        cuenta: cta,
        debe: neto < 0 ? Math.abs(neto) : 0,
        haber: neto > 0 ? neto : 0
      });
    });
    if (Math.abs(netoBanco) >= 0.01) {
      lineas.push({
        cuenta: bancoCuenta,
        debe: netoBanco > 0 ? netoBanco : 0,
        haber: netoBanco < 0 ? Math.abs(netoBanco) : 0
      });
    }
    fabricaAsiento = lineas;

    const out = document.getElementById('hubx-fab-out');
    const totD = rnd2(lineas.reduce((a, b) => a + b.debe, 0));
    const totH = rnd2(lineas.reduce((a, b) => a + b.haber, 0));
    out.innerHTML = `
      <div style="margin:12px 0 8px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;">
        <span class="hubx-badge hubx-badge-ok">${filtrados.length} mov. procesados → ${lineas.length} líneas agrupadas</span>
        <span class="hubx-badge ${Math.abs(totD - totH) < 0.02 ? 'hubx-badge-ok' : 'hubx-badge-err'}">
          ${Math.abs(totD - totH) < 0.02 ? 'Sumas Iguales Balanceado' : 'Dif: ' + fmtARS(totD - totH)}
        </span>
      </div>
      <div class="hubx-table-wrap">
        <table class="hubx-table">
          <thead><tr><th>Cuenta Contable</th><th class="num">Debe</th><th class="num">Haber</th></tr></thead>
          <tbody>
            ${lineas.map((l) => `<tr><td>${escH(l.cuenta)}</td><td class="num" style="color:#10b981;">${l.debe ? fmtARS(l.debe) : '-'}</td><td class="num" style="color:#f43f5e;">${l.haber ? fmtARS(l.haber) : '-'}</td></tr>`).join('')}
          </tbody>
          <tfoot><tr><td>SUMAS IGUALES</td><td class="num">${fmtARS(totD)}</td><td class="num">${fmtARS(totH)}</td></tr></tfoot>
        </table>
      </div>
      <div class="hubx-bar-row">
        <button type="button" class="hubx-btn hubx-btn-pri hubx-btn-sm" id="hubx-fab-copy"><i class="fa-regular fa-copy"></i> Copiar tabular (Excel/Tango)</button>
        <button type="button" class="hubx-btn hubx-btn-dark hubx-btn-sm" id="hubx-fab-xlsx"><i class="fa-solid fa-file-excel" style="color:#10b981;"></i> Exportar .xlsx</button>
        <button type="button" class="hubx-btn hubx-btn-ok hubx-btn-sm" id="hubx-fab-legajo"><i class="fa-solid fa-folder-plus"></i> Mandar al Legajo Vivo</button>
      </div>
    `;
    out.querySelector('#hubx-fab-copy').onclick = () => {
      const tsv = ['CUENTA\tDEBE\tHABER', ...lineas.map((l) => `${l.cuenta}\t${l.debe.toFixed(2).replace('.', ',')}\t${l.haber.toFixed(2).replace('.', ',')}`)].join('\n');
      copiarTexto(tsv, 'Asiento copiado en formato tabular');
    };
    out.querySelector('#hubx-fab-xlsx').onclick = () => {
      if (typeof XLSX === 'undefined') return;
      const wb = XLSX.utils.book_new();
      const rows = [['Cuenta', 'Debe', 'Haber'], ...lineas.map((l) => [l.cuenta, l.debe, l.haber])];
      rows.push(['SUMAS IGUALES', { f: `SUM(B2:B${lineas.length + 1})` }, { f: `SUM(C2:C${lineas.length + 1})` }]);
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'Asiento_Resumen');
      XLSX.writeFile(wb, `Asiento_Receta_${isoFecha(new Date())}.xlsx`);
    };
    out.querySelector('#hubx-fab-legajo').onclick = () => {
      agregarAjusteDesdeLineas(`Receta Bancaria — ${rec.nombre}`, lineas);
      window.cambiarTab?.('legajo');
    };
  }

  function cargarArchivoIvaTarjeta(slot, parsed) {
    const hs = parsed.headers.map(normTxt);
    const iDet = hs.findIndex((h) => /comercio|concepto|detalle|descrip|emisor|denominacion|razon/.test(h));
    const iImp = hs.findIndex((h) => /imp\.?\s*total|\btotal\b|importe|monto|pesos/.test(h));
    const items = parsed.rows.map((r) => ({
      detalle: String(iDet >= 0 ? r[iDet] : r[1] || 'Item').trim(),
      monto: Math.abs(parseNum(iImp >= 0 ? r[iImp] : r[r.length - 1]))
    })).filter((x) => x.monto > 0.01);
    tarjetaData[slot] = { fileName: parsed.fileName, items };
    const el = document.getElementById(slot === 'gastos' ? 'hubx-iva-g-info' : 'hubx-iva-a-info');
    if (el) el.textContent = `${parsed.fileName} (${items.length} filas)`;
    toast(`Cargado ${parsed.fileName}`, 'ok');
  }

  function ejecutarCruceIvaTarjeta() {
    if (!tarjetaData.gastos || !tarjetaData.arca) {
      toast('Cargá ambos archivos (o usá el botón Demo).', 'warn');
      return;
    }
    const tol = parseFloat(document.getElementById('hubx-iva-tol').value) || 5;
    const alic = (parseFloat(document.getElementById('hubx-iva-alic').value) || 21) / 100;
    const disp = tarjetaData.arca.items.map((a) => ({ ...a, usado: false }));
    const matcheados = [], faltantes = [];

    tarjetaData.gastos.items.forEach((g) => {
      const m = disp.find((a) => !a.usado && Math.abs(a.monto - g.monto) <= tol);
      if (m) { m.usado = true; matcheados.push(g); }
      else faltantes.push(g);
    });

    const totFalt = rnd2(faltantes.reduce((a, b) => a + b.monto, 0));
    const ivaPerdido = rnd2((totFalt / (1 + alic)) * alic);
    lastTarjetaCruce = { matcheados, faltantes, totFalt, ivaPerdido };

    const out = document.getElementById('hubx-iva-out');
    out.innerHTML = `
      <div class="hubx-grid-3" style="margin:12px 0;">
        <div style="background:var(--gris-fondo);padding:12px;border-radius:8px;border-top:3px solid #10b981;"><small>Respaldados</small><div style="font-size:1.35rem;font-weight:800;">${matcheados.length}</div></div>
        <div style="background:var(--gris-fondo);padding:12px;border-radius:8px;border-top:3px solid #f59e0b;"><small>Sin Comprobante</small><div style="font-size:1.35rem;font-weight:800;">${faltantes.length}</div><small>${fmtARS(totFalt)}</small></div>
        <div style="background:var(--gris-fondo);padding:12px;border-radius:8px;border-top:3px solid #ef4444;"><small>IVA Crédito Fiscal en riesgo</small><div style="font-size:1.35rem;font-weight:800;color:#ef4444;">${fmtARS(ivaPerdido)}</div><small>Estimado al ${(alic * 100).toFixed(1)}%</small></div>
      </div>
      ${faltantes.length ? `
      <div class="hubx-table-wrap">
        <table class="hubx-table">
          <thead><tr><th>Consumo / Gasto sin factura encontrada</th><th class="num">Importe</th><th class="num">IVA Est.</th></tr></thead>
          <tbody>
            ${faltantes.map((x) => `<tr><td>${escH(x.detalle)}</td><td class="num">${fmtARS(x.monto)}</td><td class="num" style="color:#ef4444;">${fmtARS((x.monto / (1 + alic)) * alic)}</td></tr>`).join('')}
          </tbody>
        </table>
      </div>
      <div class="hubx-bar-row">
        <button type="button" class="hubx-btn hubx-btn-pri hubx-btn-sm" id="hubx-iva-pedir"><i class="fa-brands fa-whatsapp"></i> Pedir facturas faltantes al cliente</button>
        <button type="button" class="hubx-btn hubx-btn-dark hubx-btn-sm" id="hubx-iva-exp"><i class="fa-solid fa-file-excel" style="color:#10b981;"></i> Exportar listado (.xlsx)</button>
      </div>` : `<p style="color:#10b981;font-weight:600;">¡Todos los consumos tienen su comprobante respaldatorio!</p>`}
    `;
    const btnP = out.querySelector('#hubx-iva-pedir');
    if (btnP) btnP.onclick = () => abrirModalPedido('tarjetas');
    const btnE = out.querySelector('#hubx-iva-exp');
    if (btnE) btnE.onclick = () => {
      if (typeof XLSX === 'undefined') return;
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(faltantes.map((x) => ({
        Consumo: x.detalle, Importe: x.monto, IVA_Potencial_Estimado: rnd2((x.monto / (1 + alic)) * alic)
      }))), 'Sin_Comprobante');
      XLSX.writeFile(wb, `Auditoria_IVA_Tarjetas_${isoFecha(new Date())}.xlsx`);
    };
  }

  function inyectarFabricaEnConciliador() {
    const tab = document.getElementById('tab-conciliador');
    if (!tab || document.getElementById('hubx-fabrica-card')) return;
    const card = document.createElement('div');
    card.id = 'hubx-fabrica-card';
    card.className = 'hubx-card';
    card.style.marginTop = '24px';
    card.innerHTML = `
      <h3><i class="fa-solid fa-gears" style="color:var(--violeta);"></i> Fábrica de Asientos &amp; Auditoría de Crédito Fiscal <span class="hubx-badge hubx-badge-vio">Nuevo</span></h3>
      <div class="hubx-subtabs">
        <button type="button" class="hubx-subtab active" data-ftab="recetas"><i class="fa-solid fa-wand-magic-sparkles"></i> Recetas de Imputación (Bancos)</button>
        <button type="button" class="hubx-subtab" data-ftab="iva"><i class="fa-solid fa-credit-card"></i> IVA Tarjetas vs. Mis Comprobantes</button>
      </div>

      <div id="hubx-fpane-recetas">
        <div class="hubx-grid-3" style="margin-bottom:12px;">
          <div class="hubx-field">
            <label>Receta guardada</label>
            <select id="hubx-rec-select"></select>
          </div>
          <div class="hubx-field">
            <label>Cuenta Banco (contrapartida)</label>
            <input id="hubx-rec-banco" value="Banco Cuenta Corriente" />
          </div>
          <div class="hubx-field">
            <label>Cuenta por defecto (sin regla)</label>
            <input id="hubx-fab-fallback" value="Partidas Bancarias a Imputar" />
          </div>
          <div class="hubx-field">
            <label>Filtrar desde (opcional)</label>
            <input type="date" id="hubx-fab-desde" />
          </div>
          <div class="hubx-field">
            <label>Filtrar hasta (opcional)</label>
            <input type="date" id="hubx-fab-hasta" />
          </div>
          <div class="hubx-field">
            <label>Origen de movimientos</label>
            <div style="display:flex;gap:6px;">
              <input type="file" id="hubx-fab-file" accept=".xlsx,.xls,.csv" style="display:none;" />
              <button type="button" class="hubx-btn hubx-btn-sec hubx-btn-sm" id="hubx-fab-pick" style="flex:1;"><i class="fa-solid fa-upload"></i> Subir Excel</button>
              <button type="button" class="hubx-btn hubx-btn-sec hubx-btn-sm" id="hubx-fab-use-concil" title="Usar lo cargado en el Conciliador"><i class="fa-solid fa-link"></i> Usar Concil.</button>
            </div>
            <small id="hubx-fab-src-info" style="color:var(--texto-suave);">Usá un extracto subido o la última conciliación.</small>
          </div>
        </div>
        <div style="font-size:0.8rem;font-weight:700;color:var(--azul-corporativo);margin-bottom:6px;">Reglas de imputación (se guardan solas en tu navegador):</div>
        <div id="hubx-rec-reglas"></div>
        <div class="hubx-bar-row">
          <button type="button" class="hubx-btn hubx-btn-sec hubx-btn-sm" id="hubx-rec-addrule"><i class="fa-solid fa-plus"></i> Agregar regla</button>
          <button type="button" class="hubx-btn hubx-btn-sec hubx-btn-sm" id="hubx-rec-new"><i class="fa-solid fa-floppy-disk"></i> Nueva receta</button>
          <button type="button" class="hubx-btn hubx-btn-vio" id="hubx-fab-run"><i class="fa-solid fa-play"></i> Generar Asiento Agrupado</button>
        </div>
        <div id="hubx-fab-out"></div>
      </div>

      <div id="hubx-fpane-iva" style="display:none;">
        <p style="margin:0 0 12px;font-size:0.86rem;color:var(--texto-suave);">Subí tu resumen de gastos/tarjeta y el Excel de <em>Mis Comprobantes Recibidos</em> de ARCA para cuantificar el Crédito Fiscal de IVA potencialmente perdido.</p>
        <div class="hubx-grid-2" style="margin-bottom:12px;">
          <div style="background:var(--gris-fondo);padding:12px;border-radius:10px;border:1px solid var(--borde);">
            <input type="file" id="hubx-iva-file-g" accept=".xlsx,.xls,.csv" style="display:none;" />
            <strong style="display:block;font-size:0.85rem;margin-bottom:6px;">1. Resumen Tarjeta / Gastos</strong>
            <button type="button" class="hubx-btn hubx-btn-sec hubx-btn-sm" id="hubx-iva-btn-g"><i class="fa-solid fa-upload"></i> Subir archivo</button>
            <small id="hubx-iva-g-info" style="display:block;color:var(--texto-suave);margin-top:4px;">Sin cargar</small>
          </div>
          <div style="background:var(--gris-fondo);padding:12px;border-radius:10px;border:1px solid var(--borde);">
            <input type="file" id="hubx-iva-file-a" accept=".xlsx,.xls,.csv" style="display:none;" />
            <strong style="display:block;font-size:0.85rem;margin-bottom:6px;">2. Mis Comprobantes Recibidos (ARCA)</strong>
            <button type="button" class="hubx-btn hubx-btn-sec hubx-btn-sm" id="hubx-iva-btn-a"><i class="fa-solid fa-upload"></i> Subir archivo</button>
            <small id="hubx-iva-a-info" style="display:block;color:var(--texto-suave);margin-top:4px;">Sin cargar</small>
          </div>
        </div>
        <div class="hubx-bar-row">
          <label style="font-size:0.82rem;">Tolerancia ($): <input id="hubx-iva-tol" type="number" value="5" style="width:70px;padding:5px;border:1px solid var(--borde);border-radius:6px;background:var(--superficie);color:var(--texto-principal);" /></label>
          <label style="font-size:0.82rem;">Alícuota (%): <input id="hubx-iva-alic" type="number" value="21" step="0.5" style="width:65px;padding:5px;border:1px solid var(--borde);border-radius:6px;background:var(--superficie);color:var(--texto-principal);" /></label>
          <button type="button" class="hubx-btn hubx-btn-pri" id="hubx-iva-run"><i class="fa-solid fa-code-compare"></i> Cruzar</button>
          <button type="button" class="hubx-btn hubx-btn-ok" id="hubx-iva-demo"><i class="fa-solid fa-play"></i> Probar Demo</button>
        </div>
        <div id="hubx-iva-out"></div>
      </div>
    `;
    tab.appendChild(card);

    card.querySelectorAll('[data-ftab]').forEach((b) => b.onclick = () => activarSubtabFabrica(b.dataset.ftab));
    renderRecetasSelect();

    card.querySelector('#hubx-rec-select').addEventListener('change', renderReglasReceta);
    card.querySelector('#hubx-rec-banco').addEventListener('change', (e) => {
      const list = leerRecetas();
      list[+card.querySelector('#hubx-rec-select').value || 0].bancoCuenta = e.target.value;
      guardarRecetas(list);
    });
    card.querySelector('#hubx-rec-addrule').onclick = () => {
      const list = leerRecetas();
      list[+card.querySelector('#hubx-rec-select').value || 0].reglas.push({ patron: '', cuenta: '' });
      guardarRecetas(list);
      renderReglasReceta();
    };
    card.querySelector('#hubx-rec-new').onclick = () => {
      const nombre = prompt('Nombre de la nueva receta (ej: Banco Credicoop — Cliente X):');
      if (!nombre || !nombre.trim()) return;
      const list = leerRecetas();
      list.push({
        nombre: nombre.trim(),
        bancoCuenta: card.querySelector('#hubx-rec-banco').value.trim() || 'Banco Cuenta Corriente',
        reglas: [{ patron: 'comis', cuenta: 'Comisiones y Gastos Bancarios' }, { patron: '25.413', cuenta: 'Impuesto Ley 25.413' }]
      });
      guardarRecetas(list);
      renderRecetasSelect();
      card.querySelector('#hubx-rec-select').value = String(list.length - 1);
      renderReglasReceta();
      toast('Receta creada y guardada', 'ok');
    };
    card.querySelector('#hubx-fab-pick').onclick = () => card.querySelector('#hubx-fab-file').click();
    card.querySelector('#hubx-fab-file').onchange = async (e) => {
      const f = e.target.files?.[0];
      if (!f) return;
      try { fabricaCargarParsed(await leerArchivoTabla(f)); } catch (err) { toast(err.message, 'err'); }
      e.target.value = '';
    };
    card.querySelector('#hubx-fab-use-concil').onclick = () => {
      const bRaw = leerBancoRawActual();
      if (bRaw && Array.isArray(bRaw.headers) && Array.isArray(bRaw.rows)) {
        fabricaCargarParsed({ fileName: 'Extracto del Conciliador', headers: bRaw.headers, rows: bRaw.rows });
        return;
      } else if (Array.isArray(bRaw) && bRaw.length && Array.isArray(bRaw[0])) {
        fabricaCargarParsed({ fileName: 'Extracto del Conciliador', headers: bRaw[0].map((h, i) => String(h || `Col ${i+1}`)), rows: bRaw.slice(1) });
        return;
      }
      const c = leerConcilActual();
      if (c && c.soloBanco?.length) {
        fabricaDataset = { fuente: 'Solo en Banco (Conciliador)', movs: c.soloBanco.map((x) => ({ fecha: null, detalle: x.detalle, importe: x.importe })) };
        document.getElementById('hubx-fab-src-info').textContent = `Usando ${c.soloBanco.length} partidas de la última conciliación`;
        toast('Partidas importadas desde el Conciliador', 'ok');
      } else {
        toast('Primero cargá un extracto o corré el Demo en el Conciliador.', 'warn');
      }
    };
    card.querySelector('#hubx-fab-run').onclick = ejecutarFabricaAsientos;

    card.querySelector('#hubx-iva-btn-g').onclick = () => card.querySelector('#hubx-iva-file-g').click();
    card.querySelector('#hubx-iva-btn-a').onclick = () => card.querySelector('#hubx-iva-file-a').click();
    card.querySelector('#hubx-iva-file-g').onchange = async (e) => {
      if (e.target.files?.[0]) try { cargarArchivoIvaTarjeta('gastos', await leerArchivoTabla(e.target.files[0])); } catch (err) { toast(err.message, 'err'); }
      e.target.value = '';
    };
    card.querySelector('#hubx-iva-file-a').onchange = async (e) => {
      if (e.target.files?.[0]) try { cargarArchivoIvaTarjeta('arca', await leerArchivoTabla(e.target.files[0])); } catch (err) { toast(err.message, 'err'); }
      e.target.value = '';
    };
    card.querySelector('#hubx-iva-run').onclick = ejecutarCruceIvaTarjeta;
    card.querySelector('#hubx-iva-demo').onclick = () => {
      tarjetaData.gastos = {
        fileName: 'Resumen_Visa_Demo.xlsx',
        items: [
          { detalle: 'YPF ESTACION SERVICIO', monto: 84500 },
          { detalle: 'LIBRERIA COMERCIAL SALTA', monto: 48400 },
          { detalle: 'META ADS PUBLICIDAD', monto: 121000 },
          { detalle: 'ESTACIONAMIENTO CENTRO', monto: 19800 },
          { detalle: 'SERVICIO INTERNET FIBRA', monto: 36300 }
        ]
      };
      tarjetaData.arca = {
        fileName: 'Mis_Comprobantes_Demo.xlsx',
        items: [
          { detalle: 'YPF S.A.', monto: 84500 },
          { detalle: 'TELECOM / FIBRA', monto: 36300 }
        ]
      };
      document.getElementById('hubx-iva-g-info').textContent = 'Resumen_Visa_Demo.xlsx (5 filas)';
      document.getElementById('hubx-iva-a-info').textContent = 'Mis_Comprobantes_Demo.xlsx (2 filas)';
      ejecutarCruceIvaTarjeta();
    };
  }

  // =========================================================================
  // 4. LEGAJO VIVO ("MINI-CASEWARE") CON PERSISTENCIA LOCAL (IndexedDB/LS)
  // =========================================================================
  const LS_LEGAJOS = 'hubx_legajos_v1';
  const IDB_NAME = 'HubContableLegajosDB';
  let legajoState = { activoId: null, legajos: [] };

  function idbOpen() {
    return new Promise((resolve, reject) => {
      if (!window.indexedDB) { reject(new Error('Sin IndexedDB')); return; }
      const req = indexedDB.open(IDB_NAME, 1);
      req.onupgradeneeded = () => { req.result.createObjectStore('store'); };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }

  async function persistirLegajos() {
    const payload = JSON.stringify(legajoState);
    try { localStorage.setItem(LS_LEGAJOS, payload); } catch (_) {}
    try {
      const db = await idbOpen();
      const tx = db.transaction('store', 'readwrite');
      tx.objectStore('store').put(legajoState, 'state');
    } catch (_) {}
  }

  async function hidratarLegajos() {
    try {
      const db = await idbOpen();
      const val = await new Promise((res, rej) => {
        const r = db.transaction('store', 'readonly').objectStore('store').get('state');
        r.onsuccess = () => res(r.result);
        r.onerror = () => rej(r.error);
      });
      if (val && Array.isArray(val.legajos)) { legajoState = val; return; }
    } catch (_) {}
    try {
      const raw = localStorage.getItem(LS_LEGAJOS);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.legajos)) legajoState = parsed;
      }
    } catch (_) {}
  }

  const inferirRubro = (nombre) => {
    const n = normTxt(nombre);
    if (/venta|ingreso|recurso|cuota social|subsidio|donacion|honorario cobr|alquiler ganad|interes ganad/.test(n)) return 'Ingreso';
    if (/costo|gasto|sueldo|alquiler|servicio|impuesto|comision|depreciacion|amortizacion|honorario pag|seguro|movilidad|viatico|recpam perd/.test(n)) return 'Egreso';
    if (/capital|reserva|resultado|patrimonio|ajuste al capital|fondo social|superavit acum|deficit acum/.test(n)) return 'PN';
    if (/proveedor|sueldo.*pagar|carga.*pagar|iva debito|deuda|prestamo|impuesto.*pagar|prevision|acreedor|anticipo de cliente|pasivo/.test(n)) return 'Pasivo';
    return 'Activo';
  };

  function obtenerLegajoActivo() {
    return legajoState.legajos.find((l) => l.id === legajoState.activoId) || legajoState.legajos[0] || null;
  }

  function crearLegajoObj(nombre, tipoEnte = 'comercial', cuentas = [], ajustes = []) {
    return {
      id: 'leg_' + Date.now() + '_' + Math.floor(Math.random() * 1000),
      nombre,
      tipoEnte, // 'comercial' | 'ong'
      creado: isoFecha(new Date()),
      cuentas, // [{ codigo, cuenta, rubro: Activo|Pasivo|PN|Ingreso|Egreso, saldoOrig }] (+ = Deudor, - = Acreedor)
      ajustes  // [{ id, desc, activo, lineas: [{ cuenta, debe, haber }] }]
    };
  }

  function asegurarLegajoActivo() {
    let leg = obtenerLegajoActivo();
    if (!leg) {
      leg = crearLegajoObj('Nuevo Legajo — Cierre 2026', 'comercial', [], []);
      legajoState.legajos.push(leg);
      legajoState.activoId = leg.id;
    }
    return leg;
  }

  function agregarAjusteDesdeLineas(desc, lineas) {
    const leg = asegurarLegajoActivo();
    leg.ajustes.push({
      id: 'aj_' + Date.now() + '_' + Math.floor(Math.random() * 1000),
      desc,
      activo: true,
      lineas: lineas.map((l) => ({ cuenta: l.cuenta, debe: rnd2(l.debe), haber: rnd2(l.haber) }))
    });
    persistirLegajos();
    renderLegajo();
    toast('Asiento de ajuste agregado al Legajo Vivo', 'ok');
  }

  function calcularLegajo(leg) {
    const map = new Map();
    leg.cuentas.forEach((c) => {
      map.set(normTxt(c.cuenta), {
        codigo: c.codigo || '',
        cuenta: c.cuenta,
        rubro: c.rubro || inferirRubro(c.cuenta),
        saldoOrig: rnd2(c.saldoOrig),
        ajDebe: 0,
        ajHaber: 0
      });
    });

    let hayDesbalanceAjuste = false;
    leg.ajustes.forEach((aj) => {
      if (!aj.activo) return;
      const sumD = rnd2(aj.lineas.reduce((a, b) => a + (Number(b.debe) || 0), 0));
      const sumH = rnd2(aj.lineas.reduce((a, b) => a + (Number(b.haber) || 0), 0));
      if (Math.abs(sumD - sumH) > 0.05) hayDesbalanceAjuste = true;
      aj.lineas.forEach((ln) => {
        const key = normTxt(ln.cuenta);
        if (!map.has(key)) {
          map.set(key, {
            codigo: 'AJ',
            cuenta: ln.cuenta,
            rubro: inferirRubro(ln.cuenta),
            saldoOrig: 0,
            ajDebe: 0,
            ajHaber: 0
          });
        }
        const row = map.get(key);
        row.ajDebe = rnd2(row.ajDebe + (Number(ln.debe) || 0));
        row.ajHaber = rnd2(row.ajHaber + (Number(ln.haber) || 0));
      });
    });

    const filas = [];
    let activo = 0, pasivo = 0, pn = 0, ingresos = 0, egresos = 0;
    let sumOrigD = 0, sumOrigH = 0, sumAjD = 0, sumAjH = 0;

    map.forEach((r) => {
      // Convención: Deudor (+), Acreedor (-)
      const saldoAjust = rnd2(r.saldoOrig + r.ajDebe - r.ajHaber);
      if (r.saldoOrig > 0) sumOrigD += r.saldoOrig; else sumOrigH += Math.abs(r.saldoOrig);
      sumAjD += r.ajDebe;
      sumAjH += r.ajHaber;

      if (r.rubro === 'Activo') activo += saldoAjust;
      else if (r.rubro === 'Pasivo') pasivo += -saldoAjust;
      else if (r.rubro === 'PN') pn += -saldoAjust;
      else if (r.rubro === 'Ingreso') ingresos += -saldoAjust;
      else if (r.rubro === 'Egreso') egresos += saldoAjust;

      filas.push({ ...r, saldoAjust });
    });

    const resultadoAjustado = rnd2(ingresos - egresos);
    const ecuacionDiff = rnd2(activo - (pasivo + pn + resultadoAjustado));
    const esOng = leg.tipoEnte === 'ong';
    const etiquetaResultado = esOng
      ? (resultadoAjustado >= 0 ? 'Superávit del Ejercicio' : 'Déficit del Ejercicio')
      : (resultadoAjustado >= 0 ? 'Ganancia del Ejercicio' : 'Pérdida del Ejercicio');

    return {
      filas,
      activo: rnd2(activo),
      pasivo: rnd2(pasivo),
      pn: rnd2(pn),
      ingresos: rnd2(ingresos),
      egresos: rnd2(egresos),
      resultadoAjustado,
      ecuacionDiff,
      etiquetaResultado,
      sumOrigD: rnd2(sumOrigD),
      sumOrigH: rnd2(sumOrigH),
      sumAjD: rnd2(sumAjD),
      sumAjH: rnd2(sumAjH),
      hayDesbalanceAjuste
    };
  }

  function cargarSumasYSaldosParsed(parsed) {
    const hs = parsed.headers.map(normTxt);
    const iCod = hs.findIndex((h) => /cod|cta|nro/.test(h));
    const iNom = hs.findIndex((h) => /cuenta|denominacion|descrip|nombre/.test(h));
    const iRub = hs.findIndex((h) => /rubro|tipo|clasif/.test(h));
    const iDeud = hs.findIndex((h) => /saldo.*deud|deudor/.test(h));
    const iAcr = hs.findIndex((h) => /saldo.*acr|acreedor/.test(h));
    const iDeb = hs.findIndex((h) => /^debe|sumas debe/.test(h));
    const iHab = hs.findIndex((h) => /^haber|sumas haber/.test(h));
    const iSal = hs.findIndex((h) => /^saldo$/.test(h));

    const cuentas = [];
    parsed.rows.forEach((r) => {
      const nombre = String(iNom >= 0 ? r[iNom] : r[1] || r[0] || '').trim();
      if (!nombre || /^total/i.test(nombre)) return;
      let saldoOrig = 0;
      if (iDeud >= 0 && iAcr >= 0) {
        saldoOrig = Math.abs(parseNum(r[iDeud])) - Math.abs(parseNum(r[iAcr]));
      } else if (iDeb >= 0 && iHab >= 0) {
        saldoOrig = Math.abs(parseNum(r[iDeb])) - Math.abs(parseNum(r[iHab]));
      } else if (iSal >= 0) {
        saldoOrig = parseNum(r[iSal]);
      }
      saldoOrig = rnd2(saldoOrig);
      if (Math.abs(saldoOrig) < 0.005) return;

      const rubRaw = iRub >= 0 ? normTxt(r[iRub]) : '';
      let rubro = inferirRubro(nombre);
      if (/act/.test(rubRaw)) rubro = 'Activo';
      else if (/pas/.test(rubRaw)) rubro = 'Pasivo';
      else if (/patrim|\bpn\b|capital/.test(rubRaw)) rubro = 'PN';
      else if (/ing|venta|recurso/.test(rubRaw)) rubro = 'Ingreso';
      else if (/egr|gast|costo/.test(rubRaw)) rubro = 'Egreso';

      cuentas.push({
        codigo: iCod >= 0 && iCod !== iNom ? String(r[iCod] || '').trim() : '',
        cuenta: nombre,
        rubro,
        saldoOrig
      });
    });

    if (!cuentas.length) {
      toast('No se encontraron cuentas con saldo en ese Excel.', 'warn');
      return;
    }
    const leg = crearLegajoObj(parsed.fileName.replace(/\.(xlsx|xls|csv)$/i, ''), 'comercial', cuentas, []);
    legajoState.legajos.push(leg);
    legajoState.activoId = leg.id;
    persistirLegajos();
    renderLegajo();
    toast(`Legajo creado con ${cuentas.length} cuentas`, 'ok');
  }

  function cargarDemoLegajo(tipo) {
    if (tipo === 'ong') {
      const leg = crearLegajoObj('Fundación Esperanza — Cierre 08/2026', 'ong', [
        { codigo: '1.1.1', cuenta: 'Banco Macro Cuenta Corriente', rubro: 'Activo', saldoOrig: 2450000 },
        { codigo: '1.1.2', cuenta: 'Cuotas Sociales a Cobrar', rubro: 'Activo', saldoOrig: 680000 },
        { codigo: '1.2.1', cuenta: 'Equipamiento e Instalaciones', rubro: 'Activo', saldoOrig: 3200000 },
        { codigo: '2.1.1', cuenta: 'Proveedores y Servicios a Pagar', rubro: 'Pasivo', saldoOrig: -420000 },
        { codigo: '2.1.2', cuenta: 'Sueldos y Cargas F.931 a Pagar', rubro: 'Pasivo', saldoOrig: -890000 },
        { codigo: '3.1.1', cuenta: 'Fondo Social', rubro: 'PN', saldoOrig: -4100000 },
        { codigo: '4.1.1', cuenta: 'Subsidios y Donaciones Recibidas', rubro: 'Ingreso', saldoOrig: -5800000 },
        { codigo: '4.1.2', cuenta: 'Cuotas Sociales Devengadas', rubro: 'Ingreso', saldoOrig: -1900000 },
        { codigo: '5.1.1', cuenta: 'Sueldos y Contribuciones', rubro: 'Egreso', saldoOrig: 4320000 },
        { codigo: '5.1.2', cuenta: 'Gastos de Programas Comunitarios', rubro: 'Egreso', saldoOrig: 2140000 },
        { codigo: '5.1.3', cuenta: 'Comisiones y Gastos Bancarios', rubro: 'Egreso', saldoOrig: 320000 }
      ], [
        {
          id: 'aj_ong_1', desc: 'Gastos bancarios Ley 25.413 pendientes del extracto', activo: true,
          lineas: [
            { cuenta: 'Comisiones y Gastos Bancarios', debe: 68500, haber: 0 },
            { cuenta: 'Banco Macro Cuenta Corriente', debe: 0, haber: 68500 }
          ]
        }
      ]);
      legajoState.legajos.push(leg);
      legajoState.activoId = leg.id;
    } else {
      const leg = crearLegajoObj('Comercial del Norte SRL — Cierre 07/2026', 'comercial', [
        { codigo: '1.1.1', cuenta: 'Caja y Bancos', rubro: 'Activo', saldoOrig: 4820000 },
        { codigo: '1.1.2', cuenta: 'Deudores por Ventas', rubro: 'Activo', saldoOrig: 6150000 },
        { codigo: '1.1.3', cuenta: 'Mercaderías de Reventa', rubro: 'Activo', saldoOrig: 8400000 },
        { codigo: '1.2.1', cuenta: 'Bienes de Uso (neto)', rubro: 'Activo', saldoOrig: 12500000 },
        { codigo: '2.1.1', cuenta: 'Proveedores Comerciales', rubro: 'Pasivo', saldoOrig: -5200000 },
        { codigo: '2.1.2', cuenta: 'Préstamos Bancarios', rubro: 'Pasivo', saldoOrig: -7400000 },
        { codigo: '2.1.3', cuenta: 'Deudas Fiscales y Sociales', rubro: 'Pasivo', saldoOrig: -1870000 },
        { codigo: '3.1.1', cuenta: 'Capital Social + Ajuste al Capital', rubro: 'PN', saldoOrig: -13500000 },
        { codigo: '4.1.1', cuenta: 'Ventas Netas', rubro: 'Ingreso', saldoOrig: -24500000 },
        { codigo: '5.1.1', cuenta: 'Costo de Mercaderías Vendidas', rubro: 'Egreso', saldoOrig: 15100000 },
        { codigo: '5.1.2', cuenta: 'Sueldos y Cargas Sociales', rubro: 'Egreso', saldoOrig: 3600000 },
        { codigo: '5.1.3', cuenta: 'Gastos Bancarios y Financieros', rubro: 'Egreso', saldoOrig: 1200000 },
        { codigo: '5.1.4', cuenta: 'Depreciaciones Bienes de Uso', rubro: 'Egreso', saldoOrig: 700000 }
      ], [
        {
          id: 'aj_com_1', desc: 'Impuestos bancarios Ley 25.413 no contabilizados', activo: true,
          lineas: [
            { cuenta: 'Gastos Bancarios y Financieros', debe: 145000, haber: 0 },
            { cuenta: 'Caja y Bancos', debe: 0, haber: 145000 }
          ]
        },
        {
          id: 'aj_com_2', desc: 'Provisión amortización anual faltante (opcional)', activo: false,
          lineas: [
            { cuenta: 'Depreciaciones Bienes de Uso', debe: 250000, haber: 0 },
            { cuenta: 'Bienes de Uso (neto)', debe: 0, haber: 250000 }
          ]
        }
      ]);
      legajoState.legajos.push(leg);
      legajoState.activoId = leg.id;
    }
    persistirLegajos();
    renderLegajo();
    toast('Legajo de demostración cargado', 'ok');
  }

  function exportarLegajoExcel() {
    const leg = obtenerLegajoActivo();
    if (!leg || typeof XLSX === 'undefined') return;
    const calc = calcularLegajo(leg);
    const wb = XLSX.utils.book_new();

    // Hoja 1: Pre-Balance con fórmulas reales
    const rows = [
      [`LEGAJO DE AUDITORÍA — ${leg.nombre.toUpperCase()}`],
      [`Tipo de ente: ${leg.tipoEnte === 'ong' ? 'Sin Fines de Lucro (Superávit / Déficit)' : 'Comercial (Ganancia / Pérdida)'}`],
      [`Elaborado por: Luis Gabriel Rizzo — Contador Público | Fecha: ${fechaAR(new Date())}`],
      [],
      ['Código', 'Cuenta', 'Rubro', 'Saldo Original (+D / -A)', 'Ajuste Debe', 'Ajuste Haber', 'Saldo Ajustado']
    ];
    calc.filas.forEach((f, idx) => {
      const rNum = idx + 6;
      rows.push([
        f.codigo, f.cuenta, f.rubro, f.saldoOrig, f.ajDebe, f.ajHaber,
        { f: `D${rNum}+E${rNum}-F${rNum}` }
      ]);
    });
    const lastR = calc.filas.length + 5;
    rows.push([
      '', 'CONTROL SUMAS', '',
      { f: `SUM(D6:D${lastR})` },
      { f: `SUM(E6:E${lastR})` },
      { f: `SUM(F6:F${lastR})` },
      { f: `SUM(G6:G${lastR})` }
    ]);
    const ws1 = XLSX.utils.aoa_to_sheet(rows);
    ws1['!cols'] = [{ wch: 10 }, { wch: 36 }, { wch: 12 }, { wch: 20 }, { wch: 16 }, { wch: 16 }, { wch: 18 }];
    XLSX.utils.book_append_sheet(wb, ws1, 'Sumas_y_Saldos_Ajust');

    // Hoja 2: Resumen Ejecutivo (RT 54 / NUA)
    const ws2 = XLSX.utils.aoa_to_sheet([
      ['RESUMEN EJECUTIVO (PRE-BALANCE)'],
      ['Legajo', leg.nombre],
      ['Tipo de Ente', leg.tipoEnte === 'ong' ? 'Sin Fines de Lucro' : 'Comercial'],
      [],
      ['CONCEPTO', 'IMPORTE ($)'],
      ['Total Activo', calc.activo],
      ['Total Pasivo', calc.pasivo],
      ['Patrimonio Neto (sin resultado)', calc.pn],
      ['Ingresos / Recursos', calc.ingresos],
      ['Egresos / Costos y Gastos', calc.egresos],
      [calc.etiquetaResultado, calc.resultadoAjustado],
      ['Control Ecuación Patrimonial (A - P - PN - Res)', calc.ecuacionDiff]
    ]);
    ws2['!cols'] = [{ wch: 44 }, { wch: 20 }];
    XLSX.utils.book_append_sheet(wb, ws2, 'Resumen_RT54');

    // Hoja 3: Asientos de Ajuste
    const ajRows = [['Asiento', 'Activo', 'Cuenta', 'Debe', 'Haber']];
    leg.ajustes.forEach((a) => {
      a.lineas.forEach((ln) => {
        ajRows.push([a.desc, a.activo ? 'SI' : 'NO', ln.cuenta, ln.debe, ln.haber]);
      });
    });
    const ws3 = XLSX.utils.aoa_to_sheet(ajRows);
    ws3['!cols'] = [{ wch: 38 }, { wch: 8 }, { wch: 34 }, { wch: 15 }, { wch: 15 }];
    XLSX.utils.book_append_sheet(wb, ws3, 'Asientos_Ajuste');

    XLSX.writeFile(wb, `Legajo_${normTxt(leg.nombre).replace(/[^a-z0-9]+/g, '_').slice(0, 32)}_${isoFecha(new Date())}.xlsx`);
    toast('Legajo exportado con fórmulas reales (.xlsx)', 'ok');
  }

  function renderLegajo() {
    const sel = document.getElementById('hubx-leg-sel');
    const body = document.getElementById('hubx-leg-body');
    if (!sel || !body) return;

    sel.innerHTML = legajoState.legajos.length
      ? legajoState.legajos.map((l) => `<option value="${l.id}" ${l.id === legajoState.activoId ? 'selected' : ''}>${escH(l.nombre)}</option>`).join('')
      : '<option value="">(Sin legajos creados aún)</option>';

    const leg = obtenerLegajoActivo();
    if (!leg) {
      body.innerHTML = `
        <div class="hubx-card" style="text-align:center;padding:34px 20px;">
          <i class="fa-solid fa-folder-open" style="font-size:2.6rem;color:var(--celeste-acento);margin-bottom:10px;"></i>
          <h3 style="justify-content:center;">Todavía no tenés ningún Legajo abierto</h3>
          <p style="color:var(--texto-suave);max-width:520px;margin:0 auto 16px;">Subí un Balance de Sumas y Saldos (.xlsx/.csv) o probá un demo para ver ajustes contables en vivo, ecuación patrimonial y exportación multipestaña con fórmulas.</p>
          <div class="hubx-dz-actions" style="justify-content:center;">
            <button type="button" class="hubx-btn hubx-btn-pri" id="hubx-empty-com"><i class="fa-solid fa-building"></i> Demo Comercial (Ganancia/Pérdida)</button>
            <button type="button" class="hubx-btn hubx-btn-ok" id="hubx-empty-ong"><i class="fa-solid fa-hands-holding-child"></i> Demo Fundación (Superávit/Déficit)</button>
          </div>
        </div>
      `;
      body.querySelector('#hubx-empty-com').onclick = () => cargarDemoLegajo('comercial');
      body.querySelector('#hubx-empty-ong').onclick = () => cargarDemoLegajo('ong');
      return;
    }

    const calc = calcularLegajo(leg);
    const eqOk = Math.abs(calc.ecuacionDiff) < 0.05;
    const printHead = document.getElementById('hubx-leg-print-head');
    if (printHead) {
      printHead.innerHTML = `
        <h2 style="margin:0;">Luis Gabriel Rizzo — Contador Público</h2>
        <div>Informe de Pre-Balance / Legajo: <strong>${escH(leg.nombre)}</strong> — ${leg.tipoEnte === 'ong' ? 'Ente sin Fines de Lucro' : 'Ente Comercial'} | Fecha: ${fechaAR(new Date())}</div>
      `;
    }

    body.innerHTML = `
      <div class="hubx-card hubx-no-print" style="padding:14px 18px;">
        <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;">
          <div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap;">
            <label style="font-size:0.84rem;font-weight:700;">Presentación:</label>
            <select id="hubx-leg-tipo" style="padding:6px 10px;border:1px solid var(--borde);border-radius:8px;background:var(--superficie);color:var(--texto-principal);">
              <option value="comercial" ${leg.tipoEnte === 'comercial' ? 'selected' : ''}>Ente Comercial (Ganancia / Pérdida)</option>
              <option value="ong" ${leg.tipoEnte === 'ong' ? 'selected' : ''}>Ente sin Fines de Lucro (Superávit / Déficit)</option>
            </select>
            <span class="hubx-badge ${eqOk ? 'hubx-badge-ok' : 'hubx-badge-err'}">
              ${eqOk ? '✓ Ecuación Patrimonial Cuadrada' : '⚠ Dif. Ecuación: ' + fmtARS(calc.ecuacionDiff)}
            </span>
            ${calc.hayDesbalanceAjuste ? '<span class="hubx-badge hubx-badge-err">⚠ Hay un asiento desbalanceado</span>' : ''}
          </div>
          <div class="hubx-dz-actions">
            <button type="button" class="hubx-btn hubx-btn-pri hubx-btn-sm" id="hubx-leg-ped"><i class="fa-regular fa-envelope"></i> Pedido / Foco</button>
            <button type="button" class="hubx-btn hubx-btn-dark hubx-btn-sm" id="hubx-leg-xlsx"><i class="fa-solid fa-file-excel" style="color:#10b981;"></i> Exportar .xlsx</button>
            <button type="button" class="hubx-btn hubx-btn-sec hubx-btn-sm" id="hubx-leg-pdf"><i class="fa-solid fa-print"></i> Imprimir / PDF</button>
          </div>
        </div>
      </div>

      <div class="kpi-grid">
        <div class="kpi-card"><small>Activo Ajustado</small><div class="valor">${fmtARS(calc.activo)}</div></div>
        <div class="kpi-card" style="border-top-color:#f59e0b;"><small>Pasivo Ajustado</small><div class="valor">${fmtARS(calc.pasivo)}</div></div>
        <div class="kpi-card" style="border-top-color:#8b5cf6;"><small>PN (sin resultado)</small><div class="valor">${fmtARS(calc.pn)}</div></div>
        <div class="kpi-card" style="border-top-color:${calc.resultadoAjustado >= 0 ? '#10b981' : '#ef4444'};">
          <small>${escH(calc.etiquetaResultado)}</small>
          <div class="valor" style="color:${calc.resultadoAjustado >= 0 ? '#10b981' : '#ef4444'};">${fmtARS(Math.abs(calc.resultadoAjustado))}</div>
          <div class="sub">Ing: ${fmtARS(calc.ingresos)} | Egr: ${fmtARS(calc.egresos)}</div>
        </div>
      </div>

      <div class="dashboard-two-col" style="grid-template-columns:1.45fr 1fr;">
        <div class="hubx-card" style="margin:0;">
          <h3><i class="fa-solid fa-table-list" style="color:var(--azul-claro);"></i> Pre-Balance y Saldos Ajustados</h3>
          <div class="hubx-table-wrap">
            <table class="hubx-table">
              <thead>
                <tr>
                  <th>Cuenta</th><th>Rubro</th>
                  <th class="num">Saldo Orig.</th><th class="num">Aj. Debe</th><th class="num">Aj. Haber</th><th class="num">Ajustado</th>
                </tr>
              </thead>
              <tbody>
                ${calc.filas.map((f, i) => `
                  <tr class="${(f.ajDebe || f.ajHaber) ? 'diff-nonzero' : ''}">
                    <td><strong>${escH(f.cuenta)}</strong>${f.codigo ? ` <small style="color:var(--texto-suave);">${escH(f.codigo)}</small>` : ''}</td>
                    <td>
                      <select data-rubro-idx="${i}" data-cta="${escH(f.cuenta)}" style="padding:3px 5px;font-size:0.78rem;border:1px solid var(--borde);border-radius:6px;background:var(--superficie);color:var(--texto-principal);">
                        ${['Activo', 'Pasivo', 'PN', 'Ingreso', 'Egreso'].map((r) => `<option value="${r}" ${f.rubro === r ? 'selected' : ''}>${r}</option>`).join('')}
                      </select>
                    </td>
                    <td class="num">${fmtNum(f.saldoOrig)}</td>
                    <td class="num" style="color:#10b981;">${f.ajDebe ? fmtNum(f.ajDebe) : '-'}</td>
                    <td class="num" style="color:#f43f5e;">${f.ajHaber ? fmtNum(f.ajHaber) : '-'}</td>
                    <td class="num"><strong>${fmtNum(f.saldoAjust)}</strong></td>
                  </tr>
                `).join('')}
              </tbody>
              <tfoot>
                <tr>
                  <td colspan="2">TOTALES (D / H)</td>
                  <td class="num">${fmtNum(calc.sumOrigD - calc.sumOrigH)}</td>
                  <td class="num">${fmtNum(calc.sumAjD)}</td>
                  <td class="num">${fmtNum(calc.sumAjH)}</td>
                  <td class="num">${fmtNum(calc.ecuacionDiff)}</td>
                </tr>
              </tfoot>
            </table>
          </div>
          <small style="display:block;color:var(--texto-suave);margin-top:8px;">Convención: saldo positivo (+) = Deudor, negativo (-) = Acreedor. Podés cambiar el Rubro de cualquier cuenta y se recalcula todo al instante.</small>
        </div>

        <div class="hubx-card" style="margin:0;">
          <h3><i class="fa-solid fa-scale-balanced" style="color:var(--verde-exito);"></i> Asientos de Ajuste en Vivo</h3>
          <div id="hubx-leg-aj-list">
            ${leg.ajustes.length ? leg.ajustes.map((a, idx) => `
              <div class="hubx-adj-item ${a.activo ? '' : 'off'}">
                <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px;margin-bottom:6px;">
                  <label style="display:flex;align-items:center;gap:7px;cursor:pointer;font-weight:700;font-size:0.86rem;">
                    <input type="checkbox" data-aj-toggle="${idx}" ${a.activo ? 'checked' : ''} />
                    ${escH(a.desc)}
                  </label>
                  <button type="button" class="hubx-btn hubx-btn-danger hubx-btn-sm hubx-no-print" data-aj-del="${idx}"><i class="fa-solid fa-trash"></i></button>
                </div>
                ${a.lineas.map((ln) => `<div style="display:flex;justify-content:space-between;font-size:0.8rem;color:var(--texto-suave);"><span>${escH(ln.cuenta)}</span><span>${ln.debe ? 'D ' + fmtARS(ln.debe) : 'H ' + fmtARS(ln.haber)}</span></div>`).join('')}
              </div>
            `).join('') : '<p style="color:var(--texto-suave);font-size:0.86rem;">Aún no hay ajustes. Agregá uno manual abajo o mandalo desde el Conciliador / Fábrica de Asientos.</p>'}
          </div>
          <div class="hubx-no-print" style="border-top:1px dashed var(--borde);padding-top:12px;margin-top:12px;">
            <strong style="font-size:0.84rem;display:block;margin-bottom:8px;">+ Nuevo Ajuste Rápido (2 líneas)</strong>
            <div class="hubx-field" style="margin-bottom:6px;"><input id="hubx-na-desc" placeholder="Descripción (ej: Provisión honorarios)" /></div>
            <div class="hubx-grid-2" style="margin-bottom:6px;">
              <input id="hubx-na-cta-d" placeholder="Cuenta al DEBE" style="padding:7px;border:1px solid var(--borde);border-radius:6px;background:var(--superficie);color:var(--texto-principal);font-size:0.82rem;" />
              <input id="hubx-na-cta-h" placeholder="Cuenta al HABER" style="padding:7px;border:1px solid var(--borde);border-radius:6px;background:var(--superficie);color:var(--texto-principal);font-size:0.82rem;" />
            </div>
            <div style="display:flex;gap:8px;align-items:center;">
              <input id="hubx-na-imp" type="number" placeholder="Importe ($)" style="flex:1;padding:7px;border:1px solid var(--borde);border-radius:6px;background:var(--superficie);color:var(--texto-principal);font-size:0.84rem;" />
              <button type="button" class="hubx-btn hubx-btn-ok hubx-btn-sm" id="hubx-na-add"><i class="fa-solid fa-plus"></i> Agregar</button>
            </div>
          </div>
        </div>
      </div>
    `;

    body.querySelector('#hubx-leg-tipo').onchange = (e) => {
      leg.tipoEnte = e.target.value;
      persistirLegajos();
      renderLegajo();
    };
    body.querySelector('#hubx-leg-ped').onclick = () => abrirModalPedido('legajo');
    body.querySelector('#hubx-leg-xlsx').onclick = exportarLegajoExcel;
    body.querySelector('#hubx-leg-pdf').onclick = () => window.print();

    body.querySelectorAll('[data-rubro-idx]').forEach((s) => {
      s.onchange = () => {
        const nom = s.dataset.cta;
        const found = leg.cuentas.find((c) => normTxt(c.cuenta) === normTxt(nom));
        if (found) found.rubro = s.value;
        else leg.cuentas.push({ codigo: 'AJ', cuenta: nom, rubro: s.value, saldoOrig: 0 });
        persistirLegajos();
        renderLegajo();
      };
    });
    body.querySelectorAll('[data-aj-toggle]').forEach((chk) => {
      chk.onchange = () => {
        leg.ajustes[+chk.dataset.ajToggle].activo = chk.checked;
        persistirLegajos();
        renderLegajo();
      };
    });
    body.querySelectorAll('[data-aj-del]').forEach((btn) => {
      btn.onclick = () => {
        leg.ajustes.splice(+btn.dataset.ajDel, 1);
        persistirLegajos();
        renderLegajo();
      };
    });
    body.querySelector('#hubx-na-add').onclick = () => {
      const desc = body.querySelector('#hubx-na-desc').value.trim() || 'Asiento de ajuste';
      const cd = body.querySelector('#hubx-na-cta-d').value.trim();
      const ch = body.querySelector('#hubx-na-cta-h').value.trim();
      const imp = rnd2(parseNum(body.querySelector('#hubx-na-imp').value));
      if (!cd || !ch || imp <= 0) { toast('Completá ambas cuentas y un importe mayor a 0.', 'warn'); return; }
      agregarAjusteDesdeLineas(desc, [{ cuenta: cd, debe: imp, haber: 0 }, { cuenta: ch, debe: 0, haber: imp }]);
    };
  }

  function inyectarPestanaLegajo() {
    const nav = document.querySelector('nav.nav-menu');
    const main = document.querySelector('main.content-area');
    if (!nav || !main) return;

    if (!document.getElementById('hubx-nav-legajo')) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.id = 'hubx-nav-legajo';
      btn.className = 'nav-btn';
      btn.setAttribute('onclick', "cambiarTab('legajo', this)");
      btn.innerHTML = `<i class="fa-solid fa-folder-open"></i> Legajo Vivo <span class="hubx-badge" style="margin-left:auto;font-size:0.62rem;">PRO</span>`;
      const refBtn = Array.from(nav.querySelectorAll('.nav-btn')).find((b) => /forense/.test(b.getAttribute('onclick') || ''));
      if (refBtn && refBtn.nextSibling) nav.insertBefore(btn, refBtn.nextSibling);
      else nav.appendChild(btn);
    }

    if (!document.getElementById('tab-legajo')) {
      const sec = document.createElement('section');
      sec.id = 'tab-legajo';
      sec.className = 'tab-content';
      sec.innerHTML = `
        <div id="hubx-leg-print-head" class="hubx-print-head"></div>
        <div class="page-header hubx-no-print">
          <div>
            <h2><i class="fa-solid fa-folder-open" style="color:var(--verde-exito);"></i> Legajo Vivo ("Mini-Caseware")</h2>
            <p class="page-subtitle">Pre-balance interactivo (Comercial / Sin Fines de Lucro), ajustes activables en vivo y exportación con fórmulas. 100% guardado en tu PC.</p>
          </div>
        </div>
        <div class="hubx-card hubx-no-print" style="padding:14px 18px;">
          <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;">
            <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;flex:1;">
              <select id="hubx-leg-sel" style="min-width:220px;padding:8px 10px;border:1px solid var(--borde);border-radius:8px;background:var(--superficie);color:var(--texto-principal);font-weight:600;"></select>
              <input type="file" id="hubx-leg-file" accept=".xlsx,.xls,.csv" style="display:none;" />
              <button type="button" class="hubx-btn hubx-btn-pri hubx-btn-sm" id="hubx-leg-upload"><i class="fa-solid fa-file-excel"></i> Subir Sumas y Saldos</button>
              <button type="button" class="hubx-btn hubx-btn-ok hubx-btn-sm" id="hubx-leg-demo-com"><i class="fa-solid fa-play"></i> Demo Comercial</button>
              <button type="button" class="hubx-btn hubx-btn-sec hubx-btn-sm" id="hubx-leg-demo-ong"><i class="fa-solid fa-hands-holding-child"></i> Demo Fundación</button>
            </div>
            <button type="button" class="hubx-btn hubx-btn-danger hubx-btn-sm" id="hubx-leg-del"><i class="fa-solid fa-trash"></i> Borrar Legajo</button>
          </div>
        </div>
        <div id="hubx-leg-body"></div>
      `;
      main.appendChild(sec);

      sec.querySelector('#hubx-leg-sel').onchange = (e) => {
        legajoState.activoId = e.target.value;
        persistirLegajos();
        renderLegajo();
      };
      sec.querySelector('#hubx-leg-upload').onclick = () => sec.querySelector('#hubx-leg-file').click();
      sec.querySelector('#hubx-leg-file').onchange = async (e) => {
        if (e.target.files?.[0]) try { cargarSumasYSaldosParsed(await leerArchivoTabla(e.target.files[0])); } catch (err) { toast(err.message, 'err'); }
        e.target.value = '';
      };
      sec.querySelector('#hubx-leg-demo-com').onclick = () => cargarDemoLegajo('comercial');
      sec.querySelector('#hubx-leg-demo-ong').onclick = () => cargarDemoLegajo('ong');
      sec.querySelector('#hubx-leg-del').onclick = () => {
        if (!legajoState.activoId) return;
        if (!confirm('¿Eliminar este legajo del navegador?')) return;
        legajoState.legajos = legajoState.legajos.filter((l) => l.id !== legajoState.activoId);
        legajoState.activoId = legajoState.legajos[0]?.id || null;
        persistirLegajos();
        renderLegajo();
      };
    }

    renderLegajo();
  }

  // =========================================================================
  // INICIALIZACIÓN
  // =========================================================================
  async function iniciar() {
    inyectarEstilos();
    inyectarDropzoneGlobal();
    inyectarBotonesPedidoEnTabs();
    inyectarFabricaEnConciliador();
    await hidratarLegajos();
    inyectarPestanaLegajo();

    // Si la URL ya traía #legajo al abrir, activarla
    if (window.location.hash === '#legajo' && typeof window.cambiarTab === 'function') {
      window.cambiarTab('legajo');
    }
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', iniciar);
  } else {
    iniciar();
  }
})();
