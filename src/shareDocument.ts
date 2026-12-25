import {Capacitor, registerPlugin} from '@capacitor/core';
import {Directory, Filesystem} from '@capacitor/filesystem';
import {Share} from '@capacitor/share';

interface OutlookMailerNativePlugin {
  openOutlook(options: {
    subject: string;
    plainBody: string;
    htmlBody?: string;
    clipboardPlain?: string;
    clipboardHtml?: string;
    fileUri?: string;
    preferHtmlIntent?: boolean;
  }): Promise<{opened: boolean; installed: boolean; mode?: string; copiedClipboard?: boolean}>;
}

const OutlookMailer = registerPlugin<OutlookMailerNativePlugin>('OutlookMailer');

interface WidgetBridgeNativePlugin {
  updateVentasWidget(options: {
    facturado: string;
    objetivo: string;
    avancePct: number;
    reportDate: string;
  }): Promise<{updated: boolean}>;
  syncExpressInventory(options: {
    items: [string, string, number][];
    updatedStamp: string;
  }): Promise<{synced: boolean; count: number}>;
  consumePendingAction(): Promise<{tab?: string; sub?: string; query?: string}>;
}

const WidgetBridge = registerPlugin<WidgetBridgeNativePlugin>('WidgetBridge');

let xlsxLibCache: any = null;
export async function loadXlsxLib(): Promise<any> {
  if (xlsxLibCache) return xlsxLibCache;
  const mod: any = await import('xlsx');
  xlsxLibCache = mod && mod.utils ? mod : mod?.default || mod;
  return xlsxLibCache;
}

export interface ShareKpi {
  label: string;
  value: string;
  tone?: 'primary' | 'green' | 'amber' | 'red' | 'cyan' | 'purple';
}

export interface ShareMetaRow {
  label: string;
  value: string;
}

export interface ShareColumn {
  header: string;
  align?: 'left' | 'center' | 'right';
  widthWeight?: number;
  mono?: boolean;
}

export interface ShareDocPayload {
  title: string;
  subtitle?: string;
  badge?: string;
  reportDate?: string;
  filenameBase: string;
  text: string;
  userSignature?: string;
  timestamp?: string;
  meta?: ShareMetaRow[];
  kpis?: ShareKpi[];
  columns?: ShareColumn[];
  rows?: string[][];
  totalRow?: {label: string; value: string};
  note?: string;
  excelSheets?: {name: string; rows: any[][]}[];
}

const TONE_HEX: Record<NonNullable<ShareKpi['tone']>, string> = {
  primary: '#0B5ED7',
  green: '#16A34A',
  amber: '#D97706',
  red: '#DC2626',
  cyan: '#0096C7',
  purple: '#6D28D9',
};

function sanitizeFilename(base: string) {
  return (
    String(base || 'Documento_RefaccionesMD')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[^A-Za-z0-9_\-]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .slice(0, 120) || 'Documento_RefaccionesMD'
  );
}

const ES_SHORT_MONTHS = ['ENE', 'FEB', 'MAR', 'ABR', 'MAY', 'JUN', 'JUL', 'AGO', 'SEP', 'OCT', 'NOV', 'DIC'];

export function formatShortDateEs(input?: any): string {
  if (input instanceof Date && !isNaN(input.getTime())) {
    const d = String(input.getDate()).padStart(2, '0');
    const m = ES_SHORT_MONTHS[input.getMonth()];
    const y = String(input.getFullYear()).slice(-2);
    return `${d}${m}${y}`;
  }
  const s = String(input || '').trim();
  if (s) {
    const iso = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
    if (iso) {
      const mIdx = parseInt(iso[2], 10) - 1;
      const d = parseInt(iso[3], 10);
      if (mIdx >= 0 && mIdx < 12 && d >= 1 && d <= 31) {
        return `${String(d).padStart(2, '0')}${ES_SHORT_MONTHS[mIdx]}${iso[1].slice(-2)}`;
      }
    }
    const dmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/);
    if (dmy) {
      const d = parseInt(dmy[1], 10);
      const mIdx = parseInt(dmy[2], 10) - 1;
      const y = dmy[3].slice(-2);
      if (mIdx >= 0 && mIdx < 12 && d >= 1 && d <= 31) {
        return `${String(d).padStart(2, '0')}${ES_SHORT_MONTHS[mIdx]}${y}`;
      }
    }
  }
  const now = new Date();
  return `${String(now.getDate()).padStart(2, '0')}${ES_SHORT_MONTHS[now.getMonth()]}${String(now.getFullYear()).slice(-2)}`;
}

function extractUserToken(userSignature: string): string {
  const sig = String(userSignature || '').trim();
  if (!sig) return 'LOCAL';
  if (/demo/i.test(sig)) return 'DEMO';
  const paren = sig.match(/\(([^)]+)\)\s*$/);
  const raw = paren ? paren[1] : sig;
  return (
    raw
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toUpperCase()
      .replace(/[^A-Z0-9\-]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .slice(0, 24) || 'LOCAL'
  );
}

/**
 * Fallback inteligente cuando alguna llamada sólo envía texto plano/WhatsApp.
 */
export function buildFallbackDocFromText(
  text: string,
  title = 'Refacciones MD',
  userSignature = '',
  timestamp = new Date().toLocaleString('es-MX'),
): ShareDocPayload {
  const cleanLines = String(text || '')
    .split(/\r?\n/)
    .map((l) => l.replace(/\*/g, '').trim())
    .filter(Boolean);

  let docTitle = title;
  const meta: ShareMetaRow[] = [];
  const rows: string[][] = [];
  const notes: string[] = [];

  cleanLines.forEach((line, idx) => {
    if (idx === 0 && !line.includes(':') && line.length <= 70) {
      docTitle = line;
      return;
    }
    if (/^(precios calculados|las existencias|generado|act:)/i.test(line)) {
      notes.push(line);
      return;
    }
    const numbered = line.match(/^(\d+)\.\s+(.+)$/);
    if (numbered) {
      rows.push([numbered[1], numbered[2]]);
      return;
    }
    if (line.startsWith('•')) {
      rows.push(['•', line.slice(1).trim()]);
      return;
    }
    const kv = line.match(/^([^:]{2,36}):\s*(.+)$/);
    if (kv) {
      meta.push({label: kv[1].trim(), value: kv[2].trim()});
      return;
    }
    rows.push(['—', line]);
  });

  const hasRows = rows.length > 0;
  const fallbackCuenta = sanitizeFilename(title).toUpperCase().slice(0, 28) || 'GENERAL';
  return {
    title: docTitle,
    subtitle: 'Refacciones MD · Reporte Estructurado',
    filenameBase: `DOC_${fallbackCuenta}_${formatShortDateEs()}_MD_${extractUserToken(userSignature)}`,
    text,
    userSignature,
    timestamp,
    meta: meta.length ? meta : undefined,
    columns: hasRows
      ? [
          {header: '#', align: 'center', widthWeight: 10},
          {header: 'Detalle', align: 'left', widthWeight: 90},
        ]
      : undefined,
    rows: hasRows ? rows : undefined,
    note: notes.join(' · ') || undefined,
  };
}

function drawRoundedRect(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  w: number,
  h: number,
  r: number | [number, number, number, number],
) {
  const [tl, tr, br, bl] = Array.isArray(r) ? r : [r, r, r, r];
  ctx.beginPath();
  ctx.moveTo(x + tl, y);
  ctx.lineTo(x + w - tr, y);
  ctx.quadraticCurveTo(x + w, y, x + w, y + tr);
  ctx.lineTo(x + w, y + h - br);
  ctx.quadraticCurveTo(x + w, y + h, x + w - br, y + h);
  ctx.lineTo(x + bl, y + h);
  ctx.quadraticCurveTo(x, y + h, x, y + h - bl);
  ctx.lineTo(x, y + tl);
  ctx.quadraticCurveTo(x, y, x + tl, y);
  ctx.closePath();
}

function wrapCanvasText(ctx: CanvasRenderingContext2D, text: string, maxWidth: number): string[] {
  const rawParagraphs = String(text || '').split(/\r?\n/);
  const lines: string[] = [];

  for (const para of rawParagraphs) {
    const words = para.trim().split(/\s+/).filter(Boolean);
    if (!words.length) {
      lines.push('');
      continue;
    }
    let current = '';
    for (const word of words) {
      const candidate = current ? `${current} ${word}` : word;
      if (ctx.measureText(candidate).width <= maxWidth) {
        current = candidate;
      } else {
        if (current) lines.push(current);
        // Break extremely long unbroken tokens (e.g. long tracking numbers)
        if (ctx.measureText(word).width > maxWidth) {
          let chunk = '';
          for (const ch of word) {
            if (ctx.measureText(chunk + ch).width <= maxWidth) {
              chunk += ch;
            } else {
              if (chunk) lines.push(chunk);
              chunk = ch;
            }
          }
          current = chunk;
        } else {
          current = word;
        }
      }
    }
    if (current) lines.push(current);
  }
  return lines.length ? lines : [''];
}

/**
 * Renderiza una imagen PNG de alta resolución (2000px reales de ancho)
 * perfectamente cuadrada, con márgenes uniformes, tablas autoajustadas y tipografía nítida.
 */
export function renderSharePngDataUrl(doc: ShareDocPayload): {dataUrl: string; filename: string} {
  const W = 1000;
  const SCALE = 2; // 2000px retina output
  const OUTER_PAD = 28;
  const CARD_X = OUTER_PAD;
  const CARD_W = W - OUTER_PAD * 2; // 944
  const INNER_PAD = 28;
  const INNER_X = CARD_X + INNER_PAD; // 56
  const INNER_W = CARD_W - INNER_PAD * 2; // 888

  const measureCanvas = document.createElement('canvas');
  measureCanvas.width = W;
  measureCanvas.height = 100;
  const mctx = measureCanvas.getContext('2d')!;

  const FONT_HEAD = '"Barlow Semi Condensed", "Segoe UI", Arial, sans-serif';
  const FONT_BODY = '"Barlow", "Segoe UI", Arial, sans-serif';
  const FONT_MONO = 'ui-monospace, SFMono-Regular, Menlo, Consolas, monospace';

  // --- 1. Medir altura exacta de cada bloque ---
  mctx.font = `800 12.5px ${FONT_BODY}`;
  const badgeW = doc.badge ? Math.min(205, mctx.measureText(doc.badge).width + 26) : 0;
  const dateLabel = doc.reportDate ? `Fecha: ${doc.reportDate}` : '';
  const dateW = dateLabel ? Math.min(220, mctx.measureText(dateLabel).width + 26) : 0;
  const rightHeaderW = Math.max(badgeW, dateW);
  const titleMaxW = rightHeaderW > 0 ? INNER_W - 76 - rightHeaderW - 14 : INNER_W - 76;

  mctx.font = `800 26px ${FONT_HEAD}`;
  const titleLines = wrapCanvasText(mctx, doc.title, titleMaxW);
  mctx.font = `500 14px ${FONT_BODY}`;
  const subLines = doc.subtitle ? wrapCanvasText(mctx, doc.subtitle, titleMaxW) : [];
  const minHeaderH = doc.badge && doc.reportDate ? 106 : 98;
  const headerH = Math.max(minHeaderH, 34 + titleLines.length * 30 + (subLines.length ? subLines.length * 19 + 4 : 0) + 18);

  // Meta grid (2 columns)
  const metaRows = doc.meta || [];
  const metaPairs: [ShareMetaRow, ShareMetaRow | null][] = [];
  for (let i = 0; i < metaRows.length; i += 2) {
    metaPairs.push([metaRows[i], metaRows[i + 1] || null]);
  }
  const metaColW = (INNER_W - 44) / 2;
  const metaPairHeights = metaPairs.map(([a, b]) => {
    mctx.font = `700 14px ${FONT_BODY}`;
    const la = wrapCanvasText(mctx, a.value, metaColW);
    const lb = b ? wrapCanvasText(mctx, b.value, metaColW) : [];
    return 20 + Math.max(la.length, lb.length) * 19;
  });
  const metaBoxH = metaPairs.length ? 24 + metaPairHeights.reduce((s, h) => s + h, 0) + (metaPairs.length - 1) * 10 : 0;

  // KPI strip
  const kpis = doc.kpis || [];
  const kpiBoxH = kpis.length ? 76 : 0;

  // Table
  const cols = doc.columns || [];
  const rows = doc.rows || [];
  const totalWeight = cols.reduce((s, c) => s + (c.widthWeight || 1), 0) || 1;
  const colWidths = cols.map((c) => ((c.widthWeight || 1) / totalWeight) * INNER_W);

  const rowLayouts = rows.map((row) => {
    let maxLines = 1;
    const wrappedCells = cols.map((col, ci) => {
      const val = String(row[ci] ?? '');
      mctx.font = col.mono ? `700 13px ${FONT_MONO}` : `600 13.5px ${FONT_BODY}`;
      const lines = wrapCanvasText(mctx, val, Math.max(24, colWidths[ci] - 18));
      if (lines.length > maxLines) maxLines = lines.length;
      return lines;
    });
    const h = Math.max(38, maxLines * 18 + 18);
    return {wrappedCells, h};
  });

  const tblHeaderH = cols.length ? 38 : 0;
  const tblBodyH = rowLayouts.reduce((s, r) => s + r.h, 0);
  const totalBarH = doc.totalRow ? 46 : 0;
  const tableTotalH = cols.length ? tblHeaderH + tblBodyH + totalBarH : 0;

  // Note
  mctx.font = `600 12.5px ${FONT_BODY}`;
  const noteLines = doc.note ? wrapCanvasText(mctx, doc.note, INNER_W - 28) : [];
  const noteH = noteLines.length ? noteLines.length * 18 + 20 : 0;

  const footerH = 44;

  // Compute total card height cleanly
  let cardInnerCursor = headerH + 20;
  if (metaBoxH) cardInnerCursor += metaBoxH + 14;
  if (kpiBoxH) cardInnerCursor += kpiBoxH + 14;
  if (tableTotalH) cardInnerCursor += tableTotalH + 14;
  if (noteH) cardInnerCursor += noteH + 12;
  const cardH = cardInnerCursor + footerH + 10;
  const totalH = OUTER_PAD * 2 + cardH;

  // --- 2. Crear Canvas HD 2x ---
  const canvas = document.createElement('canvas');
  canvas.width = W * SCALE;
  canvas.height = totalH * SCALE;
  const ctx = canvas.getContext('2d')!;
  ctx.scale(SCALE, SCALE);

  // Outer background
  ctx.fillStyle = '#EEF2F7';
  ctx.fillRect(0, 0, W, totalH);

  // Subtle card drop shadow + main white card
  ctx.save();
  ctx.shadowColor = 'rgba(9, 30, 58, 0.12)';
  ctx.shadowBlur = 22;
  ctx.shadowOffsetY = 8;
  drawRoundedRect(ctx, CARD_X, OUTER_PAD, CARD_W, cardH, 20);
  ctx.fillStyle = '#FFFFFF';
  ctx.fill();
  ctx.restore();

  drawRoundedRect(ctx, CARD_X, OUTER_PAD, CARD_W, cardH, 20);
  ctx.strokeStyle = '#CBD5E1';
  ctx.lineWidth = 1.5;
  ctx.stroke();

  // --- 3. Header Navy ---
  const cardTop = OUTER_PAD;
  drawRoundedRect(ctx, CARD_X, cardTop, CARD_W, headerH, [20, 20, 0, 0]);
  ctx.fillStyle = '#091E3A';
  ctx.fill();

  // MD Gradient Badge
  const badgeX = INNER_X;
  const badgeY = cardTop + 22;
  const grad = ctx.createLinearGradient(badgeX, badgeY, badgeX + 54, badgeY + 54);
  grad.addColorStop(0, '#0B5ED7');
  grad.addColorStop(1, '#00B4D8');
  drawRoundedRect(ctx, badgeX, badgeY, 54, 54, 13);
  ctx.fillStyle = grad;
  ctx.fill();
  ctx.fillStyle = '#FFFFFF';
  ctx.font = `800 24px ${FONT_HEAD}`;
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.fillText('MD', badgeX + 27, badgeY + 28);

  // Header text
  ctx.textAlign = 'left';
  ctx.textBaseline = 'alphabetic';
  const textX = badgeX + 70;
  ctx.fillStyle = '#38BDF8';
  ctx.font = `800 12px ${FONT_BODY}`;
  ctx.fillText('REFACCIONES MD  ·  MD SUITE MCL V5.3', textX, cardTop + 32);

  ctx.fillStyle = '#FFFFFF';
  ctx.font = `800 26px ${FONT_HEAD}`;
  let ty = cardTop + 60;
  for (const tl of titleLines) {
    ctx.fillText(tl, textX, ty);
    ty += 30;
  }
  if (subLines.length) {
    ctx.fillStyle = '#CBD5E1';
    ctx.font = `500 14px ${FONT_BODY}`;
    for (const sl of subLines) {
      ctx.fillText(sl, textX, ty - 4);
      ty += 19;
    }
  }

  // Right status pill & report date pill in header (aligned beside title)
  if (doc.badge) {
    ctx.font = `800 12.5px ${FONT_BODY}`;
    const bw = Math.min(205, ctx.measureText(doc.badge).width + 26);
    const bx = CARD_X + CARD_W - INNER_PAD - bw;
    const by = doc.reportDate ? cardTop + 18 : cardTop + 24;
    const bh = doc.reportDate ? 26 : 30;
    drawRoundedRect(ctx, bx, by, bw, bh, bh / 2);
    ctx.fillStyle = 'rgba(56, 189, 248, 0.2)';
    ctx.fill();
    ctx.strokeStyle = 'rgba(56, 189, 248, 0.55)';
    ctx.lineWidth = 1;
    ctx.stroke();
    ctx.fillStyle = '#7DD3FC';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(doc.badge, bx + bw / 2, by + bh / 2 + 0.5);
    ctx.textBaseline = 'alphabetic';
  }
  if (doc.reportDate) {
    const dateTxt = `Fecha: ${doc.reportDate}`;
    ctx.font = `800 12.5px ${FONT_BODY}`;
    const dw = Math.min(220, ctx.measureText(dateTxt).width + 26);
    const dx = CARD_X + CARD_W - INNER_PAD - dw;
    const dy = doc.badge ? cardTop + 50 : cardTop + 40;
    const dh = 28;
    drawRoundedRect(ctx, dx, dy, dw, dh, 8);
    ctx.fillStyle = 'rgba(255, 255, 255, 0.13)';
    ctx.fill();
    ctx.strokeStyle = 'rgba(186, 230, 253, 0.55)';
    ctx.lineWidth = 1;
    ctx.stroke();
    ctx.fillStyle = '#FFFFFF';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(dateTxt, dx + dw / 2, dy + dh / 2 + 0.5);
    ctx.textBaseline = 'alphabetic';
  }

  let y = cardTop + headerH + 20;

  // --- 4. Meta Info Box ---
  if (metaBoxH) {
    drawRoundedRect(ctx, INNER_X, y, INNER_W, metaBoxH, 12);
    ctx.fillStyle = '#F6F8FB';
    ctx.fill();
    ctx.strokeStyle = '#D8E2EE';
    ctx.lineWidth = 1;
    ctx.stroke();

    // Left accent bar
    drawRoundedRect(ctx, INNER_X, y, 6, metaBoxH, [12, 0, 0, 12]);
    ctx.fillStyle = '#0B5ED7';
    ctx.fill();

    let my = y + 14;
    metaPairs.forEach(([a, b], idx) => {
      const drawMetaItem = (item: ShareMetaRow, ix: number) => {
        ctx.textAlign = 'left';
        ctx.fillStyle = '#5A6E89';
        ctx.font = `800 10.5px ${FONT_BODY}`;
        ctx.fillText(item.label.toUpperCase(), ix, my + 10);
        ctx.fillStyle = '#10223B';
        ctx.font = `700 14px ${FONT_BODY}`;
        const vLines = wrapCanvasText(ctx, item.value, metaColW);
        vLines.forEach((vl, li) => {
          ctx.fillText(vl, ix, my + 27 + li * 19);
        });
      };
      drawMetaItem(a, INNER_X + 18);
      if (b) drawMetaItem(b, INNER_X + 26 + metaColW);
      my += metaPairHeights[idx] + 10;
    });
    y += metaBoxH + 14;
  }

  // --- 5. KPI Cards ---
  if (kpis.length) {
    const gap = 12;
    const kw = (INNER_W - gap * (kpis.length - 1)) / kpis.length;
    kpis.forEach((k, i) => {
      const kx = INNER_X + i * (kw + gap);
      drawRoundedRect(ctx, kx, y, kw, kpiBoxH, 12);
      ctx.fillStyle = '#FFFFFF';
      ctx.fill();
      ctx.strokeStyle = '#D8E2EE';
      ctx.lineWidth = 1.2;
      ctx.stroke();

      const accent = TONE_HEX[k.tone || 'primary'];
      drawRoundedRect(ctx, kx, y, kw, 5, [12, 12, 0, 0]);
      ctx.fillStyle = accent;
      ctx.fill();

      ctx.textAlign = 'center';
      ctx.fillStyle = accent;
      ctx.font = `800 22px ${FONT_HEAD}`;
      ctx.fillText(k.value, kx + kw / 2, y + 40);
      ctx.fillStyle = '#5A6E89';
      ctx.font = `700 11.5px ${FONT_BODY}`;
      ctx.fillText(k.label.toUpperCase(), kx + kw / 2, y + 60);
    });
    y += kpiBoxH + 14;
  }

  // --- 6. Structured Table ---
  if (cols.length) {
    // Header row
    drawRoundedRect(ctx, INNER_X, y, INNER_W, tblHeaderH, [10, 10, 0, 0]);
    ctx.fillStyle = '#091E3A';
    ctx.fill();

    let cx = INNER_X;
    ctx.fillStyle = '#FFFFFF';
    ctx.font = `800 12px ${FONT_BODY}`;
    ctx.textBaseline = 'middle';
    cols.forEach((col, ci) => {
      const cw = colWidths[ci];
      const align = col.align || 'left';
      ctx.textAlign = align;
      const tx = align === 'right' ? cx + cw - 10 : align === 'center' ? cx + cw / 2 : cx + 10;
      ctx.fillText(col.header.toUpperCase(), tx, y + tblHeaderH / 2 + 1);
      cx += cw;
    });
    ctx.textBaseline = 'alphabetic';
    y += tblHeaderH;

    // Body rows
    rowLayouts.forEach((rl, ri) => {
      const bg = ri % 2 === 0 ? '#FFFFFF' : '#F8FAFC';
      ctx.fillStyle = bg;
      ctx.fillRect(INNER_X, y, INNER_W, rl.h);

      // Left + right + bottom hairline borders
      ctx.strokeStyle = '#E2E8F0';
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(INNER_X, y);
      ctx.lineTo(INNER_X, y + rl.h);
      ctx.moveTo(INNER_X + INNER_W, y);
      ctx.lineTo(INNER_X + INNER_W, y + rl.h);
      ctx.moveTo(INNER_X, y + rl.h);
      ctx.lineTo(INNER_X + INNER_W, y + rl.h);
      ctx.stroke();

      let rx = INNER_X;
      cols.forEach((col, ci) => {
        const cw = colWidths[ci];
        const align = col.align || 'left';
        const lines = rl.wrappedCells[ci];
        const valRaw = String(rows[ri][ci] ?? '');

        // Color coding for statuses
        let color = '#10223B';
        if (/disponible/i.test(valRaw) && !/no disponible/i.test(valRaw)) color = '#15803D';
        else if (/no disp/i.test(valRaw)) color = '#B45309';
        else if (/en ruta|entregada|documentado/i.test(valRaw)) color = '#0B5ED7';
        else if (col.mono) color = '#0847A6';

        ctx.fillStyle = color;
        ctx.font = col.mono ? `700 13px ${FONT_MONO}` : align === 'right' ? `700 13.5px ${FONT_BODY}` : `600 13.5px ${FONT_BODY}`;
        ctx.textAlign = align;
        const tx = align === 'right' ? rx + cw - 10 : align === 'center' ? rx + cw / 2 : rx + 10;
        const startY = y + (rl.h - (lines.length - 1) * 18) / 2 + 4;
        lines.forEach((ln, li) => {
          ctx.fillText(ln, tx, startY + li * 18);
        });
        rx += cw;
      });
      y += rl.h;
    });

    // Total Row
    if (doc.totalRow) {
      drawRoundedRect(ctx, INNER_X, y, INNER_W, totalBarH, [0, 0, 10, 10]);
      ctx.fillStyle = '#E0F2FE';
      ctx.fill();
      ctx.strokeStyle = '#93C5FD';
      ctx.lineWidth = 1;
      ctx.stroke();

      ctx.textBaseline = 'middle';
      ctx.fillStyle = '#091E3A';
      ctx.font = `800 14px ${FONT_BODY}`;
      ctx.textAlign = 'left';
      ctx.fillText(doc.totalRow.label.toUpperCase(), INNER_X + 14, y + totalBarH / 2 + 1);

      ctx.fillStyle = '#0847A6';
      ctx.font = `800 20px ${FONT_HEAD}`;
      ctx.textAlign = 'right';
      ctx.fillText(doc.totalRow.value, INNER_X + INNER_W - 14, y + totalBarH / 2 + 1);
      ctx.textBaseline = 'alphabetic';
      y += totalBarH;
    }
    y += 14;
  }

  // --- 7. Note ---
  if (noteH) {
    drawRoundedRect(ctx, INNER_X, y, INNER_W, noteH, 10);
    ctx.fillStyle = '#FEF3C7';
    ctx.fill();
    ctx.strokeStyle = '#FCD34D';
    ctx.lineWidth = 1;
    ctx.stroke();

    ctx.textAlign = 'left';
    ctx.fillStyle = '#92400E';
    ctx.font = `600 12.5px ${FONT_BODY}`;
    noteLines.forEach((nl, li) => {
      ctx.fillText(nl, INNER_X + 14, y + 21 + li * 18);
    });
    y += noteH + 12;
  }

  // --- 8. Footer ---
  ctx.strokeStyle = '#D8E2EE';
  ctx.lineWidth = 1;
  ctx.beginPath();
  ctx.moveTo(INNER_X, y + 4);
  ctx.lineTo(INNER_X + INNER_W, y + 4);
  ctx.stroke();

  ctx.textAlign = 'left';
  ctx.fillStyle = '#5A6E89';
  ctx.font = `600 11.5px ${FONT_BODY}`;
  const leftFooter = `Generado: ${doc.timestamp || new Date().toLocaleString('es-MX')}${doc.userSignature ? `  ·  Asesor: ${doc.userSignature}` : ''}`;
  ctx.fillText(leftFooter, INNER_X, y + 25);

  ctx.textAlign = 'right';
  ctx.font = `700 11.5px ${FONT_BODY}`;
  ctx.fillText('MD SUITE MCL V5.3 · Refacciones MD', INNER_X + INNER_W, y + 25);

  return {
    dataUrl: canvas.toDataURL('image/png', 1.0),
    filename: `${sanitizeFilename(doc.filenameBase)}.png`,
  };
}

/**
 * Genera un documento PDF profesional multipágina tamaño Carta (Letter)
 * con encabezado corporativo, tarjetas KPI, tablas autoajustadas y pies de página.
 */
export async function generateSharePdfBlob(doc: ShareDocPayload): Promise<{blob: Blob; filename: string}> {
  const {jsPDF} = await import('jspdf');
  const pdf = new jsPDF({orientation: 'portrait', unit: 'mm', format: 'letter'});
  const pageW = pdf.internal.pageSize.getWidth(); // 215.9
  const pageH = pdf.internal.pageSize.getHeight(); // 279.4
  const margin = 14;
  const contentW = pageW - margin * 2; // 187.9

  const drawFooterAllPages = () => {
    const totalPages = pdf.getNumberOfPages();
    for (let p = 1; p <= totalPages; p++) {
      pdf.setPage(p);
      pdf.setDrawColor(216, 226, 238);
      pdf.setLineWidth(0.3);
      pdf.line(margin, pageH - 14, pageW - margin, pageH - 14);
      pdf.setFont('helvetica', 'normal');
      pdf.setFontSize(8);
      pdf.setTextColor(90, 110, 137);
      const stamp = `Generado: ${doc.timestamp || new Date().toLocaleString('es-MX')}${doc.userSignature ? ` · ${doc.userSignature}` : ''}`;
      pdf.text(stamp, margin, pageH - 9);
      pdf.text(`Refacciones MD · Página ${p} de ${totalPages}`, pageW - margin, pageH - 9, {align: 'right'});
    }
  };

  // --- 1. Header Navy ---
  pdf.setFont('helvetica', 'bold');
  pdf.setFontSize(8);
  const pdfBadgeW = doc.badge ? Math.min(46, pdf.getTextWidth(doc.badge) + 8) : 0;
  const pdfDateTxt = doc.reportDate ? `Fecha: ${doc.reportDate}` : '';
  const pdfDateW = pdfDateTxt ? Math.min(52, pdf.getTextWidth(pdfDateTxt) + 8) : 0;
  const pdfRightW = Math.max(pdfBadgeW, pdfDateW);
  const maxHeaderTextW = pdfRightW > 0 ? contentW - 22 - pdfRightW - 5 : contentW - 22;

  pdf.setFont('helvetica', 'bold');
  pdf.setFontSize(13.5);
  const titleLines: string[] = pdf.splitTextToSize(doc.title, maxHeaderTextW);
  pdf.setFont('helvetica', 'normal');
  pdf.setFontSize(8.5);
  const subLines: string[] = doc.subtitle ? pdf.splitTextToSize(doc.subtitle, maxHeaderTextW) : [];
  const minPdfHeaderH = doc.badge && doc.reportDate ? 26 : 24;
  const headerH = Math.max(minPdfHeaderH, 10 + titleLines.length * 6 + subLines.length * 4.2 + 5);

  pdf.setFillColor(9, 30, 58); // #091E3A
  pdf.roundedRect(margin, margin, contentW, headerH, 3, 3, 'F');

  // MD Badge
  pdf.setFillColor(11, 94, 215);
  pdf.roundedRect(margin + 4.5, margin + 4.5, 13, 13, 2.5, 2.5, 'F');
  pdf.setTextColor(255, 255, 255);
  pdf.setFont('helvetica', 'bold');
  pdf.setFontSize(12);
  pdf.text('MD', margin + 11, margin + 12.6, {align: 'center'});

  const tx = margin + 21;
  pdf.setTextColor(56, 189, 248);
  pdf.setFont('helvetica', 'bold');
  pdf.setFontSize(7.5);
  pdf.text('REFACCIONES MD  ·  MD SUITE MCL V5.3', tx, margin + 7.5);

  pdf.setTextColor(255, 255, 255);
  pdf.setFont('helvetica', 'bold');
  pdf.setFontSize(13.5);
  let hy = margin + 13.5;
  for (const tl of titleLines) {
    pdf.text(tl, tx, hy);
    hy += 5.8;
  }
  if (subLines.length) {
    pdf.setTextColor(203, 213, 225);
    pdf.setFont('helvetica', 'normal');
    pdf.setFontSize(8.5);
    for (const sl of subLines) {
      pdf.text(sl, tx, hy - 0.5);
      hy += 4.2;
    }
  }

  if (doc.badge) {
    pdf.setFont('helvetica', 'bold');
    pdf.setFontSize(8);
    const bw = Math.min(46, pdf.getTextWidth(doc.badge) + 8);
    const bx = margin + contentW - bw - 4;
    const by = doc.reportDate ? margin + 4 : margin + 5;
    const bh = doc.reportDate ? 5.8 : 6.5;
    pdf.setFillColor(12, 49, 77);
    pdf.setDrawColor(56, 189, 248);
    pdf.roundedRect(bx, by, bw, bh, 2.8, 2.8, 'FD');
    pdf.setTextColor(125, 211, 252);
    pdf.text(doc.badge, bx + bw / 2, by + (doc.reportDate ? 4 : 4.4), {align: 'center'});
  }
  if (doc.reportDate) {
    const dateTxt = `Fecha: ${doc.reportDate}`;
    pdf.setFont('helvetica', 'bold');
    pdf.setFontSize(8);
    const dw = Math.min(52, pdf.getTextWidth(dateTxt) + 8);
    const dx = margin + contentW - dw - 4;
    const dy = doc.badge ? margin + 11.4 : margin + 5;
    const dh = 6.2;
    pdf.setFillColor(18, 53, 91);
    pdf.setDrawColor(186, 230, 253);
    pdf.roundedRect(dx, dy, dw, dh, 1.8, 1.8, 'FD');
    pdf.setTextColor(255, 255, 255);
    pdf.text(dateTxt, dx + dw / 2, dy + 4.3, {align: 'center'});
  }

  let y = margin + headerH + 4.5;

  // --- 2. Meta Info Grid ---
  const metaRows = doc.meta || [];
  if (metaRows.length) {
    const pairs: [ShareMetaRow, ShareMetaRow | null][] = [];
    for (let i = 0; i < metaRows.length; i += 2) {
      pairs.push([metaRows[i], metaRows[i + 1] || null]);
    }
    const colW = (contentW - 12) / 2;
    pdf.setFont('helvetica', 'bold');
    pdf.setFontSize(9);
    const pairHeights = pairs.map(([a, b]) => {
      const la = pdf.splitTextToSize(a.value, colW);
      const lb = b ? pdf.splitTextToSize(b.value, colW) : [];
      return 5 + Math.max(la.length, lb.length) * 4.2;
    });
    const boxH = 5 + pairHeights.reduce((s, h) => s + h, 0) + (pairs.length - 1) * 2.5;

    pdf.setFillColor(246, 248, 251);
    pdf.setDrawColor(216, 226, 238);
    pdf.roundedRect(margin, y, contentW, boxH, 2.5, 2.5, 'FD');
    pdf.setFillColor(11, 94, 215);
    pdf.rect(margin, y, 1.5, boxH, 'F');

    let my = y + 4.5;
    pairs.forEach(([a, b], idx) => {
      const drawMeta = (item: ShareMetaRow, ix: number) => {
        pdf.setTextColor(90, 110, 137);
        pdf.setFont('helvetica', 'bold');
        pdf.setFontSize(7);
        pdf.text(item.label.toUpperCase(), ix, my + 2);
        pdf.setTextColor(16, 34, 59);
        pdf.setFont('helvetica', 'bold');
        pdf.setFontSize(9);
        const lines = pdf.splitTextToSize(item.value, colW);
        lines.forEach((ln: string, li: number) => {
          pdf.text(ln, ix, my + 6.2 + li * 4.2);
        });
      };
      drawMeta(a, margin + 4.5);
      if (b) drawMeta(b, margin + 7.5 + colW);
      my += pairHeights[idx] + 2.5;
    });
    y += boxH + 4.5;
  }

  // --- 3. KPI Cards ---
  const kpis = doc.kpis || [];
  if (kpis.length) {
    const gap = 3;
    const kw = (contentW - gap * (kpis.length - 1)) / kpis.length;
    const kh = 17;
    kpis.forEach((k, i) => {
      const kx = margin + i * (kw + gap);
      pdf.setFillColor(255, 255, 255);
      pdf.setDrawColor(216, 226, 238);
      pdf.roundedRect(kx, y, kw, kh, 2.2, 2.2, 'FD');

      const hex = TONE_HEX[k.tone || 'primary'];
      const r = parseInt(hex.slice(1, 3), 16);
      const g = parseInt(hex.slice(3, 5), 16);
      const b = parseInt(hex.slice(5, 7), 16);
      pdf.setFillColor(r, g, b);
      pdf.rect(kx, y, kw, 1.3, 'F');

      pdf.setTextColor(r, g, b);
      pdf.setFont('helvetica', 'bold');
      pdf.setFontSize(11);
      pdf.text(k.value, kx + kw / 2, y + 9, {align: 'center'});

      pdf.setTextColor(90, 110, 137);
      pdf.setFont('helvetica', 'bold');
      pdf.setFontSize(7.2);
      pdf.text(k.label.toUpperCase(), kx + kw / 2, y + 14, {align: 'center'});
    });
    y += kh + 4.5;
  }

  // --- 4. Multi-page Structured Table ---
  const cols = doc.columns || [];
  const rows = doc.rows || [];
  if (cols.length) {
    const totalW = cols.reduce((s, c) => s + (c.widthWeight || 1), 0) || 1;
    const colWidths = cols.map((c) => ((c.widthWeight || 1) / totalW) * contentW);
    const tblHeaderH = 9;
    const bodyFontSize = cols.length >= 6 ? 8 : 8.5;
    const headFontSize = cols.length >= 6 ? 7.3 : 7.8;
    const cellPad = cols.length >= 6 ? 2 : 2.5;

    const drawContinuationHeader = () => {
      pdf.setFillColor(246, 248, 251);
      pdf.setDrawColor(216, 226, 238);
      pdf.roundedRect(margin, y, contentW, 8.5, 1.5, 1.5, 'FD');
      pdf.setFillColor(11, 94, 215);
      pdf.rect(margin, y, 1.5, 8.5, 'F');
      pdf.setTextColor(9, 30, 58);
      pdf.setFont('helvetica', 'bold');
      pdf.setFontSize(8.5);
      const contLeft = `${doc.title}${doc.subtitle ? ` · ${doc.subtitle}` : ''}`;
      pdf.text(contLeft.slice(0, 72), margin + 4, y + 5.5);
      if (doc.reportDate) {
        pdf.setTextColor(8, 71, 166);
        pdf.setFontSize(8);
        pdf.text(`Fecha: ${doc.reportDate}`, margin + contentW - 3, y + 5.5, {align: 'right'});
      }
      y += 10.5;
    };

    const drawTableHeader = () => {
      pdf.setFillColor(9, 30, 58);
      pdf.rect(margin, y, contentW, tblHeaderH, 'F');
      pdf.setTextColor(255, 255, 255);
      pdf.setFont('helvetica', 'bold');
      pdf.setFontSize(headFontSize);
      let cx = margin;
      cols.forEach((col, ci) => {
        const cw = colWidths[ci];
        const align = col.align || 'left';
        const tx = align === 'right' ? cx + cw - cellPad : align === 'center' ? cx + cw / 2 : cx + cellPad;
        pdf.text(col.header.toUpperCase(), tx, y + 5.8, {align});
        cx += cw;
      });
      y += tblHeaderH;
    };

    drawTableHeader();

    rows.forEach((row, ri) => {
      const wrappedCells = cols.map((col, ci) => {
        pdf.setFont(col.mono ? 'courier' : 'helvetica', col.mono || col.align === 'right' ? 'bold' : 'normal');
        pdf.setFontSize(bodyFontSize);
        return pdf.splitTextToSize(String(row[ci] ?? ''), Math.max(6, colWidths[ci] - cellPad * 2)) as string[];
      });
      const maxLines = wrappedCells.reduce((m, l) => Math.max(m, l.length), 1);
      const lineStep = bodyFontSize <= 8 ? 3.7 : 4;
      const rowH = Math.max(7.6, maxLines * lineStep + 3.4);

      if (y + rowH > pageH - 20) {
        pdf.addPage();
        y = margin;
        drawContinuationHeader();
        drawTableHeader();
      }

      if (ri % 2 === 1) {
        pdf.setFillColor(248, 250, 252);
        pdf.rect(margin, y, contentW, rowH, 'F');
      }
      pdf.setDrawColor(226, 232, 240);
      pdf.setLineWidth(0.22);
      pdf.rect(margin, y, contentW, rowH, 'S');

      let cx = margin;
      cols.forEach((col, ci) => {
        const cw = colWidths[ci];
        if (ci > 0) {
          pdf.setDrawColor(235, 240, 247);
          pdf.line(cx, y, cx, y + rowH);
        }
        const align = col.align || 'left';
        const lines = wrappedCells[ci];
        const valRaw = String(row[ci] ?? '');

        if (/disponible/i.test(valRaw) && !/no disponible/i.test(valRaw)) pdf.setTextColor(21, 128, 61);
        else if (/no disp/i.test(valRaw)) pdf.setTextColor(180, 83, 9);
        else if (/en ruta|entregada|documentado/i.test(valRaw)) pdf.setTextColor(11, 94, 215);
        else if (col.mono) pdf.setTextColor(8, 71, 166);
        else pdf.setTextColor(16, 34, 59);

        pdf.setFont(col.mono ? 'courier' : 'helvetica', col.mono || col.align === 'right' ? 'bold' : 'normal');
        pdf.setFontSize(bodyFontSize);
        const tx = align === 'right' ? cx + cw - cellPad : align === 'center' ? cx + cw / 2 : cx + cellPad;
        const startY = y + (rowH - (lines.length - 1) * lineStep) / 2 + 1.1;
        lines.forEach((ln, li) => {
          pdf.text(ln, tx, startY + li * lineStep, {align});
        });
        cx += cw;
      });
      y += rowH;
    });

    if (doc.totalRow) {
      const totalH = 10;
      if (y + totalH > pageH - 20) {
        pdf.addPage();
        y = margin;
      }
      pdf.setFillColor(224, 242, 254);
      pdf.setDrawColor(147, 197, 253);
      pdf.rect(margin, y, contentW, totalH, 'FD');
      pdf.setTextColor(9, 30, 58);
      pdf.setFont('helvetica', 'bold');
      pdf.setFontSize(9.5);
      pdf.text(doc.totalRow.label.toUpperCase(), margin + 3.5, y + 6.4);
      pdf.setTextColor(8, 71, 166);
      pdf.setFontSize(11.5);
      pdf.text(doc.totalRow.value, margin + contentW - 3.5, y + 6.6, {align: 'right'});
      y += totalH;
    }
    y += 4.5;
  }

  // --- 5. Note ---
  if (doc.note) {
    pdf.setFont('helvetica', 'normal');
    pdf.setFontSize(8);
    const noteLines = pdf.splitTextToSize(doc.note, contentW - 8) as string[];
    const noteH = noteLines.length * 3.8 + 5;
    if (y + noteH > pageH - 20) {
      pdf.addPage();
      y = margin;
    }
    pdf.setFillColor(254, 243, 199);
    pdf.setDrawColor(252, 211, 77);
    pdf.roundedRect(margin, y, contentW, noteH, 2, 2, 'FD');
    pdf.setTextColor(146, 64, 14);
    noteLines.forEach((nl, li) => {
      pdf.text(nl, margin + 4, y + 4.6 + li * 3.8);
    });
  }

  drawFooterAllPages();

  return {
    blob: pdf.output('blob'),
    filename: `${sanitizeFilename(doc.filenameBase)}.pdf`,
  };
}

export function generateShareExcelBlob(doc: ShareDocPayload, xlsxLib: any): {blob: Blob; filename: string} | null {
  if (!xlsxLib || !doc.excelSheets || !doc.excelSheets.length) return null;
  const wb = xlsxLib.utils.book_new();
  doc.excelSheets.forEach((sheet, idx) => {
    const ws = xlsxLib.utils.aoa_to_sheet(sheet.rows);
    const colCount = sheet.rows.reduce((m, r) => Math.max(m, r.length), 0);
    const colsMeta = Array.from({length: colCount}, (_, ci) => {
      let maxLen = 10;
      sheet.rows.forEach((r) => {
        const len = String(r[ci] ?? '').length;
        if (len > maxLen) maxLen = len;
      });
      return {wch: Math.min(44, maxLen + 3)};
    });
    ws['!cols'] = colsMeta;
    const safeSheetName =
      String(sheet.name || `Hoja_${idx + 1}`)
        .replace(/[\\\/?*\[\]:]/g, '_')
        .slice(0, 31) || `Hoja_${idx + 1}`;
    xlsxLib.utils.book_append_sheet(wb, ws, safeSheetName);
  });
  const out = xlsxLib.write(wb, {bookType: 'xlsx', type: 'array'});
  const blob = new Blob([out], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  return {
    blob,
    filename: `${sanitizeFilename(doc.filenameBase)}.xlsx`,
  };
}

function arrayBufferToBase64(buf: ArrayBuffer): string {
  const bytes = new Uint8Array(buf);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

async function blobToBase64(blob: Blob): Promise<string> {
  return arrayBufferToBase64(await blob.arrayBuffer());
}

function isShareCanceledError(err: any): boolean {
  const name = String(err?.name || '');
  const msg = String(err?.message || err || '');
  return name === 'AbortError' || /cancel/i.test(msg);
}

function triggerBrowserDownload(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.rel = 'noopener';
  a.style.display = 'none';
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => {
    try {
      URL.revokeObjectURL(url);
    } catch (_) {}
  }, 60000);
}

export function dataUrlToFileSync(dataUrl: string, filename: string, mime = 'image/png'): File {
  const parts = String(dataUrl || '').split(',');
  const b64 = parts[1] || '';
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    bytes[i] = bin.charCodeAt(i);
  }
  return new File([bytes], filename, {type: mime});
}

export async function shareFileWithFallback(
  file: File,
  title: string,
  fallbackToast: (msg: string) => void,
): Promise<void> {
  if (Capacitor.isNativePlatform()) {
    try {
      const base64 = await blobToBase64(file);
      const written = await Filesystem.writeFile({
        path: file.name,
        data: base64,
        directory: Directory.Cache,
        recursive: true,
      });
      await Share.share({
        title,
        dialogTitle: `Compartir ${file.name}`,
        files: [written.uri],
      });
      return;
    } catch (e: any) {
      if (isShareCanceledError(e)) return;
      fallbackToast(`No se pudo abrir el menú de envío (${e?.message || 'error nativo'})`);
      return;
    }
  }

  const nav = navigator as Navigator & {canShare?: (data: ShareData) => boolean};
  if (nav.share && (!nav.canShare || nav.canShare({files: [file]}))) {
    try {
      await nav.share({title, files: [file]});
      return;
    } catch (e: any) {
      if (isShareCanceledError(e)) return;
    }
  }
  triggerBrowserDownload(file, file.name);
  fallbackToast(`${file.name} descargado — listo para enviar`);
}

export async function downloadBlobUniversal(
  blob: Blob,
  filename: string,
  title: string,
  feedbackToast: (msg: string) => void,
): Promise<void> {
  if (Capacitor.isNativePlatform()) {
    try {
      const base64 = await blobToBase64(blob);
      try {
        await Filesystem.writeFile({
          path: `RefaccionesMD/${filename}`,
          data: base64,
          directory: Directory.Documents,
          recursive: true,
        });
        feedbackToast(`Guardado en Documentos/RefaccionesMD/${filename}`);
        return;
      } catch {
        const cached = await Filesystem.writeFile({
          path: filename,
          data: base64,
          directory: Directory.Cache,
          recursive: true,
        });
        await Share.share({
          title,
          dialogTitle: `Guardar ${filename}`,
          files: [cached.uri],
        });
        return;
      }
    } catch (e: any) {
      if (isShareCanceledError(e)) return;
      feedbackToast(`No se pudo guardar ${filename}: ${e?.message || 'error'}`);
      return;
    }
  }

  triggerBrowserDownload(blob, filename);
  feedbackToast(`${filename} descargado`);
}

export async function shareTextWithFallback(
  text: string,
  title: string,
  feedbackToast: (msg: string) => void,
): Promise<void> {
  try {
    if (navigator.clipboard) await navigator.clipboard.writeText(text);
  } catch (_) {}

  if (Capacitor.isNativePlatform()) {
    try {
      await Share.share({
        title,
        text,
        dialogTitle: 'Compartir texto',
      });
      return;
    } catch (e: any) {
      if (isShareCanceledError(e)) return;
    }
  }

  if (navigator.share) {
    try {
      await navigator.share({title, text});
      return;
    } catch (e: any) {
      if (isShareCanceledError(e)) return;
    }
  }
  feedbackToast('Texto copiado al portapapeles (listo para pegar en WhatsApp/Correo)');
}

function triggerHiddenLink(href: string, targetBlank = false) {
  const a = document.createElement('a');
  a.href = href;
  if (targetBlank) {
    a.target = '_blank';
    a.rel = 'noopener noreferrer';
  }
  a.style.display = 'none';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
}

function execDomHtmlCopy(html: string): boolean {
  try {
    const holder = document.createElement('div');
    holder.setAttribute('contenteditable', 'true');
    holder.style.position = 'fixed';
    holder.style.left = '-9999px';
    holder.style.top = '0';
    holder.style.opacity = '0';
    holder.style.pointerEvents = 'none';
    holder.style.background = '#ffffff';
    holder.style.color = '#10223B';
    holder.style.fontFamily = 'Arial, sans-serif';
    holder.innerHTML = html;
    document.body.appendChild(holder);

    const sel = window.getSelection();
    const prevRanges: Range[] = [];
    if (sel) {
      for (let i = 0; i < sel.rangeCount; i++) prevRanges.push(sel.getRangeAt(i));
      sel.removeAllRanges();
      const range = document.createRange();
      range.selectNodeContents(holder);
      sel.addRange(range);
    }

    const ok = typeof document.execCommand === 'function' ? document.execCommand('copy') : false;

    if (sel) {
      sel.removeAllRanges();
      for (const r of prevRanges) {
        try {
          sel.addRange(r);
        } catch (_) {}
      }
    }
    document.body.removeChild(holder);
    return !!ok;
  } catch (_) {
    return false;
  }
}

export async function copyRichHtmlToClipboard(html: string, plain: string): Promise<'html' | 'plain' | false> {
  const cleanHtml = String(html || '').trim();
  const cleanPlain = String(plain || '');
  if (!cleanHtml) {
    try {
      if (navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(cleanPlain);
        return 'plain';
      }
    } catch (_) {}
    return false;
  }

  const fragmentHtml = cleanHtml.includes('<!--StartFragment-->')
    ? cleanHtml
    : `<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><!--StartFragment-->${cleanHtml}<!--EndFragment--></body></html>`;
  const isAndroid = /android/i.test(navigator.userAgent || '');

  if (isAndroid && execDomHtmlCopy(cleanHtml)) {
    return 'html';
  }

  try {
    if (navigator.clipboard && (window as any).ClipboardItem) {
      const CItem = (window as any).ClipboardItem;
      await navigator.clipboard.write([
        new CItem({
          'text/html': new Blob([fragmentHtml], {type: 'text/html'}),
          'text/plain': new Blob([cleanPlain], {type: 'text/plain'}),
        }),
      ]);
      return 'html';
    }
  } catch (_) {}

  if (!isAndroid && execDomHtmlCopy(cleanHtml)) {
    return 'html';
  }

  try {
    if (navigator.clipboard?.writeText) {
      await navigator.clipboard.writeText(cleanPlain);
      return 'plain';
    }
  } catch (_) {}
  return false;
}

export async function openOutlookCompose(options: {
  subject: string;
  plainBody: string;
  htmlBody?: string;
  clipboardPlain?: string;
  clipboardHtml?: string;
  attachmentFile?: File;
  preferHtmlIntent?: boolean;
  webTarget?: 'office' | 'live' | 'share';
  feedbackToast: (msg: string) => void;
}): Promise<void> {
  const {
    subject,
    plainBody,
    htmlBody = '',
    clipboardPlain = plainBody,
    clipboardHtml = htmlBody,
    attachmentFile,
    preferHtmlIntent = false,
    webTarget = 'office',
    feedbackToast,
  } = options;

  if (Capacitor.isNativePlatform() && Capacitor.getPlatform() === 'android') {
    let fileUri = '';
    if (attachmentFile) {
      try {
        const base64 = await blobToBase64(attachmentFile);
        const written = await Filesystem.writeFile({
          path: attachmentFile.name,
          data: base64,
          directory: Directory.Cache,
          recursive: true,
        });
        fileUri = written.uri;
      } catch (err: any) {
        feedbackToast(`No se pudo preparar el archivo adjunto: ${err?.message || 'error'}`);
        return;
      }
    }

    try {
      const res = await OutlookMailer.openOutlook({
        subject,
        plainBody,
        htmlBody,
        clipboardPlain,
        clipboardHtml,
        fileUri,
        preferHtmlIntent,
      });
      if (res?.opened) {
        if (res.mode === 'attachment') {
          feedbackToast('Microsoft Outlook abierto con el mensaje y la tabla adjunta');
        } else if (res.copiedClipboard) {
          feedbackToast('Microsoft Outlook abierto · Si la tabla no aparece sola, mantén presionado y toca Pegar');
        } else {
          feedbackToast('Microsoft Outlook abierto');
        }
        return;
      }
      if (res && res.installed === false) {
        if (attachmentFile) {
          await shareFileWithFallback(attachmentFile, subject, feedbackToast);
          return;
        }
        const outlookWebUrl = `https://outlook.office.com/mail/deeplink/compose?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(plainBody)}`;
        triggerHiddenLink(outlookWebUrl, true);
        feedbackToast('No se detectó Outlook instalado · Abriendo Outlook Web');
        return;
      }
    } catch (_) {
      // Fallback below if native plugin call fails
    }
  }

  const copiedMode = await copyRichHtmlToClipboard(clipboardHtml, clipboardPlain);
  const copiedWeb = copiedMode !== false;

  if (attachmentFile) {
    await shareFileWithFallback(attachmentFile, subject, feedbackToast);
    return;
  }

  const ua = navigator.userAgent || '';
  const safeBody = encodeURIComponent(plainBody).length > 1650 ? plainBody.slice(0, 900) : plainBody;
  const outlookOfficeUrl = `https://outlook.office.com/mail/deeplink/compose?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(safeBody)}`;
  const outlookLiveUrl = `https://outlook.live.com/mail/0/deeplink/compose?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(safeBody)}`;
  const outlookWebUrl = webTarget === 'live' ? outlookLiveUrl : outlookOfficeUrl;

  if (/android/i.test(ua)) {
    if (webTarget === 'share') {
      await shareTextWithFallback(plainBody, subject, feedbackToast);
      return;
    }
    const androidSchemeUrl = `ms-outlook://emails/new?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(safeBody)}`;
    const isFirefoxAndroid = /firefox/i.test(ua);
    const androidTarget = isFirefoxAndroid
      ? androidSchemeUrl
      : `intent://emails/new?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(safeBody)}#Intent;scheme=ms-outlook;S.browser_fallback_url=${encodeURIComponent(outlookWebUrl)};end;`;
    triggerHiddenLink(androidTarget);
    feedbackToast(
      copiedWeb
        ? 'Abriendo Microsoft Outlook · Toca Pegar debajo del texto para insertar la tabla'
        : 'Abriendo Microsoft Outlook',
    );
    return;
  }

  if (/iPad|iPhone|iPod/i.test(ua)) {
    if (webTarget === 'share') {
      await shareTextWithFallback(plainBody, subject, feedbackToast);
      return;
    }
    const iosUrl = `ms-outlook://compose?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(safeBody)}`;
    triggerHiddenLink(iosUrl);
    feedbackToast(
      copiedWeb
        ? 'Abriendo Microsoft Outlook · Toca Pegar debajo del texto para insertar la tabla'
        : 'Abriendo Microsoft Outlook',
    );
    return;
  }

  if (webTarget === 'share') {
    triggerHiddenLink(`mailto:?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(safeBody)}`);
    feedbackToast(
      copiedWeb
        ? 'Abriendo correo del equipo · Tabla HTML copiada (Ctrl+V para pegar con formato)'
        : 'Abriendo aplicación de correo',
    );
    return;
  }

  triggerHiddenLink(outlookWebUrl, true);
  feedbackToast(
    copiedWeb
      ? 'Abriendo Outlook Web · Tabla HTML copiada (Ctrl+V para pegar con formato)'
      : 'Abriendo Outlook Web',
  );
}

export async function updateAndroidVentasWidget(payload: {
  facturado: string;
  objetivo: string;
  avancePct: number;
  reportDate: string;
}): Promise<void> {
  if (!Capacitor.isNativePlatform() || Capacitor.getPlatform() !== 'android') return;
  try {
    await WidgetBridge.updateVentasWidget(payload);
  } catch {
    // Web/plugin fallback safe no-op
  }
}

export async function syncAndroidExpressInventory(
  items: [string, string, number][],
  updatedStamp: string,
): Promise<void> {
  if (!Capacitor.isNativePlatform() || Capacitor.getPlatform() !== 'android') return;
  try {
    await WidgetBridge.syncExpressInventory({items, updatedStamp});
  } catch {
    // Web/plugin fallback safe no-op
  }
}

export async function consumeAndroidWidgetAction(): Promise<{tab: string; sub: string; query: string}> {
  if (!Capacitor.isNativePlatform() || Capacitor.getPlatform() !== 'android') {
    return {tab: '', sub: '', query: ''};
  }
  try {
    const res = await WidgetBridge.consumePendingAction();
    return {
      tab: String(res?.tab || '').trim().toLowerCase(),
      sub: String(res?.sub || '').trim().toUpperCase(),
      query: String(res?.query || '').trim().toUpperCase(),
    };
  } catch {
    return {tab: '', sub: '', query: ''};
  }
}

