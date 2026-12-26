import { jsPDF } from 'jspdf';
import { DoorOrder } from '../types';
import {
  calculateOrder,
  formatIqd,
  formatUsd,
  getOrderProducedTotals,
} from './calculations';

function loadImageElement(src: string): Promise<HTMLImageElement | null> {
  return new Promise((resolve) => {
    if (!src) {
      resolve(null);
      return;
    }
    const img = new Image();
    if (!src.startsWith('data:')) {
      img.crossOrigin = 'anonymous';
    }
    img.onload = () => resolve(img);
    img.onerror = () => resolve(null);
    img.src = src;
  });
}

function wrapArabicText(
  ctx: CanvasRenderingContext2D,
  text: string,
  maxWidth: number
): string[] {
  const clean = String(text || '').trim();
  if (!clean) return ['—'];
  const paragraphs = clean.split(/\r?\n/);
  const lines: string[] = [];
  for (const para of paragraphs) {
    const words = para.split(/\s+/).filter(Boolean);
    if (words.length === 0) {
      lines.push('');
      continue;
    }
    let current = words[0];
    for (let i = 1; i < words.length; i++) {
      const candidate = `${current} ${words[i]}`;
      if (ctx.measureText(candidate).width <= maxWidth) {
        current = candidate;
      } else {
        lines.push(current);
        current = words[i];
      }
    }
    lines.push(current);
  }
  return lines;
}

function drawRoundedRect(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  w: number,
  h: number,
  r: number,
  fill?: string,
  stroke?: string,
  lineWidth = 2
): void {
  ctx.beginPath();
  ctx.roundRect(x, y, w, h, r);
  if (fill) {
    ctx.fillStyle = fill;
    ctx.fill();
  }
  if (stroke) {
    ctx.strokeStyle = stroke;
    ctx.lineWidth = lineWidth;
    ctx.stroke();
  }
}

export async function generateOrderPdfBlob(
  order: DoorOrder,
  mode: 'customer' | 'production',
  canFinance = true
): Promise<{ blob: Blob; filename: string }> {
  if (document.fonts?.ready) {
    try {
      await document.fonts.ready;
    } catch {
      // proceed even if font API rejects
    }
  }

  const effectiveMode: 'customer' | 'production' =
    mode === 'customer' && canFinance ? 'customer' : 'production';

  const calc = calculateOrder(order);
  const prod = getOrderProducedTotals(order);
  const deliveryLogs = order.deliveryLogs ?? [];
  const paymentLogs = order.paymentLogs ?? [];

  let lastReceiver = '';
  for (const log of deliveryLogs) {
    const nm = (log.receiverName || '').trim();
    if (nm) lastReceiver = nm;
  }
  const receiverDisplay = lastReceiver || (order.receiverName || '').trim() || '—';

  const W = 1240;
  const H = 1754;
  const M = 56;
  const FONT = '"IBM Plex Sans Arabic", Tahoma, Arial, sans-serif';
  const doorImg = order.doorImage ? await loadImageElement(order.doorImage) : null;

  const makePage = () => {
    const canvas = document.createElement('canvas');
    canvas.width = W;
    canvas.height = H;
    const ctx = canvas.getContext('2d')!;
    ctx.direction = 'rtl';
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, W, H);
    return { canvas, ctx };
  };

  const pages: HTMLCanvasElement[] = [];
  const p1 = makePage();
  pages.push(p1.canvas);
  let ctx = p1.ctx;

  // Header Banner
  drawRoundedRect(ctx, M, 48, W - M * 2, 136, 16, '#0F172A');
  ctx.fillStyle = '#FFFFFF';
  ctx.textAlign = 'right';
  ctx.font = `700 36px ${FONT}`;
  ctx.fillText('عطاء الوارث لصناعة الأبواب', W - M - 28, 102);

  ctx.fillStyle = '#99F6E4';
  ctx.font = `600 22px ${FONT}`;
  ctx.fillText(
    effectiveMode === 'customer'
      ? 'كشف حساب وفاتورة طلب عميل'
      : 'استمارة أمر عمل وتصنيع (نسخة الورشة)',
    W - M - 28,
    144
  );

  // Order badge on top-left inside header
  drawRoundedRect(ctx, M + 24, 68, 290, 96, 12, '#1E293B', '#334155', 1.5);
  ctx.fillStyle = '#FFFFFF';
  ctx.textAlign = 'left';
  ctx.font = `700 28px ${FONT}`;
  ctx.fillText(`طلب #${order.orderNumber || '—'}`, M + 42, 104);
  ctx.fillStyle = '#CBD5E1';
  ctx.font = `500 18px ${FONT}`;
  ctx.fillText(`ت.الطلب: ${order.orderDate || '—'}`, M + 42, 132);
  ctx.fillText(`ت.التسليم: ${order.deliveryDate || '—'}`, M + 42, 156);

  let y = 212;

  // Customer & Meta Box
  drawRoundedRect(ctx, M, y, W - M * 2, 128, 14, '#F8FAFC', '#CBD5E1', 1.5);
  const colW = (W - M * 2) / 4;
  const metaFields: [string, string][] = [
    ['اسم العميل', order.customerName || '—'],
    ['رقم الهاتف', order.phone || '—'],
    ['المحافظة', order.governorate || '—'],
    ['حالة الاستلام / المستلم', `${order.deliveryStatus}${receiverDisplay !== '—' ? ` · ${receiverDisplay}` : ''}`],
  ];
  metaFields.forEach(([lbl, val], idx) => {
    const cx = W - M - idx * colW - 20;
    ctx.textAlign = 'right';
    ctx.fillStyle = '#64748B';
    ctx.font = `600 18px ${FONT}`;
    ctx.fillText(lbl, cx, y + 42);
    ctx.fillStyle = '#0F172A';
    ctx.font = `700 23px ${FONT}`;
    const trimmed = val.length > 22 ? `${val.slice(0, 21)}…` : val;
    ctx.fillText(trimmed, cx, y + 84);
  });

  y += 150;

  // Specifications Grid (6 specs)
  drawRoundedRect(ctx, M, y, W - M * 2, 112, 14, '#FFFFFF', '#CBD5E1', 1.5);
  const specW = (W - M * 2) / 6;
  const specs: [string, string][] = [
    ['القياس', order.size || '—'],
    ['الموديل', order.model || '—'],
    ['اللون', order.color || '—'],
    ['طول الجرجوبة', order.jarjoobaLength || '—'],
    ['طول الكفرات', order.coversLength || '—'],
    ['عرض الجرجوبة', order.jarjoobaWidth || '—'],
  ];
  specs.forEach(([lbl, val], idx) => {
    const sx = W - M - idx * specW - 18;
    ctx.textAlign = 'right';
    ctx.fillStyle = '#64748B';
    ctx.font = `600 17px ${FONT}`;
    ctx.fillText(lbl, sx, y + 38);
    ctx.fillStyle = '#0F172A';
    ctx.font = `700 22px ${FONT}`;
    const trimmed = val.length > 14 ? `${val.slice(0, 13)}…` : val;
    ctx.fillText(trimmed, sx, y + 78);
  });

  y += 136;

  // Items Table
  const tableW = W - M * 2;
  const rowH = 56;
  const headers =
    effectiveMode === 'customer'
      ? ['الصنف', 'المطلوب', 'المنتج', 'المستلم', 'سعر الوحدة ($)', 'الإجمالي ($)']
      : ['الصنف', 'المطلوب', 'المنتج', 'المستلم فعلياً', 'المتبقي للاستلام'];
  const colWidths =
    effectiveMode === 'customer'
      ? [tableW * 0.28, tableW * 0.12, tableW * 0.12, tableW * 0.12, tableW * 0.18, tableW * 0.18]
      : [tableW * 0.34, tableW * 0.16, tableW * 0.16, tableW * 0.17, tableW * 0.17];

  const rowsData: string[][] =
    effectiveMode === 'customer'
      ? [
          ['الأبواب', String(order.doorsCount), String(prod.doors), String(order.deliveredDoors), `$${formatUsd(order.doorPriceUsd)}`, `$${formatUsd(calc.doorsSubtotalUsd)}`],
          ['الجراجيب', String(order.jarjoobaCount), String(prod.jarjooba), String(order.deliveredJarjooba), `$${formatUsd(order.jarjoobaPriceUsd)}`, `$${formatUsd(calc.jarjoobaSubtotalUsd)}`],
          ['الكفرات', String(order.coversCount), String(prod.covers), String(order.deliveredCovers), `$${formatUsd(order.coversPriceUsd)}`, `$${formatUsd(calc.coversSubtotalUsd)}`],
          [`الكيلون (${order.lockType || '—'})`, String(order.lockCount), '—', '—', `$${formatUsd(order.lockPriceUsd)}`, `$${formatUsd(calc.lockSubtotalUsd)}`],
        ]
      : [
          ['الأبواب', String(order.doorsCount), String(prod.doors), String(order.deliveredDoors), String(Math.max(0, order.doorsCount - order.deliveredDoors))],
          ['الجراجيب', String(order.jarjoobaCount), String(prod.jarjooba), String(order.deliveredJarjooba), String(Math.max(0, order.jarjoobaCount - order.deliveredJarjooba))],
          ['الكفرات', String(order.coversCount), String(prod.covers), String(order.deliveredCovers), String(Math.max(0, order.coversCount - order.deliveredCovers))],
          [`الكيلون (${order.lockType || '—'})`, String(order.lockCount), '—', '—', '—'],
        ];

  // Header row
  drawRoundedRect(ctx, M, y, tableW, rowH, 10, '#E2E8F0', '#94A3B8', 1.5);
  let rx = W - M;
  headers.forEach((h, idx) => {
    const cw = colWidths[idx];
    ctx.fillStyle = '#0F172A';
    ctx.font = `700 20px ${FONT}`;
    ctx.textAlign = idx === 0 ? 'right' : 'center';
    const tx = idx === 0 ? rx - 18 : rx - cw / 2;
    ctx.fillText(h, tx, y + 36);
    rx -= cw;
  });
  y += rowH;

  rowsData.forEach((rVals, rIdx) => {
    drawRoundedRect(
      ctx,
      M,
      y,
      tableW,
      rowH,
      0,
      rIdx % 2 === 0 ? '#FFFFFF' : '#F8FAFC',
      '#CBD5E1',
      1
    );
    let cx = W - M;
    rVals.forEach((cell, cIdx) => {
      const cw = colWidths[cIdx];
      ctx.fillStyle = cIdx === 0 || cIdx === rVals.length - 1 ? '#0F172A' : '#334155';
      ctx.font = cIdx === 0 || cIdx === rVals.length - 1 ? `700 20px ${FONT}` : `600 20px ${FONT}`;
      ctx.textAlign = cIdx === 0 ? 'right' : 'center';
      const tx = cIdx === 0 ? cx - 18 : cx - cw / 2;
      ctx.fillText(cell, tx, y + 36);
      cx -= cw;
    });
    y += rowH;
  });

  y += 28;

  // Middle Section: Finance Box (or Workshop Notes) + Door Image
  const hasImg = Boolean(doorImg);
  const imgBoxW = 330;
  const infoBoxW = hasImg ? tableW - imgBoxW - 24 : tableW;
  const midH = effectiveMode === 'customer' ? 270 : 290;

  if (effectiveMode === 'customer') {
    drawRoundedRect(ctx, W - M - infoBoxW, y, infoBoxW, midH, 14, '#F8FAFC', '#0F766E', 2);
    const finCards: [string, string, string][] = [
      ['المبلغ الكلي ($)', `$${formatUsd(calc.totalUsd)}`, '#0F172A'],
      ['إجمالي المدفوع / العربون ($)', `$${formatUsd(calc.depositUsd)}`, '#047857'],
      ['المتبقي ($)', `$${formatUsd(calc.remainingUsd)}`, '#BE123C'],
    ];
    const fw = infoBoxW / 3;
    finCards.forEach(([lbl, val, color], idx) => {
      const fx = W - M - idx * fw - 22;
      const fy = y + 86;
      ctx.textAlign = 'right';
      ctx.fillStyle = '#475569';
      ctx.font = `600 18px ${FONT}`;
      ctx.fillText(lbl, fx, fy);
      ctx.fillStyle = color;
      ctx.font = `700 32px ${FONT}`;
      ctx.fillText(val, fx, fy + 46);
    });
    ctx.textAlign = 'right';
    ctx.fillStyle = '#475569';
    ctx.font = `600 18px ${FONT}`;
    const noteText = `ملاحظات: ${order.notes || 'لا توجد ملاحظات'}`;
    ctx.fillText(noteText.slice(0, 72), W - M - 22, y + midH - 22);
  } else {
    drawRoundedRect(ctx, W - M - infoBoxW, y, infoBoxW, midH, 14, '#FFFBEB', '#D97706', 2);
    ctx.textAlign = 'right';
    ctx.fillStyle = '#92400E';
    ctx.font = `700 24px ${FONT}`;
    ctx.fillText('تفاصيل وملاحظات الورشة للتصنيع', W - M - 22, y + 44);
    ctx.fillStyle = '#0F172A';
    ctx.font = `600 22px ${FONT}`;
    const wrapped = wrapArabicText(ctx, order.notes || 'لا توجد ملاحظات إضافية.', infoBoxW - 44);
    wrapped.slice(0, 6).forEach((ln, idx) => {
      ctx.fillText(ln, W - M - 22, y + 88 + idx * 34);
    });
  }

  if (hasImg && doorImg) {
    drawRoundedRect(ctx, M, y, imgBoxW, midH, 14, '#FFFFFF', '#CBD5E1', 1.5);
    const pad = 16;
    const maxW = imgBoxW - pad * 2;
    const maxH = midH - pad * 2 - 28;
    const scale = Math.min(maxW / doorImg.width, maxH / doorImg.height);
    const dw = doorImg.width * scale;
    const dh = doorImg.height * scale;
    ctx.drawImage(
      doorImg,
      M + (imgBoxW - dw) / 2,
      y + pad + (maxH - dh) / 2,
      dw,
      dh
    );
    ctx.fillStyle = '#475569';
    ctx.textAlign = 'center';
    ctx.font = `600 17px ${FONT}`;
    ctx.fillText(`المستلم: ${receiverDisplay}`, M + imgBoxW / 2, y + midH - 14);
  }

  y += midH + 28;

  // Optional Logs Summary on Page 1 or Page 2
  const ensureSpace = (needed: number) => {
    if (y + needed <= H - 80) return;
    const np = makePage();
    pages.push(np.canvas);
    ctx = np.ctx;
    y = 64;
    ctx.textAlign = 'right';
    ctx.fillStyle = '#0F172A';
    ctx.font = `700 24px ${FONT}`;
    ctx.fillText(`تابع فاتورة طلب #${order.orderNumber} — ${order.customerName}`, W - M, y);
    y += 32;
  };

  if (effectiveMode === 'customer' && paymentLogs.length > 0) {
    ensureSpace(80 + Math.min(paymentLogs.length, 6) * 44);
    ctx.textAlign = 'right';
    ctx.fillStyle = '#0F172A';
    ctx.font = `700 22px ${FONT}`;
    ctx.fillText(`سجل الدفعات المستلمة (${paymentLogs.length})`, W - M, y + 24);
    y += 40;
    for (const pl of paymentLogs.slice(0, 12)) {
      ensureSpace(46);
      drawRoundedRect(ctx, M, y, tableW, 42, 6, '#F8FAFC', '#E2E8F0', 1);
      ctx.fillStyle = '#334155';
      ctx.textAlign = 'right';
      ctx.font = `600 18px ${FONT}`;
      ctx.fillText(pl.date || '—', W - M - 16, y + 27);
      ctx.fillStyle = '#047857';
      ctx.font = `700 18px ${FONT}`;
      const amtStr =
        pl.currency === 'USD'
          ? `$${formatUsd(pl.amount)}`
          : `${formatIqd(pl.amount)} د.ع (صرف: ${formatIqd(pl.exchangeRate)}) → $${formatUsd(pl.amountUsd)}`;
      ctx.fillText(amtStr, W - M - 170, y + 27);
      ctx.fillStyle = '#475569';
      ctx.font = `500 17px ${FONT}`;
      ctx.fillText((pl.notes || '—').slice(0, 42), W - M - 520, y + 27);
      y += 44;
    }
    y += 16;
  }

  if (deliveryLogs.length > 0) {
    ensureSpace(80 + Math.min(deliveryLogs.length, 6) * 44);
    ctx.textAlign = 'right';
    ctx.fillStyle = '#0F172A';
    ctx.font = `700 22px ${FONT}`;
    ctx.fillText(`سجل وجبات التسليم (${deliveryLogs.length})`, W - M, y + 24);
    y += 40;
    for (const dl of deliveryLogs.slice(0, 12)) {
      ensureSpace(46);
      drawRoundedRect(ctx, M, y, tableW, 42, 6, '#F8FAFC', '#E2E8F0', 1);
      ctx.fillStyle = '#334155';
      ctx.textAlign = 'right';
      ctx.font = `600 18px ${FONT}`;
      ctx.fillText(`${dl.date || '—'} · المستلم: ${dl.receiverName || '—'}`, W - M - 16, y + 27);
      ctx.fillStyle = '#0F766E';
      ctx.font = `700 18px ${FONT}`;
      ctx.fillText(
        `أبواب ${dl.doorsQty} · جراجيب ${dl.jarjoobaQty} · كفرات ${dl.coversQty}`,
        W - M - 470,
        y + 27
      );
      y += 44;
    }
  }

  // Footer across all pages
  pages.forEach((pg, idx) => {
    const pctx = pg.getContext('2d')!;
    pctx.direction = 'rtl';
    pctx.fillStyle = '#94A3B8';
    pctx.font = `500 16px ${FONT}`;
    pctx.textAlign = 'right';
    pctx.fillText(`عطاء الوارث · طُبع بتاريخ ${new Date().toISOString().slice(0, 10)}`, W - M, H - 28);
    pctx.textAlign = 'left';
    pctx.fillText(`صفحة ${idx + 1} / ${pages.length}`, M, H - 28);
  });

  const pdf = new jsPDF({ orientation: 'portrait', unit: 'pt', format: 'a4' });
  const pageW = pdf.internal.pageSize.getWidth();
  const pageH = pdf.internal.pageSize.getHeight();
  pages.forEach((pg, idx) => {
    if (idx > 0) pdf.addPage();
    const imgData = pg.toDataURL('image/jpeg', 0.92);
    pdf.addImage(imgData, 'JPEG', 0, 0, pageW, pageH, undefined, 'FAST');
  });

  const safeOrderNo = (order.orderNumber || 'order').replace(/[^\w\u0600-\u06FF-]+/g, '_');
  const suffix = effectiveMode === 'customer' ? 'فاتورة_عميل' : 'ورقة_انتاج';
  const filename = `عطاء_الوارث_${safeOrderNo}_${suffix}.pdf`;
  return { blob: pdf.output('blob'), filename };
}

export async function downloadOrShareOrderPdf(
  order: DoorOrder,
  mode: 'customer' | 'production',
  canFinance = true,
  preferShare = false
): Promise<'shared' | 'downloaded'> {
  const { blob, filename } = await generateOrderPdfBlob(order, mode, canFinance);
  const file = new File([blob], filename, { type: 'application/pdf' });

  if (
    preferShare &&
    typeof navigator !== 'undefined' &&
    typeof navigator.share === 'function' &&
    typeof navigator.canShare === 'function'
  ) {
    try {
      if (navigator.canShare({ files: [file] })) {
        await navigator.share({
          files: [file],
          title: filename,
          text: `طلب #${order.orderNumber} — ${order.customerName}`,
        });
        return 'shared';
      }
    } catch (err) {
      if (err instanceof Error && err.name === 'AbortError') {
        return 'shared';
      }
    }
  }

  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 5000);
  return 'downloaded';
}

/* -------------------------------------------------------------------------- */
/* A4 Adhesive Labels (2 cols × 6 rows = 12 labels per sheet)                 */
/* Coordinates extracted directly from user's A4 label PDF (210 × 297 mm)     */
/* -------------------------------------------------------------------------- */

export const LABEL_PAGE_W_MM = 210;
export const LABEL_PAGE_H_MM = 297;
export const LABEL_BOX_W_MM = 76.0;
export const LABEL_BOX_H_MM = 34.5;
// RTL slot order: slot 1 = top-right (120.7mm), slot 2 = top-left (12.7mm), etc.
export const LABEL_COL_LEFT_MM = [120.7, 12.7] as const;
export const LABEL_ROW_TOP_MM = [12.7, 56.4, 99.3, 143.6, 187.7, 232.0] as const;
export const LABELS_PER_PAGE = 12;

export interface LabelSheetSlot {
  slotNumber: number; // 1..12
  leftMm: number;
  topMm: number;
  labelIndex: number | null; // 1..count if filled, null if blank/skipped
}

export function buildLabelPages(totalCount: number, startSlot: number): LabelSheetSlot[][] {
  const safeCount = Math.max(1, Math.min(500, Math.floor(totalCount || 1)));
  const safeStart = Math.max(1, Math.min(LABELS_PER_PAGE, Math.floor(startSlot || 1)));
  const pages: LabelSheetSlot[][] = [];
  let remaining = safeCount;
  let nextLabelNo = 1;
  let pageIdx = 0;

  while (remaining > 0) {
    const firstActive = pageIdx === 0 ? safeStart : 1;
    const slots: LabelSheetSlot[] = [];
    for (let s = 1; s <= LABELS_PER_PAGE; s++) {
      const row = Math.floor((s - 1) / 2);
      const col = (s - 1) % 2;
      const isFilled = s >= firstActive && remaining > 0;
      slots.push({
        slotNumber: s,
        leftMm: LABEL_COL_LEFT_MM[col],
        topMm: LABEL_ROW_TOP_MM[row],
        labelIndex: isFilled ? nextLabelNo++ : null,
      });
      if (isFilled) remaining--;
    }
    pages.push(slots);
    pageIdx++;
  }

  return pages;
}

function drawFitRtlText(
  ctx: CanvasRenderingContext2D,
  text: string,
  xRight: number,
  yBaseline: number,
  maxWidth: number,
  baseSizePx: number,
  weight = 500
): void {
  const FONT = '"IBM Plex Sans Arabic", system-ui, -apple-system, sans-serif';
  let size = baseSizePx;
  ctx.font = `${weight} ${size}px ${FONT}`;
  while (size > baseSizePx * 0.62 && ctx.measureText(text).width > maxWidth) {
    size -= 2;
    ctx.font = `${weight} ${size}px ${FONT}`;
  }
  ctx.direction = 'rtl';
  ctx.textAlign = 'right';
  ctx.fillText(text, xRight, yBaseline, maxWidth);
}

export async function generateOrderLabelsPdfBlob(
  order: DoorOrder,
  options: {
    count: number;
    startSlot: number;
    showBorder?: boolean;
  }
): Promise<{ blob: Blob; filename: string; pageCount: number }> {
  const { count, startSlot, showBorder = true } = options;
  if (typeof document !== 'undefined' && document.fonts?.ready) {
    try {
      await document.fonts.ready;
    } catch {
      // ignore font readiness error
    }
  }

  const mmToPx = 2480 / LABEL_PAGE_W_MM; // ~300 DPI A4 width
  const W = 2480;
  const H = Math.round(LABEL_PAGE_H_MM * mmToPx); // ~3508
  const FONT = '"IBM Plex Sans Arabic", system-ui, -apple-system, sans-serif';
  const pagesData = buildLabelPages(count, startSlot);

  const orderNoText = String(order.orderNumber || '—').trim();
  const companyLine = `اسم الشركة : ${String(order.customerName || '—').trim()}`;
  const modelLine = `موديل : ${String(order.model || '—').trim()}`;
  const colorLine = `اللون: ${String(order.color || '—').trim()}`;
  const sizeLine = `القياس ${String(order.size || '—').trim()}`;

  const pdf = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });

  for (let pIdx = 0; pIdx < pagesData.length; pIdx++) {
    const canvas = document.createElement('canvas');
    canvas.width = W;
    canvas.height = H;
    const ctx = canvas.getContext('2d')!;
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, W, H);

    for (const slot of pagesData[pIdx]) {
      if (slot.labelIndex === null) continue;
      const x = slot.leftMm * mmToPx;
      const y = slot.topMm * mmToPx;
      const bw = LABEL_BOX_W_MM * mmToPx;
      const bh = LABEL_BOX_H_MM * mmToPx;
      const padX = 3.8 * mmToPx;

      if (showBorder) {
        ctx.strokeStyle = '#0F172A';
        ctx.lineWidth = Math.max(4, Math.round(0.62 * mmToPx));
        ctx.strokeRect(x, y, bw, bh);
      }

      // Order number at top-left (matching PDF reference)
      ctx.fillStyle = '#0F172A';
      ctx.direction = 'ltr';
      ctx.textAlign = 'left';
      ctx.font = `700 ${Math.round(4.6 * mmToPx)}px ${FONT}`;
      const orderNoMaxW = bw * 0.24;
      ctx.fillText(orderNoText, x + padX, y + 7.2 * mmToPx, orderNoMaxW);

      // Right-aligned RTL label lines (4 crisp evenly-spaced rows matching PDF)
      const xRight = x + bw - padX;
      const lineMaxW = bw - padX * 2;
      const topRowMaxW = bw - padX * 2 - orderNoMaxW - 2 * mmToPx;
      const baseFontPx = Math.round(4.2 * mmToPx);

      ctx.fillStyle = '#0F172A';
      drawFitRtlText(ctx, companyLine, xRight, y + 7.2 * mmToPx, topRowMaxW, baseFontPx, 600);
      drawFitRtlText(ctx, modelLine, xRight, y + 15.2 * mmToPx, lineMaxW, baseFontPx, 500);
      drawFitRtlText(ctx, colorLine, xRight, y + 23.0 * mmToPx, lineMaxW, baseFontPx, 500);
      drawFitRtlText(ctx, sizeLine, xRight, y + 30.8 * mmToPx, lineMaxW, baseFontPx, 600);
    }

    if (pIdx > 0) pdf.addPage();
    const imgData = canvas.toDataURL('image/png');
    pdf.addImage(imgData, 'PNG', 0, 0, LABEL_PAGE_W_MM, LABEL_PAGE_H_MM, undefined, 'FAST');
  }

  const safeOrderNo = (order.orderNumber || 'order').replace(/[^\w\u0600-\u06FF-]+/g, '_');
  const filename = `ليبل_طلب_${safeOrderNo}_A4.pdf`;
  return { blob: pdf.output('blob'), filename, pageCount: pagesData.length };
}

export async function downloadOrShareOrderLabelsPdf(
  order: DoorOrder,
  options: {
    count: number;
    startSlot: number;
    showBorder?: boolean;
  },
  preferShare = false
): Promise<'shared' | 'downloaded'> {
  const { blob, filename } = await generateOrderLabelsPdfBlob(order, options);
  const file = new File([blob], filename, { type: 'application/pdf' });

  if (
    preferShare &&
    typeof navigator !== 'undefined' &&
    typeof navigator.share === 'function' &&
    typeof navigator.canShare === 'function'
  ) {
    try {
      if (navigator.canShare({ files: [file] })) {
        await navigator.share({
          files: [file],
          title: filename,
          text: `ليبلات طلب #${order.orderNumber} — ${order.customerName}`,
        });
        return 'shared';
      }
    } catch (err) {
      if (err instanceof Error && err.name === 'AbortError') {
        return 'shared';
      }
    }
  }

  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 5000);
  return 'downloaded';
}
