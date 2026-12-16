import ExcelJS from 'exceljs';
import { DoorOrder } from '../types';
import { calculateOrder, normalizeDateForInput, REFERENCE_TODAY } from './calculations';

function cleanDashStr(val: unknown): string {
  if (val === null || val === undefined) return '';
  if (val instanceof Date) {
    return val.toISOString().slice(0, 10);
  }
  const s = String(val).trim();
  if (s === '-' || s === '—') return '';
  return s;
}

function cleanNumber(val: unknown): number {
  if (val === null || val === undefined) return 0;
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  const s = String(val).replace(/,/g, '').trim();
  if (!s || s === '-' || s === '—') return 0;
  const n = Number(s);
  return Number.isFinite(n) ? n : 0;
}

function formatCellDate(val: unknown): string {
  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    const y = val.getFullYear();
    const m = String(val.getMonth() + 1).padStart(2, '0');
    const d = String(val.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  const s = cleanDashStr(val);
  return s ? normalizeDateForInput(s) : '';
}

function extractCellValue(cell: ExcelJS.Cell): unknown {
  const v = cell.value;
  if (v && typeof v === 'object' && 'result' in v) {
    return (v as { result: unknown }).result;
  }
  if (v && typeof v === 'object' && 'richText' in v && Array.isArray((v as { richText: { text: string }[] }).richText)) {
    return (v as { richText: { text: string }[] }).richText.map((t) => t.text).join('');
  }
  return v;
}

function arrayBufferToBase64(buffer: ArrayBuffer | Uint8Array): string {
  const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

export async function exportOrdersToXlsx(orders: DoorOrder[]): Promise<Blob> {
  const workbook = new ExcelJS.Workbook();
  const ws = workbook.addWorksheet('الطلبات', {
    views: [{ rightToLeft: true }],
  });

  // Column widths (A..Y = 25 columns)
  const widths = [
    6, 22, 18, 15, 11, 13, // A-F
    13, 12, 14, 11,        // G-J (تفاصيل الأبواب)
    13, 12, 13, 13,        // K-N (تفاصيل الجراجيب)
    13, 12, 13,            // O-Q (تفاصيل الكفرات)
    12, 14, 14, 12, 14, 14, 16, 14, // R-Y
  ];
  widths.forEach((w, idx) => {
    ws.getColumn(idx + 1).width = w;
  });

  // Row 1 & Row 2 Headers matching exact template
  const r1 = ws.getRow(1);
  const r2 = ws.getRow(2);
  r1.height = 24;
  r2.height = 22;

  const singleHeaders: Record<string, string> = {
    A1: '',
    B1: 'اسم العميل',
    C1: 'العنوان',
    D1: 'رقم الهاتف',
    E1: 'رقم الطلب',
    F1: 'تاريخ الطلب',
    R1: 'اللون',
    S1: 'السعر الإجمالي',
    T1: 'العربون',
    U1: 'سعر الصرف',
    V1: 'المتبقي',
    W1: 'تاريخ التسليم',
    X1: 'اسم المستلم',
    Y1: 'صوره الباب',
  };

  Object.entries(singleHeaders).forEach(([cellRef, label]) => {
    ws.getCell(cellRef).value = label;
    const colLetter = cellRef.replace('1', '');
    ws.mergeCells(`${colLetter}1:${colLetter}2`);
  });

  // Merged group headers
  ws.getCell('G1').value = 'تفاصيل الأبواب';
  ws.mergeCells('G1:J1');
  ws.getCell('G2').value = 'قياس الأبواب';
  ws.getCell('H2').value = 'عدد الأبواب';
  ws.getCell('I2').value = 'الموديل';
  ws.getCell('J2').value = 'السعر($)';

  ws.getCell('K1').value = 'تفاصيل الجراجيب';
  ws.mergeCells('K1:N1');
  ws.getCell('K2').value = 'طول الجرجوب';
  ws.getCell('L2').value = 'عرض جرجوبة';
  ws.getCell('M2').value = 'عدد الجراجيب';
  ws.getCell('N2').value = 'سعر الجرجوبة';

  ws.getCell('O1').value = 'تفاصيل الكفرات';
  ws.mergeCells('O1:Q1');
  ws.getCell('O2').value = 'طول الكفرات';
  ws.getCell('P2').value = 'عدد الكفرات';
  ws.getCell('Q2').value = 'سعر الكفرات';

  const headerBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FF000000' } },
    left: { style: 'thin', color: { argb: 'FF000000' } },
    bottom: { style: 'thin', color: { argb: 'FF000000' } },
    right: { style: 'thin', color: { argb: 'FF000000' } },
  };

  for (let rowNum = 1; rowNum <= 2; rowNum++) {
    for (let colNum = 1; colNum <= 25; colNum++) {
      const cell = ws.getCell(rowNum, colNum);
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFD9D9D9' },
      };
      cell.font = { name: 'Tahoma', size: 11, bold: true, color: { argb: 'FF000000' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      cell.border = headerBorder;
    }
  }

  orders.forEach((order, index) => {
    const excelRowNum = index + 3;
    const calc = calculateOrder(order);

    const rowValues = [
      index + 1,                                         // A
      order.customerName,                                // B
      order.governorate || '-',                          // C
      order.phone || '-',                                // D
      Number(order.orderNumber) || order.orderNumber,    // E
      order.orderDate || '-',                            // F
      order.size || '-',                                 // G
      order.doorsCount || 0,                             // H
      order.model || '-',                                // I
      order.doorPriceUsd || 0,                           // J
      order.jarjoobaLength || '-',                       // K
      order.jarjoobaWidth || '-',                        // L
      order.jarjoobaCount || 0,                          // M
      order.jarjoobaPriceUsd > 0 ? order.jarjoobaPriceUsd : '-', // N
      order.coversLength || '-',                         // O
      order.coversCount || 0,                            // P
      order.coversPriceUsd > 0 ? order.coversPriceUsd : '-', // Q
      order.color || '-',                                // R
      Number(calc.totalUsd.toFixed(2)),                  // S
      order.depositInput || 0,                           // T
      order.currency === 'USD' ? '-' : order.exchangeRate, // U
      Number(calc.remainingUsd.toFixed(2)),              // V
      order.deliveryDate || '-',                         // W
      order.receiverName || '-',                         // X
      '',                                                // Y (image slot)
    ];

    const row = ws.getRow(excelRowNum);
    row.values = rowValues;
    row.height = order.doorImage ? 54 : 24;

    for (let colNum = 1; colNum <= 25; colNum++) {
      const cell = ws.getCell(excelRowNum, colNum);
      cell.font = { name: 'Tahoma', size: 10, color: { argb: 'FF000000' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
      cell.border = headerBorder;
    }

    // Embed door image in column Y if data URL exists
    if (order.doorImage && order.doorImage.startsWith('data:image/')) {
      const match = order.doorImage.match(/^data:image\/(png|jpeg|jpg|webp|gif);base64,(.+)$/i);
      if (match) {
        const rawExt = match[1].toLowerCase();
        const ext: 'png' | 'jpeg' | 'gif' = rawExt === 'png' ? 'png' : rawExt === 'gif' ? 'gif' : 'jpeg';
        try {
          const imageId = workbook.addImage({
            base64: order.doorImage,
            extension: ext,
          });
          ws.addImage(imageId, {
            tl: { col: 24.15, row: excelRowNum - 0.92 },
            ext: { width: 58, height: 58 },
          });
        } catch {
          // Ignore unsupported image formats
        }
      }
    }
  });

  const buffer = await workbook.xlsx.writeBuffer();
  return new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

export async function importOrdersFromXlsx(arrayBuffer: ArrayBuffer): Promise<DoorOrder[]> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(arrayBuffer);
  const ws = workbook.worksheets[0];
  if (!ws) return [];

  // Map embedded images by 0-based row index (column Y = 24)
  const rowImages = new Map<number, string>();
  for (const img of ws.getImages()) {
    const tlRow = img.range?.tl?.nativeRow;
    if (typeof tlRow === 'number') {
      const media = workbook.getImage(Number(img.imageId));
      if (media && media.buffer) {
        const ext = media.extension || 'png';
        const b64 = arrayBufferToBase64(media.buffer as ArrayBuffer);
        rowImages.set(tlRow, `data:image/${ext};base64,${b64}`);
      }
    }
  }

  const imported: DoorOrder[] = [];
  ws.eachRow((row, rowNumber) => {
    // Rows 1 and 2 are the merged header rows
    if (rowNumber <= 2) return;

    const customerName = cleanDashStr(extractCellValue(row.getCell(2))); // B
    const orderNumberRaw = cleanDashStr(extractCellValue(row.getCell(5))); // E
    if (!customerName && !orderNumberRaw) return;
    if (customerName === 'اسم العميل' || orderNumberRaw === 'رقم الطلب') return;

    const exchangeRaw = cleanNumber(extractCellValue(row.getCell(21))); // U
    const isUsdDeposit = exchangeRaw <= 0;
    const exchangeRate = isUsdDeposit ? 1700.0 : exchangeRaw;
    const depositInput = cleanNumber(extractCellValue(row.getCell(20))); // T

    const jarPrice = cleanNumber(extractCellValue(row.getCell(14))); // N
    const covPrice = cleanNumber(extractCellValue(row.getCell(17))); // Q

    const orderDate = formatCellDate(extractCellValue(row.getCell(6))) || REFERENCE_TODAY; // F
    const deliveryDate = formatCellDate(extractCellValue(row.getCell(23))) || orderDate; // W
    const imgDataUrl = rowImages.get(rowNumber - 1) || '';

    imported.push({
      id: `xlsx-${Date.now()}-${rowNumber}`,
      orderNumber: orderNumberRaw || String(rowNumber - 2),
      orderDate,
      customerName: customerName || 'عميل بدون اسم',
      phone: cleanDashStr(extractCellValue(row.getCell(4))), // D
      governorate: cleanDashStr(extractCellValue(row.getCell(3))) || 'كربلاء المقدسة', // C
      size: cleanDashStr(extractCellValue(row.getCell(7))), // G
      doorsCount: Math.round(cleanNumber(extractCellValue(row.getCell(8)))), // H
      model: cleanDashStr(extractCellValue(row.getCell(9))), // I
      doorPriceUsd: cleanNumber(extractCellValue(row.getCell(10))), // J
      jarjoobaLength: cleanDashStr(extractCellValue(row.getCell(11))), // K
      jarjoobaWidth: cleanDashStr(extractCellValue(row.getCell(12))), // L
      jarjoobaCount: Math.round(cleanNumber(extractCellValue(row.getCell(13)))), // M
      jarjoobaPriceUsd: jarPrice, // N
      coversLength: cleanDashStr(extractCellValue(row.getCell(15))), // O
      coversCount: Math.round(cleanNumber(extractCellValue(row.getCell(16)))), // P
      coversPriceUsd: covPrice, // Q
      color: cleanDashStr(extractCellValue(row.getCell(18))), // R
      lockType: 'نعم',
      lockCount: 0,
      lockPriceUsd: 0,
      currency: isUsdDeposit ? 'USD' : 'IQD',
      exchangeRate,
      depositInput,
      manufacturingDate: orderDate,
      deliveryDate,
      deliveredDoors: 0,
      deliveredJarjooba: 0,
      deliveredCovers: 0,
      receiverName: cleanDashStr(extractCellValue(row.getCell(24))), // X
      notes: '',
      deliveryStatus: 'قيد التصنيع',
      doorImage: imgDataUrl,
    });
  });

  return imported;
}
