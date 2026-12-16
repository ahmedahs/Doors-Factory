import { DoorOrder, OrderCalculations } from '../types';

export const REFERENCE_TODAY = '2026-12-12';

function parseDateSafe(dateStr: string): Date | null {
  if (!dateStr) return null;
  const normalized = dateStr.replace(/\//g, '-').trim();
  const parts = normalized.split('-').map((p) => Number(p));
  if (parts.length !== 3 || parts.some((n) => Number.isNaN(n))) return null;
  const [y, m, d] = parts;
  return new Date(y, m - 1, d);
}

export function calculateOrder(order: DoorOrder, referenceDateStr = REFERENCE_TODAY): OrderCalculations {
  const doorsSubtotalUsd = Math.max(0, order.doorsCount || 0) * Math.max(0, order.doorPriceUsd || 0);
  const jarjoobaSubtotalUsd = Math.max(0, order.jarjoobaCount || 0) * Math.max(0, order.jarjoobaPriceUsd || 0);
  const coversSubtotalUsd = Math.max(0, order.coversCount || 0) * Math.max(0, order.coversPriceUsd || 0);
  const lockActive = order.lockType !== 'لا' && order.lockType !== 'بدون';
  const lockSubtotalUsd = lockActive
    ? Math.max(0, order.lockCount || 0) * Math.max(0, order.lockPriceUsd || 0)
    : 0;

  const totalUsd = doorsSubtotalUsd + jarjoobaSubtotalUsd + coversSubtotalUsd + lockSubtotalUsd;

  const rate = order.exchangeRate > 0 ? order.exchangeRate : 1700;
  const hasLogs = Array.isArray(order.paymentLogs) && order.paymentLogs.length > 0;
  const depositRaw = Math.max(0, order.depositInput || 0);
  const depositUsd = hasLogs
    ? order.paymentLogs!.reduce((sum, log) => sum + Math.max(0, Number(log.amountUsd) || 0), 0)
    : order.currency === 'USD'
    ? depositRaw
    : depositRaw / rate;

  const remainingUsd = Math.max(0, totalUsd - depositUsd);
  const remainingIqd = Math.round(remainingUsd * rate);

  const totalPieces =
    Math.max(0, order.doorsCount || 0) +
    Math.max(0, order.jarjoobaCount || 0) +
    Math.max(0, order.coversCount || 0);
  const deliveredPieces =
    Math.max(0, order.deliveredDoors || 0) +
    Math.max(0, order.deliveredJarjooba || 0) +
    Math.max(0, order.deliveredCovers || 0);
  const remainingPieces = Math.max(0, totalPieces - deliveredPieces);

  let alertState: OrderCalculations['alertState'] = 'active';
  let alertDaysDiff = 0;
  let alertLabel = `متبقي ${remainingPieces}`;

  if (order.deliveryStatus === 'تم الاستلام' || (totalPieces > 0 && remainingPieces === 0)) {
    alertState = 'completed';
    alertLabel = 'تم الاستلام';
  } else {
    const todayDate = parseDateSafe(referenceDateStr) ?? new Date();
    const deliveryDate = parseDateSafe(order.deliveryDate);
    if (deliveryDate) {
      const diffMs = deliveryDate.getTime() - todayDate.getTime();
      const diffDays = Math.round(diffMs / (1000 * 60 * 60 * 24));
      alertDaysDiff = diffDays;
      if (diffDays < 0) {
        alertState = 'overdue';
        alertLabel = `متأخر ${Math.abs(diffDays)} يوم`;
      } else if (diffDays <= 3) {
        alertState = 'upcoming';
        alertLabel = diffDays === 0 ? 'التسليم اليوم' : `قريب (${diffDays} يوم)`;
      } else {
        alertState = 'active';
        alertLabel = `متبقي ${remainingPieces}`;
      }
    }
  }

  return {
    doorsSubtotalUsd,
    jarjoobaSubtotalUsd,
    coversSubtotalUsd,
    lockSubtotalUsd,
    totalUsd,
    depositUsd,
    remainingUsd,
    remainingIqd,
    totalPieces,
    deliveredPieces,
    remainingPieces,
    alertState,
    alertDaysDiff,
    alertLabel,
  };
}

export function isOrderFullyDelivered(order: DoorOrder): boolean {
  if (order.deliveryStatus === 'تم الاستلام') return true;
  const totalPieces =
    Math.max(0, order.doorsCount || 0) +
    Math.max(0, order.jarjoobaCount || 0) +
    Math.max(0, order.coversCount || 0);
  if (totalPieces <= 0) return false;
  return (
    Math.max(0, order.deliveredDoors || 0) >= Math.max(0, order.doorsCount || 0) &&
    Math.max(0, order.deliveredJarjooba || 0) >= Math.max(0, order.jarjoobaCount || 0) &&
    Math.max(0, order.deliveredCovers || 0) >= Math.max(0, order.coversCount || 0)
  );
}

export function isOrderPendingSiraj(order: DoorOrder): boolean {
  return isOrderFullyDelivered(order) && !order.sirajSold;
}

/**
 * FIX3: Single source of truth for produced quantities — strictly sum productionLogs;
 * returns 0 when productionLogs is empty.
 */
export function getOrderProducedTotals(order: DoorOrder): {
  doors: number;
  jarjooba: number;
  covers: number;
} {
  const pLogs = order.productionLogs ?? [];
  if (pLogs.length === 0) {
    return { doors: 0, jarjooba: 0, covers: 0 };
  }
  return pLogs.reduce(
    (acc, l) => ({
      doors: acc.doors + Math.max(0, Number(l.doorsQty) || 0),
      jarjooba: acc.jarjooba + Math.max(0, Number(l.jarjoobaQty) || 0),
      covers: acc.covers + Math.max(0, Number(l.coversQty) || 0),
    }),
    { doors: 0, jarjooba: 0, covers: 0 }
  );
}

/**
 * Validates that delivered quantities never exceed ordered quantities or manufactured quantities
 * across all 3 categories (doors, jarjooba, covers). Manufacturing itself is open and may exceed order.
 */
export function validateOrderDelivery(order: DoorOrder): string | null {
  const produced = getOrderProducedTotals(order);
  const categories = [
    {
      label: 'الأبواب',
      ordered: Math.max(0, Number(order.doorsCount) || 0),
      produced: produced.doors,
      delivered: Math.max(0, Number(order.deliveredDoors) || 0),
    },
    {
      label: 'الجراجيب',
      ordered: Math.max(0, Number(order.jarjoobaCount) || 0),
      produced: produced.jarjooba,
      delivered: Math.max(0, Number(order.deliveredJarjooba) || 0),
    },
    {
      label: 'الكفرات',
      ordered: Math.max(0, Number(order.coversCount) || 0),
      produced: produced.covers,
      delivered: Math.max(0, Number(order.deliveredCovers) || 0),
    },
  ];

  for (const cat of categories) {
    if (cat.delivered > cat.ordered) {
      return `التسليم أكبر من الطلب (${cat.label}: المسلم ${cat.delivered} / المطلوب ${cat.ordered})`;
    }
    if (cat.delivered > cat.produced) {
      return `التسليم أكبر من التصنيع (${cat.label}: المسلم ${cat.delivered} / المصنّع ${cat.produced})`;
    }
  }
  return null;
}

export function formatUsd(amount: number): string {
  return amount.toLocaleString('en-US', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });
}

export function formatIqd(amount: number): string {
  return Math.round(amount).toLocaleString('en-US');
}

export function normalizeDateForInput(dateStr: string): string {
  if (!dateStr) return '';
  const cleaned = dateStr.replace(/\//g, '-').trim();
  const parts = cleaned.split('-');
  if (parts.length !== 3) return dateStr;
  const [y, m, d] = parts;
  return `${y.padStart(4, '0')}-${m.padStart(2, '0')}-${d.padStart(2, '0')}`;
}

export function createEmptyOrder(nextOrderNumber: string): DoorOrder {
  return {
    id: `order-${Date.now()}`,
    orderNumber: nextOrderNumber,
    orderDate: REFERENCE_TODAY,
    customerName: '',
    phone: '',
    governorate: 'كربلاء المقدسة',
    size: '',
    model: '',
    color: '',
    doorsCount: 0,
    doorPriceUsd: 0,
    jarjoobaCount: 0,
    jarjoobaPriceUsd: 0,
    coversCount: 0,
    coversPriceUsd: 0,
    jarjoobaLength: '',
    coversLength: '',
    jarjoobaWidth: '',
    lockType: 'نعم',
    lockCount: 0,
    lockPriceUsd: 0,
    currency: 'IQD',
    exchangeRate: 1700.0,
    depositInput: 0,
    manufacturingDate: REFERENCE_TODAY,
    deliveryDate: REFERENCE_TODAY,
    deliveredDoors: 0,
    deliveredJarjooba: 0,
    deliveredCovers: 0,
    receiverName: '',
    notes: '',
    deliveryStatus: 'قيد التصنيع',
    doorImage: '',
  };
}

export function exportOrdersToCsv(orders: DoorOrder[]): string {
  const headers = [
    'رقم الطلب',
    'تاريخ الطلب',
    'اسم العميل',
    'رقم الهاتف',
    'المحافظة',
    'القياس',
    'الموديل',
    'اللون',
    'عدد الابواب',
    'سعر الباب ($)',
    'عدد الجراجيب',
    'سعر الجرجوبة ($)',
    'عدد الكفرات',
    'سعر الكفرات ($)',
    'طول الجرجوبة',
    'طول الكفرات',
    'عرض الجرجوبة',
    'نوع الكيلون',
    'عدد الكيلون',
    'سعر الكيلون ($)',
    'المبلغ الكلي ($)',
    'العملة',
    'الصرف',
    'العربون ($)',
    'الباقي ($)',
    'الباقي (د.ع)',
    'تاريخ التصنيع',
    'تاريخ التسليم',
    'ابواب مستلمة',
    'جراجيب مستلمة',
    'كفرات مستلمة',
    'المتبقي عدد',
    'المستلم',
    'حالة الاستلام',
    'تفاصيل أخرى',
  ];

  const escapeCell = (val: string | number) => {
    const str = String(val ?? '');
    if (str.includes(',') || str.includes('"') || str.includes('\n')) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  };

  const rows = orders.map((order) => {
    const calc = calculateOrder(order);
    return [
      order.orderNumber,
      order.orderDate,
      order.customerName,
      order.phone,
      order.governorate,
      order.size,
      order.model,
      order.color,
      order.doorsCount,
      order.doorPriceUsd,
      order.jarjoobaCount,
      order.jarjoobaPriceUsd,
      order.coversCount,
      order.coversPriceUsd,
      order.jarjoobaLength,
      order.coversLength,
      order.jarjoobaWidth,
      order.lockType,
      order.lockCount,
      order.lockPriceUsd,
      calc.totalUsd.toFixed(2),
      order.currency === 'IQD' ? 'د.ع' : '$',
      order.exchangeRate,
      calc.depositUsd.toFixed(2),
      calc.remainingUsd.toFixed(2),
      calc.remainingIqd,
      order.manufacturingDate,
      order.deliveryDate,
      order.deliveredDoors,
      order.deliveredJarjooba,
      order.deliveredCovers,
      calc.remainingPieces,
      order.receiverName,
      order.deliveryStatus,
      order.notes,
    ]
      .map(escapeCell)
      .join(',');
  });

  return '\uFEFF' + [headers.map(escapeCell).join(','), ...rows].join('\n');
}

export function parseCsvToOrders(csvText: string): DoorOrder[] {
  const cleaned = csvText.replace(/^\uFEFF/, '').trim();
  if (!cleaned) return [];
  const lines = cleaned.split(/\r?\n/).filter((l) => l.trim().length > 0);
  if (lines.length < 2) return [];

  const splitRow = (line: string): string[] => {
    const result: string[] = [];
    let current = '';
    let inQuotes = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (ch === '"') {
        if (inQuotes && line[i + 1] === '"') {
          current += '"';
          i++;
        } else {
          inQuotes = !inQuotes;
        }
      } else if (ch === ',' && !inQuotes) {
        result.push(current.trim());
        current = '';
      } else {
        current += ch;
      }
    }
    result.push(current.trim());
    return result;
  };

  const imported: DoorOrder[] = [];
  for (let i = 1; i < lines.length; i++) {
    const cols = splitRow(lines[i]);
    if (cols.length < 3 || !cols[0] || !cols[2]) continue;
    const currencyRaw = cols[21] || 'د.ع';
    const rate = Number(cols[22]) || 1700;
    const depositUsd = Number(cols[23]) || 0;
    const isIqd = currencyRaw === 'د.ع' || currencyRaw === 'IQD';
    const statusRaw = cols[33] || cols[32];
    const status =
      statusRaw === 'تم الاستلام' || statusRaw === 'مستلم جزئياً' ? statusRaw : 'قيد التصنيع';

    imported.push({
      id: `imported-${Date.now()}-${i}`,
      orderNumber: cols[0],
      orderDate: normalizeDateForInput(cols[1]) || REFERENCE_TODAY,
      customerName: cols[2],
      phone: cols[3] || '',
      governorate: cols[4] || 'كربلاء المقدسة',
      size: cols[5] || '',
      model: cols[6] || '',
      color: cols[7] || '',
      doorsCount: Number(cols[8]) || 0,
      doorPriceUsd: Number(cols[9]) || 0,
      jarjoobaCount: Number(cols[10]) || 0,
      jarjoobaPriceUsd: Number(cols[11]) || 0,
      coversCount: Number(cols[12]) || 0,
      coversPriceUsd: Number(cols[13]) || 0,
      jarjoobaLength: cols[14] || '',
      coversLength: cols[15] || '',
      jarjoobaWidth: cols[16] || '',
      lockType: cols[17] || 'نعم',
      lockCount: Number(cols[18]) || 0,
      lockPriceUsd: Number(cols[19]) || 0,
      currency: isIqd ? 'IQD' : 'USD',
      exchangeRate: rate,
      depositInput: isIqd ? Math.round(depositUsd * rate) : depositUsd,
      manufacturingDate: normalizeDateForInput(cols[26]) || REFERENCE_TODAY,
      deliveryDate: normalizeDateForInput(cols[27]) || REFERENCE_TODAY,
      deliveredDoors: Number(cols[28]) || 0,
      deliveredJarjooba: Number(cols[29]) || 0,
      deliveredCovers: Number(cols[30]) || 0,
      receiverName: cols[32] || '',
      deliveryStatus: status,
      notes: cols[34] || '',
      doorImage: '',
    });
  }
  return imported;
}
