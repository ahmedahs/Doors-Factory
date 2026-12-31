import React, { useMemo, useState } from 'react';
import {
  X,
  Plus,
  Trash2,
  Printer,
  AlertTriangle,
  Clock,
  CheckCircle2,
  BarChart3,
  ListChecks,
  Bell,
  PackageCheck,
  Factory,
  Warehouse,
  Eye,
  Banknote,
  Receipt,
  Search,
  Upload,
  Image as ImageIcon,
  Pencil,
  RotateCcw,
  SlidersHorizontal,
  Boxes,
  Calendar,
  Download,
  Share2,
  Loader2,
  ShieldAlert,
} from 'lucide-react';
import { downloadOrShareOrderPdf } from '../utils/pdfExport';
import {
  BomDoorType,
  BomRule,
  BomSizeBracket,
  CurrencyType,
  DeliveryLog,
  DeliveryStatus,
  DoorOrder,
  DropdownLists,
  LockTypeItem,
  PaymentLog,
  PrintMode,
  ProductionLog,
  ProductionStockItem,
  WarehouseCategory,
  WarehouseItem,
  WarehouseItemKind,
  WarehouseMovement,
} from '../types';
import {
  calculateOrder,
  formatIqd,
  formatUsd,
  getOrderProducedTotals,
  isOrderFullyDelivered,
  isOrderPendingSiraj,
} from '../utils/calculations';
import {
  AUTO_INVOICE_PREFIX,
  computeApproxDoorsCapacity,
  computeCriticalWarehouseItems,
  extractEdgeBandName,
  extractFaceModelName,
  extractVeneerColorName,
  findEdgeBandItemByName,
  findVeneerItemByColor,
  formatEdgeBandItemName,
  formatFaceItemName,
  formatVeneerItemName,
  getCategoryLabel,
  getWarehouseItemStatus,
  isCncModel,
  resolveItemCategory,
  resolveItemKind,
  roundQty,
} from '../utils/warehouseBom';
import { compressImageToDataUrl } from '../utils/offlineSync';

/* -------------------------------------------------------------------------- */
/* 1. Statistics Modal (احصائيات الإنتاج والجرد والمالية)                     */
/* -------------------------------------------------------------------------- */

interface StatisticsModalProps {
  orders: DoorOrder[];
  productionStock: ProductionStockItem[];
  canFinance?: boolean;
  onClose: () => void;
}

interface ProdStatementRow {
  id: string;
  date: string;
  orderNumber: string;
  customerName: string;
  qty: number;
  measure: string;
  color: string;
  model: string;
  itemType: 'باب' | 'جرجوبة' | 'كفرات';
  status: 'كامل' | 'جزئي';
  isCnc: boolean;
  isStandalone: boolean;
}

export const StatisticsModal: React.FC<StatisticsModalProps> = ({
  orders,
  productionStock,
  canFinance = true,
  onClose,
}) => {
  const [dateFilter, setDateFilter] = useState('');
  const [monthFilter, setMonthFilter] = useState('');
  const [yearFilter, setYearFilter] = useState('');
  const [customerFilter, setCustomerFilter] = useState('');
  const [statusFilter, setStatusFilter] = useState<'all' | 'كامل' | 'جزئي'>('all');
  const [typeFilter, setTypeFilter] = useState<'all' | 'باب' | 'جرجوبة' | 'كفرات'>('all');
  const [activeTab, setActiveTab] = useState<'production' | 'breakdowns'>('production');

  const todayStr = new Date().toISOString().slice(0, 10);

  const matchesDateFilters = (rawDate: string): boolean => {
    const clean = (rawDate || '').replace(/\//g, '-').trim();
    if (dateFilter.trim()) {
      return clean === dateFilter.trim();
    }
    if (monthFilter.trim() || yearFilter.trim()) {
      const [yr = '', mo = ''] = clean.split('-');
      if (yearFilter.trim() && yr !== yearFilter.trim()) return false;
      if (monthFilter.trim() && Number(mo) !== Number(monthFilter)) return false;
    }
    return true;
  };

  const filteredOrders = useMemo(() => {
    const q = customerFilter.trim().toLowerCase();
    return orders.filter((o) => {
      if (q) {
        const hit =
          o.customerName.toLowerCase().includes(q) ||
          o.orderNumber.toLowerCase().includes(q);
        if (!hit) return false;
      }
      if (dateFilter.trim() || monthFilter.trim() || yearFilter.trim()) {
        const orderMatches = matchesDateFilters(o.orderDate || '');
        const anyProdMatches = (o.productionLogs ?? []).some((pl) => matchesDateFilters(pl.date || ''));
        if (!orderMatches && !anyProdMatches) return false;
      }
      return true;
    });
  }, [orders, customerFilter, dateFilter, monthFilter, yearFilter]);

  const {
    prodRows,
    surplusRows,
    inventorySummary,
    stats,
  } = useMemo(() => {
    const rows: ProdStatementRow[] = [];
    const q = customerFilter.trim().toLowerCase();

    for (const o of orders) {
      if (q && !o.customerName.toLowerCase().includes(q) && !o.orderNumber.toLowerCase().includes(q)) {
        continue;
      }
      const pLogs = o.productionLogs ?? [];
      if (pLogs.length === 0) continue;

      const totProd = getOrderProducedTotals(o);
      const reqDoors = Math.max(0, o.doorsCount || 0);
      const reqJar = Math.max(0, o.jarjoobaCount || 0);
      const reqCov = Math.max(0, o.coversCount || 0);
      const cnc = isCncModel(o.model || '');

      const doorStatus: 'كامل' | 'جزئي' = reqDoors > 0 && totProd.doors >= reqDoors ? 'كامل' : 'جزئي';
      const jarStatus: 'كامل' | 'جزئي' = reqJar > 0 && totProd.jarjooba >= reqJar ? 'كامل' : 'جزئي';
      const covStatus: 'كامل' | 'جزئي' = reqCov > 0 && totProd.covers >= reqCov ? 'كامل' : 'جزئي';

      const isStandaloneOrder = reqDoors <= 0;

      for (const pl of pLogs) {
        if (!matchesDateFilters(pl.date || '')) continue;
        if ((pl.doorsQty || 0) > 0) {
          rows.push({
            id: `${pl.id}-door`,
            date: pl.date || '',
            orderNumber: o.orderNumber,
            customerName: o.customerName,
            qty: pl.doorsQty,
            measure: o.size || '—',
            color: o.color || '—',
            model: o.model || '—',
            itemType: 'باب',
            status: doorStatus,
            isCnc: cnc,
            isStandalone: false,
          });
        }
        if ((pl.jarjoobaQty || 0) > 0) {
          rows.push({
            id: `${pl.id}-jar`,
            date: pl.date || '',
            orderNumber: o.orderNumber,
            customerName: o.customerName,
            qty: pl.jarjoobaQty,
            measure: o.jarjoobaLength || o.size || '—',
            color: o.color || '—',
            model: '',
            itemType: 'جرجوبة',
            status: jarStatus,
            isCnc: false,
            isStandalone: isStandaloneOrder,
          });
        }
        if ((pl.coversQty || 0) > 0) {
          rows.push({
            id: `${pl.id}-cov`,
            date: pl.date || '',
            orderNumber: o.orderNumber,
            customerName: o.customerName,
            qty: pl.coversQty,
            measure: o.coversLength || o.size || '—',
            color: o.color || '—',
            model: '',
            itemType: 'كفرات',
            status: covStatus,
            isCnc: false,
            isStandalone: isStandaloneOrder,
          });
        }
      }
    }

    rows.sort((a, b) => b.date.localeCompare(a.date));

    const visibleProdRows = rows.filter((r) => {
      if (statusFilter !== 'all' && r.status !== statusFilter) return false;
      if (typeFilter !== 'all' && r.itemType !== typeFilter) return false;
      return true;
    });

    const filteredSurplus = productionStock.filter((s) => {
      if (s.qty <= 0) return false;
      if (!matchesDateFilters(s.createdDate || '')) return false;
      if (typeFilter !== 'all' && s.itemType !== typeFilter) return false;
      if (q && !s.sourceOrderNo.toLowerCase().includes(q) && !s.color.toLowerCase().includes(q)) return false;
      return true;
    });

    const parseLengthMeters = (raw: string): number => {
      const cleaned = String(raw || '').trim();
      if (!cleaned || cleaned === '—' || cleaned === '-') return 0;
      const parts = cleaned.split('*');
      const target = parts.length > 1 ? parts[parts.length - 1] : parts[0];
      const m = target.match(/(\d+(?:\.\d+)?)/);
      const val = m ? Number(m[1]) || 0 : 0;
      if (val <= 0) return 0;
      return val < 15 ? val : val / 100;
    };

    const orderDoorsByNo = new Map<string, number>();
    for (const o of orders) {
      orderDoorsByNo.set(String(o.orderNumber || '').trim(), Math.max(0, o.doorsCount || 0));
    }

    let execCncDoors = 0;
    let execReadyDoors = 0;
    let execJar = 0;
    let execCov = 0;
    let standaloneJarQty = 0;
    let standaloneJarMeters = 0;
    let totalJarMeters = 0;
    let standaloneCovQty = 0;
    let standaloneCovMeters = 0;
    let totalCovMeters = 0;

    for (const r of rows) {
      if (r.itemType === 'باب') {
        if (r.isCnc) execCncDoors += r.qty;
        else execReadyDoors += r.qty;
      } else if (r.itemType === 'جرجوبة') {
        execJar += r.qty;
        const meters = r.qty * parseLengthMeters(r.measure);
        totalJarMeters += meters;
        if (r.isStandalone) {
          standaloneJarQty += r.qty;
          standaloneJarMeters += meters;
        }
      } else if (r.itemType === 'كفرات') {
        execCov += r.qty;
        const meters = r.qty * parseLengthMeters(r.measure);
        totalCovMeters += meters;
        if (r.isStandalone) {
          standaloneCovQty += r.qty;
          standaloneCovMeters += meters;
        }
      }
    }

    let stockCncDoors = 0;
    let stockReadyDoors = 0;
    let stockJar = 0;
    let stockCov = 0;
    for (const s of filteredSurplus) {
      const isStandaloneSurplus = (orderDoorsByNo.get(String(s.sourceOrderNo || '').trim()) ?? 0) <= 0;
      if (s.itemType === 'باب') {
        if (isCncModel(s.model || '')) stockCncDoors += s.qty;
        else stockReadyDoors += s.qty;
      } else if (s.itemType === 'جرجوبة') {
        stockJar += s.qty;
        const meters = s.qty * parseLengthMeters(s.measure || '');
        totalJarMeters += meters;
        if (isStandaloneSurplus) {
          standaloneJarQty += s.qty;
          standaloneJarMeters += meters;
        }
      } else if (s.itemType === 'كفرات') {
        stockCov += s.qty;
        const meters = s.qty * parseLengthMeters(s.measure || '');
        totalCovMeters += meters;
        if (isStandaloneSurplus) {
          standaloneCovQty += s.qty;
          standaloneCovMeters += meters;
        }
      }
    }

    let totalDoors = 0;
    let totalJarjooba = 0;
    let totalCovers = 0;
    let totalUsd = 0;
    let totalDepositUsd = 0;
    let totalRemainingUsd = 0;
    let overdue = 0;
    let upcoming = 0;
    let completed = 0;

    const byGovernorate: Record<string, { count: number; totalUsd: number }> = {};
    const byModel: Record<string, number> = {};

    for (const order of filteredOrders) {
      const c = calculateOrder(order);
      totalDoors += order.doorsCount || 0;
      totalJarjooba += order.jarjoobaCount || 0;
      totalCovers += order.coversCount || 0;
      totalUsd += c.totalUsd;
      totalDepositUsd += c.depositUsd;
      totalRemainingUsd += c.remainingUsd;

      if (c.alertState === 'overdue') overdue++;
      else if (c.alertState === 'upcoming') upcoming++;
      else if (c.alertState === 'completed') completed++;

      const gov = order.governorate || 'غير محدد';
      if (!byGovernorate[gov]) byGovernorate[gov] = { count: 0, totalUsd: 0 };
      byGovernorate[gov].count += 1;
      byGovernorate[gov].totalUsd += c.totalUsd;

      const mdl = order.model || 'غير محدد';
      byModel[mdl] = (byModel[mdl] || 0) + (order.doorsCount || 0);
    }

    return {
      prodRows: visibleProdRows,
      surplusRows: filteredSurplus,
      inventorySummary: {
        execCncDoors,
        stockCncDoors,
        totalCncDoors: execCncDoors + stockCncDoors,
        execReadyDoors,
        stockReadyDoors,
        totalReadyDoors: execReadyDoors + stockReadyDoors,
        execJar,
        stockJar,
        totalJar: execJar + stockJar,
        execCov,
        stockCov,
        totalCov: execCov + stockCov,
        standaloneJarQty,
        standaloneJarMeters: Number(standaloneJarMeters.toFixed(2)),
        totalJarMeters: Number(totalJarMeters.toFixed(2)),
        standaloneCovQty,
        standaloneCovMeters: Number(standaloneCovMeters.toFixed(2)),
        totalCovMeters: Number(totalCovMeters.toFixed(2)),
      },
      stats: {
        totalOrders: filteredOrders.length,
        totalDoors,
        totalJarjooba,
        totalCovers,
        totalUsd,
        totalDepositUsd,
        totalRemainingUsd,
        overdue,
        upcoming,
        completed,
        govList: Object.entries(byGovernorate).sort((a, b) => b[1].count - a[1].count),
        modelList: Object.entries(byModel).sort((a, b) => b[1] - a[1]),
      },
    };
  }, [orders, productionStock, filteredOrders, customerFilter, dateFilter, monthFilter, yearFilter, statusFilter, typeFilter]);

  const dateRangeLabel = dateFilter.trim()
    ? `تاريخ: ${dateFilter.trim()}`
    : monthFilter || yearFilter
    ? `الفترة: ${yearFilter || 'كل السنوات'} / ${monthFilter ? `شهر ${monthFilter}` : 'كل الأشهر'}`
    : `من بداية العمل حتى ${todayStr}`;

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[2px] flex items-center justify-center p-2 sm:p-4 print:static print:bg-white print:p-0 print:block">
      <div className="bg-white border border-slate-200 rounded-xl w-full max-w-6xl max-h-[92vh] flex flex-col overflow-hidden print:border-none print:max-h-none print:rounded-none print:overflow-visible">
        <div className="px-4 sm:px-5 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50">
          <div className="flex items-center gap-2">
            <BarChart3 className="w-5 h-5 text-teal-700" />
            <div>
              <h2 className="text-sm sm:text-base font-bold text-slate-900">
                التقارير وكشوفات الإنتاج والجرد العام
              </h2>
              <p className="text-[11px] text-slate-500 font-mono-tabular">{dateRangeLabel}</p>
            </div>
          </div>
          <div className="flex items-center gap-2 no-print">
            <button
              type="button"
              onClick={() => window.print()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-teal-700 rounded-lg hover:bg-teal-800 cursor-pointer"
            >
              <Printer className="w-3.5 h-3.5" />
              <span>طباعة الكشف</span>
            </button>
            <button
              type="button"
              onClick={onClose}
              className="p-1.5 text-slate-500 hover:text-slate-900 rounded-lg hover:bg-slate-200/60 transition-colors cursor-pointer"
              aria-label="إغلاق"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* Date & Period Filters Bar */}
        <div className="px-4 sm:px-5 py-2.5 border-b border-slate-200 bg-slate-50/50 flex flex-wrap items-center gap-2 no-print text-xs">
          <div className="flex items-center gap-1.5">
            <Calendar className="w-3.5 h-3.5 text-slate-500" />
            <input
              type="date"
              value={dateFilter}
              onChange={(e) => setDateFilter(e.target.value)}
              aria-label="تصفية بتاريخ محدد"
              className="h-8 px-2 bg-white border border-slate-300 rounded-lg font-mono-tabular text-xs"
            />
            <button
              type="button"
              onClick={() => setDateFilter(todayStr)}
              className="h-8 px-2.5 rounded-lg bg-teal-50 border border-teal-200 text-teal-800 font-semibold hover:bg-teal-100 cursor-pointer"
            >
              اليوم
            </button>
          </div>

          <select
            value={monthFilter}
            onChange={(e) => {
              setDateFilter('');
              setMonthFilter(e.target.value);
            }}
            className="h-8 px-2 bg-white border border-slate-300 rounded-lg text-xs"
          >
            <option value="">كل الأشهر</option>
            {Array.from({ length: 12 }, (_, i) => i + 1).map((m) => (
              <option key={m} value={String(m)}>
                شهر {m}
              </option>
            ))}
          </select>

          <input
            type="text"
            value={yearFilter}
            onChange={(e) => {
              setDateFilter('');
              setYearFilter(e.target.value);
            }}
            placeholder="السنة"
            className="h-8 w-20 px-2 bg-white border border-slate-300 rounded-lg font-mono-tabular text-xs"
          />

          <input
            type="text"
            value={customerFilter}
            onChange={(e) => setCustomerFilter(e.target.value)}
            placeholder="بحث عميل أو رقم طلب..."
            className="h-8 w-40 sm:w-48 px-2.5 bg-white border border-slate-300 rounded-lg text-xs"
          />

          <button
            type="button"
            onClick={() => {
              setDateFilter('');
              setMonthFilter('');
              setYearFilter('');
              setCustomerFilter('');
              setStatusFilter('all');
              setTypeFilter('all');
            }}
            className="h-8 px-2.5 rounded-lg bg-white border border-slate-300 text-slate-700 hover:bg-slate-100 cursor-pointer"
          >
            من بداية العمل
          </button>

          <div className="mr-auto flex items-center gap-1 p-0.5 bg-slate-200/70 rounded-lg">
            <button
              type="button"
              onClick={() => setActiveTab('production')}
              className={`px-3 py-1 rounded-md text-xs font-semibold cursor-pointer ${
                activeTab === 'production' ? 'bg-white text-slate-900 shadow-xs' : 'text-slate-600'
              }`}
            >
              كشوفات الإنتاج والمخزون
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('breakdowns')}
              className={`px-3 py-1 rounded-md text-xs font-semibold cursor-pointer ${
                activeTab === 'breakdowns' ? 'bg-white text-slate-900 shadow-xs' : 'text-slate-600'
              }`}
            >
              التفصيل والمحافظات
            </button>
          </div>
        </div>

        <div className="p-4 sm:p-5 space-y-5 overflow-y-auto print:overflow-visible">
          {/* Primary Financial & Volume Strip */}
          <div className={`grid grid-cols-2 ${canFinance ? 'sm:grid-cols-4' : 'sm:grid-cols-2'} border border-slate-200 rounded-xl divide-y sm:divide-y-0 sm:divide-x sm:divide-x-reverse divide-slate-200 bg-slate-50/50`}>
            <div className="p-3">
              <div className="text-xs text-slate-500 mb-0.5">عدد الطلبات</div>
              <div className="font-mono-tabular text-lg font-bold text-slate-900">
                {stats.totalOrders}
              </div>
              <div className="text-[11px] text-slate-500">
                منجز {stats.completed} · متأخر {stats.overdue}
              </div>
            </div>
            <div className="p-3">
              <div className="text-xs text-slate-500 mb-0.5">إجمالي القطع المطلوبة</div>
              <div className="font-mono-tabular text-lg font-bold text-slate-900">
                {(stats.totalDoors + stats.totalJarjooba + stats.totalCovers).toLocaleString('en-US')}
              </div>
              <div className="text-[11px] text-slate-500 font-mono-tabular">
                أبواب {stats.totalDoors} · جراجيب {stats.totalJarjooba} · كفرات {stats.totalCovers}
              </div>
            </div>
            {canFinance && (
              <>
                <div className="p-3">
                  <div className="text-xs text-slate-500 mb-0.5">إجمالي العقود ($)</div>
                  <div className="font-mono-tabular text-lg font-bold text-emerald-700">
                    ${formatUsd(stats.totalUsd)}
                  </div>
                  <div className="text-[11px] text-slate-500 font-mono-tabular">
                    العربون: ${formatUsd(stats.totalDepositUsd)}
                  </div>
                </div>
                <div className="p-3">
                  <div className="text-xs text-slate-500 mb-0.5">المتبقي للتحصيل ($)</div>
                  <div className="font-mono-tabular text-lg font-bold text-rose-700">
                    ${formatUsd(stats.totalRemainingUsd)}
                  </div>
                  <div className="text-[11px] text-slate-500 font-mono-tabular">
                    ≈ {formatIqd(stats.totalRemainingUsd * 1700)} د.ع
                  </div>
                </div>
              </>
            )}
          </div>

          {/* Tab 1 (Always printed): Full & Partial Production + Surplus Production Stock + General Inventory */}
          <div className={activeTab === 'production' ? 'space-y-5' : 'hidden print:block print:space-y-5'}>
            {/* Section A: Full & Partial Production Statements */}
            <div className="border border-slate-200 rounded-xl overflow-hidden bg-white">
              <div className="px-3.5 py-2.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                <div className="font-bold text-xs sm:text-sm text-slate-900 flex items-center gap-2">
                  <Factory className="w-4 h-4 text-amber-700" />
                  <span>كشوفات الإنتاج الكامل والجزئي ({prodRows.length})</span>
                </div>
                <div className="flex flex-wrap items-center gap-1.5 no-print text-[11px]">
                  <select
                    value={statusFilter}
                    onChange={(e) => setStatusFilter(e.target.value as typeof statusFilter)}
                    className="h-7 px-2 bg-white border border-slate-300 rounded-md"
                  >
                    <option value="all">الحالة: الكل</option>
                    <option value="كامل">إنتاج كامل</option>
                    <option value="جزئي">إنتاج جزئي</option>
                  </select>
                  <select
                    value={typeFilter}
                    onChange={(e) => setTypeFilter(e.target.value as typeof typeFilter)}
                    className="h-7 px-2 bg-white border border-slate-300 rounded-md"
                  >
                    <option value="all">النوع: الكل</option>
                    <option value="باب">باب</option>
                    <option value="جرجوبة">جرجوبة</option>
                    <option value="كفرات">كفرات</option>
                  </select>
                </div>
              </div>
              <div className="overflow-x-auto max-h-64 print:max-h-none">
                <table className="w-full text-right border-collapse text-xs">
                  <thead className="bg-slate-100 border-b border-slate-200 text-slate-700 sticky top-0 print:static">
                    <tr>
                      <th className="py-2 px-2.5">تاريخ</th>
                      <th className="py-2 px-2.5 text-center">رقم الطلب</th>
                      <th className="py-2 px-2.5 text-center">العدد</th>
                      <th className="py-2 px-2.5 text-center">القياس</th>
                      <th className="py-2 px-2.5">اللون</th>
                      <th className="py-2 px-2.5">الموديل</th>
                      <th className="py-2 px-2.5 text-center">النوع</th>
                      <th className="py-2 px-2.5 text-center">الحالة</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {prodRows.length === 0 ? (
                      <tr>
                        <td colSpan={8} className="py-6 text-center text-slate-400">
                          لا توجد حركات إنتاج مطابقة للتاريخ أو الفلاتر المحددة.
                        </td>
                      </tr>
                    ) : (
                      prodRows.map((row) => (
                        <tr key={row.id} className="hover:bg-slate-50">
                          <td className="py-1.5 px-2.5 font-mono-tabular whitespace-nowrap">{row.date}</td>
                          <td className="py-1.5 px-2.5 text-center font-mono-tabular font-bold text-slate-900 whitespace-nowrap">
                            {row.orderNumber} #
                          </td>
                          <td className="py-1.5 px-2.5 text-center font-mono-tabular font-bold text-teal-800">
                            {row.qty}
                          </td>
                          <td className="py-1.5 px-2.5 text-center font-mono-tabular">{row.measure}</td>
                          <td className="py-1.5 px-2.5">{row.color}</td>
                          <td className="py-1.5 px-2.5 font-mono-tabular">{row.model || '—'}</td>
                          <td className="py-1.5 px-2.5 text-center font-semibold">{row.itemType}</td>
                          <td className="py-1.5 px-2.5 text-center">
                            <span
                              className={`inline-block px-2 py-0.5 rounded text-[11px] font-bold ${
                                row.status === 'كامل'
                                  ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                                  : 'bg-amber-50 text-amber-800 border border-amber-200'
                              }`}
                            >
                              {row.status}
                            </span>
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>
            </div>

            {/* Section B: Surplus Production Stock Table */}
            <div className="border border-slate-200 rounded-xl overflow-hidden bg-white">
              <div className="px-3.5 py-2.5 bg-teal-50/70 border-b border-teal-200 flex items-center justify-between gap-2">
                <div className="font-bold text-xs sm:text-sm text-teal-950 flex items-center gap-2">
                  <Boxes className="w-4 h-4 text-teal-700" />
                  <span>كشف الإنتاج المخزني — الفائض ({surplusRows.length})</span>
                </div>
              </div>
              <div className="overflow-x-auto max-h-56 print:max-h-none">
                <table className="w-full text-right border-collapse text-xs">
                  <thead className="bg-slate-100 border-b border-slate-200 text-slate-700 sticky top-0 print:static">
                    <tr>
                      <th className="py-2 px-2.5">تاريخ</th>
                      <th className="py-2 px-2.5 text-center">رقم الطلب</th>
                      <th className="py-2 px-2.5 text-center">العدد</th>
                      <th className="py-2 px-2.5 text-center">القياس</th>
                      <th className="py-2 px-2.5">اللون</th>
                      <th className="py-2 px-2.5">الموديل</th>
                      <th className="py-2 px-2.5 text-center">النوع</th>
                      <th className="py-2 px-2.5">الملاحظات</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {surplusRows.length === 0 ? (
                      <tr>
                        <td colSpan={8} className="py-5 text-center text-slate-400">
                          لا يوجد فائض إنتاج مخزني مطابق للفترة المحددة.
                        </td>
                      </tr>
                    ) : (
                      surplusRows.map((s) => (
                        <tr key={s.id} className="hover:bg-slate-50">
                          <td className="py-1.5 px-2.5 font-mono-tabular whitespace-nowrap">{s.createdDate}</td>
                          <td className="py-1.5 px-2.5 text-center font-mono-tabular font-bold text-slate-900 whitespace-nowrap">
                            {s.sourceOrderNo} #
                          </td>
                          <td className="py-1.5 px-2.5 text-center font-mono-tabular font-bold text-teal-700">
                            {s.qty}
                          </td>
                          <td className="py-1.5 px-2.5 text-center font-mono-tabular">{s.measure || '—'}</td>
                          <td className="py-1.5 px-2.5">{s.color || '—'}</td>
                          <td className="py-1.5 px-2.5 font-mono-tabular">{s.model || '—'}</td>
                          <td className="py-1.5 px-2.5 text-center font-semibold">{s.itemType}</td>
                          <td className="py-1.5 px-2.5 text-slate-500">{s.notes || '—'}</td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>
            </div>

            {/* Section C: General Inventory Summary (الجرد العام) */}
            <div className="border border-slate-200 rounded-xl p-3.5 bg-slate-50/70 space-y-2.5">
              <div className="text-xs sm:text-sm font-bold text-slate-900">
                الجرد العام للإنتاج والمخزون ({dateRangeLabel})
              </div>
              <div className="grid grid-cols-2 lg:grid-cols-5 gap-2.5">
                <div className="bg-white border border-sky-200 rounded-lg p-3">
                  <div className="text-xs font-bold text-sky-900">أبواب CNC</div>
                  <div className="font-mono-tabular text-xl font-bold text-sky-800 mt-0.5">
                    {inventorySummary.totalCncDoors}
                  </div>
                  <div className="text-[11px] text-slate-500 font-mono-tabular mt-0.5">
                    منفذ {inventorySummary.execCncDoors} · مخزون فائض {inventorySummary.stockCncDoors}
                  </div>
                </div>
                <div className="bg-white border border-amber-200 rounded-lg p-3">
                  <div className="text-xs font-bold text-amber-900">أبواب جاهزة</div>
                  <div className="font-mono-tabular text-xl font-bold text-amber-800 mt-0.5">
                    {inventorySummary.totalReadyDoors}
                  </div>
                  <div className="text-[11px] text-slate-500 font-mono-tabular mt-0.5">
                    منفذ {inventorySummary.execReadyDoors} · مخزون فائض {inventorySummary.stockReadyDoors}
                  </div>
                </div>
                <div className="bg-white border border-teal-200 rounded-lg p-3">
                  <div className="text-xs font-bold text-teal-900">الجراجيب</div>
                  <div className="font-mono-tabular text-xl font-bold text-teal-800 mt-0.5">
                    {inventorySummary.totalJar}
                  </div>
                  <div className="text-[11px] text-slate-500 font-mono-tabular mt-0.5">
                    منفذ {inventorySummary.execJar} · مخزون فائض {inventorySummary.stockJar}
                  </div>
                </div>
                <div className="bg-white border border-indigo-200 rounded-lg p-3">
                  <div className="text-xs font-bold text-indigo-900">الكفرات</div>
                  <div className="font-mono-tabular text-xl font-bold text-indigo-800 mt-0.5">
                    {inventorySummary.totalCov}
                  </div>
                  <div className="text-[11px] text-slate-500 font-mono-tabular mt-0.5">
                    منفذ {inventorySummary.execCov} · مخزون فائض {inventorySummary.stockCov}
                  </div>
                </div>
                <div className="col-span-2 lg:col-span-1 bg-white border border-emerald-300 rounded-lg p-3 flex flex-col justify-between gap-2">
                  <div>
                    <div className="flex items-center justify-between gap-1">
                      <span className="text-[11px] font-bold text-emerald-900">الجرجوب بالمتر</span>
                      <span className="font-mono-tabular text-xs font-bold text-emerald-800">
                        {inventorySummary.standaloneJarMeters} م · {inventorySummary.standaloneJarQty} عدد
                      </span>
                    </div>
                    <div className="text-[10px] text-slate-500 font-mono-tabular mt-0.5">
                      الكل مع الملحق: {inventorySummary.totalJarMeters} م ({inventorySummary.totalJar} عدد)
                    </div>
                  </div>
                  <div className="border-t border-emerald-100 pt-1.5">
                    <div className="flex items-center justify-between gap-1">
                      <span className="text-[11px] font-bold text-emerald-900">الكفر بالمتر</span>
                      <span className="font-mono-tabular text-xs font-bold text-emerald-800">
                        {inventorySummary.standaloneCovMeters} م · {inventorySummary.standaloneCovQty} عدد
                      </span>
                    </div>
                    <div className="text-[10px] text-slate-500 font-mono-tabular mt-0.5">
                      الكل مع الملحق: {inventorySummary.totalCovMeters} م ({inventorySummary.totalCov} عدد)
                    </div>
                  </div>
                </div>
              </div>
            </div>
          </div>

          {/* Breakdowns (also visible on print below) */}
          <div className={activeTab === 'breakdowns' ? 'grid grid-cols-1 md:grid-cols-2 gap-5' : 'hidden print:grid print:grid-cols-2 print:gap-5'}>
            <div>
              <h3 className="text-xs font-bold text-slate-800 mb-2">التوزيع حسب المحافظة</h3>
              <div className="border border-slate-200 rounded-lg divide-y divide-slate-100">
                {stats.govList.map(([gov, info]) => (
                  <div key={gov} className="px-3 py-2 flex items-center justify-between text-xs">
                    <span className="font-medium text-slate-800">{gov}</span>
                    <span className="font-mono-tabular text-slate-600">
                      {info.count} طلب{canFinance ? ` · $${formatUsd(info.totalUsd)}` : ''}
                    </span>
                  </div>
                ))}
              </div>
            </div>

            <div>
              <h3 className="text-xs font-bold text-slate-800 mb-2">عدد الأبواب حسب الموديل</h3>
              <div className="border border-slate-200 rounded-lg divide-y divide-slate-100">
                {stats.modelList.map(([mdl, doors]) => (
                  <div key={mdl} className="px-3 py-2 flex items-center justify-between text-xs">
                    <span className="font-medium text-slate-800">{mdl}</span>
                    <span className="font-mono-tabular font-semibold text-slate-900">
                      {doors} باب
                    </span>
                  </div>
                ))}
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 2. Dropdown Lists Editor Modal (تعديل القوائم)                             */
/* -------------------------------------------------------------------------- */

interface DropdownListsModalProps {
  lists: DropdownLists;
  onUpdateLists: (updated: DropdownLists) => void;
  onClose: () => void;
}

type ListCategory = keyof DropdownLists;

const categoryLabels: { key: ListCategory; label: string }[] = [
  { key: 'sizes', label: 'القياسات' },
  { key: 'models', label: 'الموديلات' },
  { key: 'colors', label: 'الألوان' },
  { key: 'lockTypes', label: 'أنواع الكيلون' },
  { key: 'governorates', label: 'المحافظات' },
];

export const DropdownListsModal: React.FC<DropdownListsModalProps> = ({
  lists,
  onUpdateLists,
  onClose,
}) => {
  const [activeTab, setActiveTab] = useState<ListCategory>('sizes');
  const [newItem, setNewItem] = useState('');

  const handleAdd = (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = newItem.trim();
    if (!trimmed) return;
    if (lists[activeTab].includes(trimmed)) {
      setNewItem('');
      return;
    }
    onUpdateLists({
      ...lists,
      [activeTab]: [...lists[activeTab], trimmed],
    });
    setNewItem('');
  };

  const handleRemove = (item: string) => {
    onUpdateLists({
      ...lists,
      [activeTab]: lists[activeTab].filter((v) => v !== item),
    });
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[2px] flex items-center justify-center p-4">
      <div className="bg-white border border-slate-200 rounded-xl w-full max-w-xl max-h-[85vh] flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between bg-slate-50">
          <div className="flex items-center gap-2">
            <ListChecks className="w-4 h-4 text-teal-700" />
            <h2 className="text-sm font-bold text-slate-900">تعديل القوائم المنسدلة</h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-500 hover:text-slate-900 rounded-lg hover:bg-slate-200/60 transition-colors cursor-pointer"
            aria-label="إغلاق"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 space-y-4 overflow-y-auto">
          <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-lg">
            {categoryLabels.map((cat) => (
              <button
                key={cat.key}
                type="button"
                onClick={() => setActiveTab(cat.key)}
                className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                  activeTab === cat.key
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {cat.label}
              </button>
            ))}
          </div>

          <form onSubmit={handleAdd} className="flex items-center gap-2">
            <input
              type="text"
              value={newItem}
              onChange={(e) => setNewItem(e.target.value)}
              placeholder={`أضف خياراً جديداً إلى ${categoryLabels.find((c) => c.key === activeTab)?.label}...`}
              className="flex-1 h-9 px-3 text-sm bg-white border border-slate-200 rounded-lg text-slate-900 focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15"
            />
            <button
              type="submit"
              className="inline-flex items-center gap-1.5 px-4 h-9 text-xs font-semibold text-white bg-teal-700 rounded-lg hover:bg-teal-800 transition-colors whitespace-nowrap cursor-pointer"
            >
              <Plus className="w-3.5 h-3.5" />
              <span>إضافة</span>
            </button>
          </form>

          <div className="border border-slate-200 rounded-lg divide-y divide-slate-100 max-h-64 overflow-y-auto">
            {lists[activeTab].length === 0 ? (
              <div className="p-4 text-center text-xs text-slate-500">
                لا توجد عناصر في هذه القائمة حالياً.
              </div>
            ) : (
              lists[activeTab].map((item) => (
                <div
                  key={item}
                  className="px-3.5 py-2 flex items-center justify-between text-xs text-slate-800 hover:bg-slate-50"
                >
                  <span>{item}</span>
                  <button
                    type="button"
                    onClick={() => handleRemove(item)}
                    className="p-1 text-slate-400 hover:text-rose-600 rounded transition-colors cursor-pointer"
                    aria-label={`حذف ${item}`}
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </div>
              ))
            )}
          </div>
        </div>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 3. Alerts Modal (مركز التنبيهات الحديث والمتكامل)                           */
/* -------------------------------------------------------------------------- */

interface AlertsModalProps {
  orders: DoorOrder[];
  warehouseItems: WarehouseItem[];
  canSiraj?: boolean;
  canWarehouse?: boolean;
  canFinance?: boolean;
  onSelectOrder: (order: DoorOrder) => void;
  onOpenSiraj: (order: DoorOrder) => void;
  onOpenWarehouse: () => void;
  onClose: () => void;
}

export const AlertsModal: React.FC<AlertsModalProps> = ({
  orders,
  warehouseItems,
  canSiraj = true,
  canWarehouse = true,
  canFinance = true,
  onSelectOrder,
  onOpenSiraj,
  onOpenWarehouse,
  onClose,
}) => {
  const [tab, setTab] = useState<'all' | 'siraj' | 'overdue' | 'upcoming' | 'warehouse'>('all');

  const { pendingSiraj, overdueList, upcomingList, criticalWarehouse } = useMemo(() => {
    const sirajList = orders
      .filter((order) => isOrderPendingSiraj(order))
      .map((order) => ({ order, calc: calculateOrder(order) }));

    const allSchedule = orders
      .map((order) => ({ order, calc: calculateOrder(order) }))
      .sort((a, b) => a.calc.alertDaysDiff - b.calc.alertDaysDiff);

    return {
      pendingSiraj: sirajList,
      overdueList: allSchedule.filter((x) => x.calc.alertState === 'overdue'),
      upcomingList: allSchedule.filter((x) => x.calc.alertState === 'upcoming'),
      criticalWarehouse: computeCriticalWarehouseItems(warehouseItems),
    };
  }, [orders, warehouseItems]);

  const totalAlerts =
    pendingSiraj.length + overdueList.length + upcomingList.length + criticalWarehouse.length;

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[2px] flex items-center justify-center p-3 sm:p-4">
      <div className="bg-white border border-slate-200 rounded-xl w-full max-w-4xl max-h-[88vh] flex flex-col overflow-hidden">
        {/* Header */}
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between bg-slate-50">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-lg bg-amber-100 text-amber-700 flex items-center justify-center">
              <Bell className="w-4 h-4" />
            </div>
            <div>
              <h2 className="text-sm sm:text-base font-bold text-slate-900">
                مركز التنبيهات والمبيعات ونواقص المخزن
              </h2>
              <p className="text-[11px] text-slate-500">
                إجمالي التنبيهات النشطة: <strong className="font-mono-tabular text-slate-800">{totalAlerts}</strong>
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-500 hover:text-slate-900 rounded-lg hover:bg-slate-200/60 transition-colors cursor-pointer"
            aria-label="إغلاق"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 sm:p-5 overflow-y-auto space-y-4">
          {/* 4 Interactive KPI Summary Cards */}
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-2.5">
            <button
              type="button"
              onClick={() => setTab('siraj')}
              className={`p-3 rounded-xl border text-right transition-colors cursor-pointer ${
                tab === 'siraj'
                  ? 'bg-indigo-50 border-indigo-400'
                  : 'bg-white border-slate-200 hover:bg-indigo-50/40'
              }`}
            >
              <div className="text-[11px] font-semibold text-indigo-800">بانتظار السراج</div>
              <div className="font-mono-tabular text-2xl font-bold text-indigo-900 mt-0.5">
                {pendingSiraj.length}
              </div>
              <div className="text-[10px] text-slate-500 mt-0.5">طلبات مكتملة الاستلام</div>
            </button>

            <button
              type="button"
              onClick={() => setTab('overdue')}
              className={`p-3 rounded-xl border text-right transition-colors cursor-pointer ${
                tab === 'overdue'
                  ? 'bg-rose-50 border-rose-400'
                  : 'bg-white border-slate-200 hover:bg-rose-50/40'
              }`}
            >
              <div className="text-[11px] font-semibold text-rose-800">طلبات متأخرة</div>
              <div className="font-mono-tabular text-2xl font-bold text-rose-700 mt-0.5">
                {overdueList.length}
              </div>
              <div className="text-[10px] text-slate-500 mt-0.5">تجاوزت موعد التسليم</div>
            </button>

            <button
              type="button"
              onClick={() => setTab('upcoming')}
              className={`p-3 rounded-xl border text-right transition-colors cursor-pointer ${
                tab === 'upcoming'
                  ? 'bg-amber-50 border-amber-400'
                  : 'bg-white border-slate-200 hover:bg-amber-50/40'
              }`}
            >
              <div className="text-[11px] font-semibold text-amber-800">قريبة التسليم</div>
              <div className="font-mono-tabular text-2xl font-bold text-amber-700 mt-0.5">
                {upcomingList.length}
              </div>
              <div className="text-[10px] text-slate-500 mt-0.5">خلال 3 أيام أو اليوم</div>
            </button>

            <button
              type="button"
              onClick={() => setTab('warehouse')}
              className={`p-3 rounded-xl border text-right transition-colors cursor-pointer ${
                tab === 'warehouse'
                  ? 'bg-rose-50 border-rose-400'
                  : 'bg-white border-slate-200 hover:bg-rose-50/40'
              }`}
            >
              <div className="text-[11px] font-semibold text-slate-700">نواقص المخزن</div>
              <div className="font-mono-tabular text-2xl font-bold text-rose-700 mt-0.5">
                {criticalWarehouse.length}
              </div>
              <div className="text-[10px] text-slate-500 mt-0.5">مواد وصلت الحد الحرج</div>
            </button>
          </div>

          {/* Filter Tabs */}
          <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-lg text-xs">
            {[
              { id: 'all', label: `الكل (${totalAlerts})` },
              { id: 'siraj', label: `السراج (${pendingSiraj.length})` },
              { id: 'overdue', label: `متأخرة (${overdueList.length})` },
              { id: 'upcoming', label: `قريبة (${upcomingList.length})` },
              { id: 'warehouse', label: `المخزن الحرج (${criticalWarehouse.length})` },
            ].map((t) => (
              <button
                key={t.id}
                type="button"
                onClick={() => setTab(t.id as typeof tab)}
                className={`px-3 py-1.5 rounded-md font-semibold cursor-pointer ${
                  tab === t.id ? 'bg-white text-slate-900 shadow-xs' : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {t.label}
              </button>
            ))}
          </div>

          {totalAlerts === 0 && (
            <div className="py-10 text-center border border-slate-200 rounded-xl bg-emerald-50/40">
              <CheckCircle2 className="w-8 h-8 text-emerald-600 mx-auto mb-2" />
              <p className="text-sm font-bold text-slate-900">كل الأمور مستقرة حالياً</p>
              <p className="text-xs text-slate-500 mt-1">لا توجد طلبات متأخرة أو نواقص حرجة أو فواتير معلقة للسراج.</p>
            </div>
          )}

          {/* 1. Al-Siraj Pending */}
          {(tab === 'all' || tab === 'siraj') && pendingSiraj.length > 0 && (
            <div className="border border-indigo-200 rounded-xl overflow-hidden">
              <div className="px-4 py-2.5 bg-indigo-50 border-b border-indigo-200 flex items-center gap-2 text-xs font-bold text-indigo-950">
                <Receipt className="w-4 h-4 text-indigo-700" />
                <span>مستلم بالكامل — بانتظار البيع في برنامج السراج ({pendingSiraj.length})</span>
              </div>
              <div className="divide-y divide-indigo-100">
                {pendingSiraj.map(({ order, calc }) => (
                  <div key={order.id} className="px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 bg-white hover:bg-indigo-50/30">
                    <div className="min-w-0">
                      <div className="text-xs font-bold text-slate-900">
                        <span className="font-mono-tabular">#{order.orderNumber}</span> · {order.customerName}
                      </div>
                      {canFinance && (
                        <div className="text-[11px] text-slate-500 font-mono-tabular mt-0.5">
                          الإجمالي ${formatUsd(calc.totalUsd)} · المدفوع ${formatUsd(calc.depositUsd)} · الباقي ${formatUsd(calc.remainingUsd)}
                        </div>
                      )}
                    </div>
                    <div className="flex items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() => {
                          onSelectOrder(order);
                          onClose();
                        }}
                        className="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 cursor-pointer"
                      >
                        عرض الطلب
                      </button>
                      {canSiraj && (
                        <button
                          type="button"
                          onClick={() => {
                            onClose();
                            onOpenSiraj(order);
                          }}
                          className="px-3 py-1.5 text-xs font-semibold text-white bg-indigo-700 rounded-lg hover:bg-indigo-800 cursor-pointer"
                        >
                          تأكيد السراج
                        </button>
                      )}
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* 2. Overdue & Upcoming Schedule */}
          {(tab === 'all' || tab === 'overdue' || tab === 'upcoming') &&
            (tab === 'overdue' ? overdueList : tab === 'upcoming' ? upcomingList : [...overdueList, ...upcomingList]).length > 0 && (
              <div className="border border-slate-200 rounded-xl overflow-hidden">
                <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex items-center gap-2 text-xs font-bold text-slate-900">
                  <Clock className="w-4 h-4 text-amber-600" />
                  <span>تنبيهات مواعيد التسليم</span>
                </div>
                <div className="divide-y divide-slate-100">
                  {(tab === 'overdue' ? overdueList : tab === 'upcoming' ? upcomingList : [...overdueList, ...upcomingList]).map(
                    ({ order, calc }) => (
                      <div
                        key={order.id}
                        className="px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 bg-white hover:bg-slate-50"
                      >
                        <div className="min-w-0">
                          <div className="flex items-center gap-2 text-xs">
                            <span className="font-mono-tabular font-bold text-slate-900">#{order.orderNumber}</span>
                            <span className="font-semibold text-slate-900">{order.customerName}</span>
                            <span className="text-slate-400">·</span>
                            <span className="font-mono-tabular text-slate-500">التسليم: {order.deliveryDate}</span>
                          </div>
                          <div className="text-[11px] text-slate-500 font-mono-tabular mt-0.5">
                            متبقي {calc.remainingPieces} قطعة{canFinance ? ` · الباقي $${formatUsd(calc.remainingUsd)}` : ''}
                          </div>
                        </div>
                        <div className="flex items-center gap-2">
                          <span
                            className={`inline-flex items-center gap-1 text-xs font-bold font-mono-tabular ${
                              calc.alertState === 'overdue' ? 'text-rose-700' : 'text-amber-700'
                            }`}
                          >
                            {calc.alertState === 'overdue' ? <AlertTriangle className="w-3.5 h-3.5" /> : <Clock className="w-3.5 h-3.5" />}
                            <span>{calc.alertLabel}</span>
                          </span>
                          <button
                            type="button"
                            onClick={() => {
                              onSelectOrder(order);
                              onClose();
                            }}
                            className="px-2.5 py-1 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-100 cursor-pointer"
                          >
                            فتح
                          </button>
                        </div>
                      </div>
                    )
                  )}
                </div>
              </div>
            )}

          {/* 3. Warehouse Critical Stock */}
          {(tab === 'all' || tab === 'warehouse') && criticalWarehouse.length > 0 && (
            <div className="border border-rose-200 rounded-xl overflow-hidden">
              <div className="px-4 py-2.5 bg-rose-50 border-b border-rose-200 flex items-center justify-between gap-2 text-xs font-bold text-rose-950">
                <div className="flex items-center gap-2">
                  <Warehouse className="w-4 h-4 text-rose-700" />
                  <span>نواقص المخزن والحد الحرج ({criticalWarehouse.length})</span>
                </div>
                {canWarehouse && (
                  <button
                    type="button"
                    onClick={() => {
                      onClose();
                      onOpenWarehouse();
                    }}
                    className="px-2.5 py-1 text-xs font-semibold text-white bg-rose-700 rounded-lg hover:bg-rose-800 cursor-pointer"
                  >
                    فتح المخزن
                  </button>
                )}
              </div>
              <div className="divide-y divide-rose-100">
                {criticalWarehouse.map((it) => {
                  const st = getWarehouseItemStatus(it);
                  return (
                    <div key={it.id} className="px-4 py-2.5 flex items-center justify-between gap-2 bg-white text-xs">
                      <div>
                        <span className="font-bold text-slate-900">{it.name}</span>
                        <span className="text-slate-400 mx-1.5">·</span>
                        <span className="text-slate-500">الحد الحرج: {it.minAlert} {it.unit}</span>
                      </div>
                      <div className="font-mono-tabular font-bold text-rose-700">
                        {st.remaining} {it.unit} ({st.label})
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 4. Print Preview Modal (طباعة للعميل / طباعة للإنتاج)                      */
/* -------------------------------------------------------------------------- */

interface PrintPreviewModalProps {
  mode: PrintMode;
  order: DoorOrder;
  canPrintClient?: boolean;
  canPrintProd?: boolean;
  canFinance?: boolean;
  onChangeMode: (mode: 'customer' | 'production') => void;
  onClose: () => void;
}

export const PrintPreviewModal: React.FC<PrintPreviewModalProps> = ({
  mode,
  order,
  canPrintClient = true,
  canPrintProd = true,
  canFinance = true,
  onChangeMode,
  onClose,
}) => {
  const [pdfBusy, setPdfBusy] = useState<'download' | 'share' | null>(null);
  const [pdfNotice, setPdfNotice] = useState<string | null>(null);

  if (!mode) return null;
  const allowCustomer = canPrintClient && canFinance;
  const effectiveMode: 'customer' | 'production' | null =
    mode === 'customer'
      ? allowCustomer
        ? 'customer'
        : canPrintProd
        ? 'production'
        : null
      : canPrintProd
      ? 'production'
      : allowCustomer
      ? 'customer'
      : null;
  if (!effectiveMode) return null;

  const calc = calculateOrder(order);
  const deliveryLogs = order.deliveryLogs ?? [];
  let lastReceiver = '';
  for (const log of deliveryLogs) {
    const nm = (log.receiverName || '').trim();
    if (nm) lastReceiver = nm;
  }
  const lastReceiverText = lastReceiver || (order.receiverName || '').trim();

  const handleExportPdf = async (preferShare: boolean) => {
    setPdfBusy(preferShare ? 'share' : 'download');
    setPdfNotice(null);
    try {
      const result = await downloadOrShareOrderPdf(order, effectiveMode, canFinance, preferShare);
      setPdfNotice(
        result === 'shared'
          ? 'تم فتح قائمة المشاركة بنجاح بصيغة PDF.'
          : 'تم حفظ ملف PDF متوافق مع جميع أجهزة الهاتف والحاسوب.'
      );
    } catch (err) {
      setPdfNotice(err instanceof Error ? err.message : 'تعذّر إنشاء ملف PDF حالياً.');
    } finally {
      setPdfBusy(null);
    }
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[2px] flex items-center justify-center p-2 sm:p-4 print:static print:bg-white print:p-0">
      <div className="bg-white border border-slate-200 rounded-xl w-full max-w-3xl max-h-[92vh] flex flex-col overflow-hidden print:border-none print:max-h-none print:rounded-none">
        {/* Top Modal Controls (hidden when printing) */}
        <div className="px-3 sm:px-5 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50 no-print">
          <div className="flex items-center gap-1 p-1 bg-slate-200/70 rounded-lg">
            {allowCustomer && (
              <button
                type="button"
                onClick={() => onChangeMode('customer')}
                className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors cursor-pointer min-h-10 sm:min-h-0 ${
                  effectiveMode === 'customer' ? 'bg-white text-slate-900 shadow-xs' : 'text-slate-600'
                }`}
              >
                طباعة للعميل (فاتورة)
              </button>
            )}
            {canPrintProd && (
              <button
                type="button"
                onClick={() => onChangeMode('production')}
                className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors cursor-pointer min-h-10 sm:min-h-0 ${
                  effectiveMode === 'production' ? 'bg-white text-slate-900 shadow-xs' : 'text-slate-600'
                }`}
              >
                طباعة للإنتاج (ورشة)
              </button>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-1.5 sm:gap-2">
            <button
              type="button"
              disabled={pdfBusy !== null}
              onClick={() => void handleExportPdf(false)}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 sm:py-1.5 text-xs font-bold text-white bg-teal-700 rounded-lg hover:bg-teal-800 disabled:opacity-60 transition-colors cursor-pointer min-h-10 sm:min-h-0"
            >
              {pdfBusy === 'download' ? (
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <Download className="w-3.5 h-3.5" />
              )}
              <span>حفظ PDF</span>
            </button>
            <button
              type="button"
              disabled={pdfBusy !== null}
              onClick={() => void handleExportPdf(true)}
              className="inline-flex items-center gap-1.5 px-3 py-2 sm:py-1.5 text-xs font-bold text-teal-800 bg-teal-50 border border-teal-200 rounded-lg hover:bg-teal-100 disabled:opacity-60 transition-colors cursor-pointer min-h-10 sm:min-h-0"
            >
              {pdfBusy === 'share' ? (
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <Share2 className="w-3.5 h-3.5" />
              )}
              <span>مشاركة PDF</span>
            </button>
            <button
              type="button"
              onClick={() => window.print()}
              className="inline-flex items-center gap-1.5 px-3 py-2 sm:py-1.5 text-xs font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-100 transition-colors cursor-pointer min-h-10 sm:min-h-0"
            >
              <Printer className="w-3.5 h-3.5" />
              <span className="hidden sm:inline">طباعة مباشرة</span>
            </button>
            <button
              type="button"
              onClick={onClose}
              className="p-2 text-slate-500 hover:text-slate-900 rounded-lg hover:bg-slate-200/60 transition-colors cursor-pointer min-h-10 min-w-10 flex items-center justify-center sm:min-h-0 sm:min-w-0"
              aria-label="إغلاق"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {pdfNotice && (
          <div className="px-4 py-2 text-xs font-semibold bg-teal-50 text-teal-900 border-b border-teal-200 no-print">
            {pdfNotice}
          </div>
        )}

        {/* Printable Sheet Content */}
        <div className="p-4 sm:p-8 overflow-y-auto space-y-5 sm:space-y-6 text-slate-900">
          <div className="flex items-start justify-between border-b-2 border-slate-900 pb-4">
            <div>
              <h1 className="text-lg sm:text-xl font-bold">عطاء الوارث لصناعة الأبواب</h1>
              <p className="text-xs text-slate-600 mt-1">
                {effectiveMode === 'customer' ? 'كشف حساب وفاتورة طلب عميل' : 'استمارة أمر عمل وتصنيع (للورشة)'}
              </p>
            </div>
            <div className="text-left text-xs space-y-1 font-mono-tabular">
              <div>
                <span className="text-slate-500">رقم الطلب: </span>
                <strong className="text-sm">#{order.orderNumber || '—'}</strong>
              </div>
              <div>
                <span className="text-slate-500">تاريخ الطلب: </span>
                <span>{order.orderDate}</span>
              </div>
              <div>
                <span className="text-slate-500">تاريخ التسليم: </span>
                <strong>{order.deliveryDate}</strong>
              </div>
            </div>
          </div>

          {/* Customer / Receiver Metadata */}
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-4 text-xs border border-slate-200 rounded-lg p-3.5 bg-slate-50/50">
            <div>
              <span className="text-slate-500 block">اسم العميل</span>
              <strong className="text-sm">{order.customerName || '—'}</strong>
            </div>
            <div>
              <span className="text-slate-500 block">رقم الهاتف</span>
              <span className="font-mono-tabular font-medium">{order.phone || '—'}</span>
            </div>
            <div>
              <span className="text-slate-500 block">المحافظة</span>
              <span className="font-medium">{order.governorate || '—'}</span>
            </div>
            <div>
              <span className="text-slate-500 block">المستلم / الحالة</span>
              <span className="font-medium">
                {lastReceiverText ? `${lastReceiverText} · ` : ''}
                {order.deliveryStatus}
              </span>
            </div>
          </div>

          {/* Specifications */}
          <div className="grid grid-cols-3 sm:grid-cols-6 gap-3 text-xs border border-slate-200 rounded-lg p-3.5">
            <div>
              <span className="text-slate-500 block">القياس</span>
              <strong>{order.size || '—'}</strong>
            </div>
            <div>
              <span className="text-slate-500 block">الموديل</span>
              <strong>{order.model || '—'}</strong>
            </div>
            <div>
              <span className="text-slate-500 block">اللون</span>
              <strong>{order.color || '—'}</strong>
            </div>
            <div>
              <span className="text-slate-500 block">طول الجرجوبة</span>
              <strong className="font-mono-tabular">{order.jarjoobaLength || '—'}</strong>
            </div>
            <div>
              <span className="text-slate-500 block">طول الكفرات</span>
              <strong className="font-mono-tabular">{order.coversLength || '—'}</strong>
            </div>
            <div>
              <span className="text-slate-500 block">عرض الجرجوبة</span>
              <strong className="font-mono-tabular">{order.jarjoobaWidth || '—'}</strong>
            </div>
          </div>

          {/* Items Table */}
          <div className="overflow-x-auto">
            <table className="w-full text-right border border-slate-200 text-xs">
              <thead className="bg-slate-100 border-b border-slate-200">
                <tr>
                  <th className="py-2 px-3">الصنف</th>
                  <th className="py-2 px-3 text-center">العدد المطلوب</th>
                  {effectiveMode === 'production' ? (
                    <th className="py-2 px-3 text-center">المستلم فعلياً</th>
                  ) : (
                    <>
                      <th className="py-2 px-3 text-center">سعر الوحدة ($)</th>
                      <th className="py-2 px-3 text-left">الإجمالي ($)</th>
                    </>
                  )}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                <tr>
                  <td className="py-2 px-3 font-medium">الأبواب</td>
                  <td className="py-2 px-3 text-center font-mono-tabular">{order.doorsCount}</td>
                  {effectiveMode === 'production' ? (
                    <td className="py-2 px-3 text-center font-mono-tabular">{order.deliveredDoors}</td>
                  ) : (
                    <>
                      <td className="py-2 px-3 text-center font-mono-tabular">${formatUsd(order.doorPriceUsd)}</td>
                      <td className="py-2 px-3 text-left font-mono-tabular font-semibold">${formatUsd(calc.doorsSubtotalUsd)}</td>
                    </>
                  )}
                </tr>
                <tr>
                  <td className="py-2 px-3 font-medium">الجراجيب</td>
                  <td className="py-2 px-3 text-center font-mono-tabular">{order.jarjoobaCount}</td>
                  {effectiveMode === 'production' ? (
                    <td className="py-2 px-3 text-center font-mono-tabular">{order.deliveredJarjooba}</td>
                  ) : (
                    <>
                      <td className="py-2 px-3 text-center font-mono-tabular">${formatUsd(order.jarjoobaPriceUsd)}</td>
                      <td className="py-2 px-3 text-left font-mono-tabular font-semibold">${formatUsd(calc.jarjoobaSubtotalUsd)}</td>
                    </>
                  )}
                </tr>
                <tr>
                  <td className="py-2 px-3 font-medium">الكفرات</td>
                  <td className="py-2 px-3 text-center font-mono-tabular">{order.coversCount}</td>
                  {effectiveMode === 'production' ? (
                    <td className="py-2 px-3 text-center font-mono-tabular">{order.deliveredCovers}</td>
                  ) : (
                    <>
                      <td className="py-2 px-3 text-center font-mono-tabular">${formatUsd(order.coversPriceUsd)}</td>
                      <td className="py-2 px-3 text-left font-mono-tabular font-semibold">${formatUsd(calc.coversSubtotalUsd)}</td>
                    </>
                  )}
                </tr>
                <tr>
                  <td className="py-2 px-3 font-medium">الكيلون ({order.lockType || '—'})</td>
                  <td className="py-2 px-3 text-center font-mono-tabular">{order.lockCount}</td>
                  {effectiveMode === 'production' ? (
                    <td className="py-2 px-3 text-center font-mono-tabular">—</td>
                  ) : (
                    <>
                      <td className="py-2 px-3 text-center font-mono-tabular">${formatUsd(order.lockPriceUsd)}</td>
                      <td className="py-2 px-3 text-left font-mono-tabular font-semibold">${formatUsd(calc.lockSubtotalUsd)}</td>
                    </>
                  )}
                </tr>
              </tbody>
            </table>
          </div>

          {/* Financial Summary (Customer mode) or Door Image + Notes (Production mode) */}
          {effectiveMode === 'customer' ? (
            <div className="grid grid-cols-1 sm:grid-cols-4 gap-3 items-stretch">
              <div
                className={`${
                  order.doorImage ? 'sm:col-span-3' : 'sm:col-span-4'
                } grid grid-cols-3 border border-slate-300 rounded-lg divide-x divide-x-reverse divide-slate-200 bg-slate-50`}
              >
                <div className="p-3">
                  <div className="text-[11px] text-slate-500">المبلغ الكلي ($)</div>
                  <div className="font-mono-tabular text-base font-bold text-slate-900">
                    ${formatUsd(calc.totalUsd)}
                  </div>
                </div>
                <div className="p-3">
                  <div className="text-[11px] text-slate-500">العربون / المدفوع ($)</div>
                  <div className="font-mono-tabular text-base font-bold text-emerald-700">
                    ${formatUsd(calc.depositUsd)}
                  </div>
                </div>
                <div className="p-3">
                  <div className="text-[11px] text-slate-500">المتبقي ($)</div>
                  <div className="font-mono-tabular text-base font-bold text-rose-700">
                    ${formatUsd(calc.remainingUsd)}
                  </div>
                </div>
              </div>
              {order.doorImage && (
                <div className="border border-slate-200 rounded-lg p-1.5 bg-white flex items-center justify-center">
                  <img
                    src={order.doorImage}
                    alt="صورة الباب"
                    referrerPolicy="no-referrer"
                    className="w-full h-24 object-contain rounded"
                  />
                </div>
              )}
            </div>
          ) : (
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-4 items-start">
              <div className="sm:col-span-2 border border-slate-200 rounded-lg p-3.5 text-xs">
                <div className="font-bold text-slate-700 mb-1">تفاصيل وملاحظات الورشة</div>
                <p className="text-slate-700 whitespace-pre-wrap leading-relaxed">
                  {order.notes || 'لا توجد ملاحظات إضافية مسجلة لهذا الطلب.'}
                </p>
              </div>
              <div className="border border-slate-200 rounded-lg p-2 text-center">
                {order.doorImage ? (
                  <img
                    src={order.doorImage}
                    alt="صورة الباب للتصنيع"
                    referrerPolicy="no-referrer"
                    className="w-full h-36 object-contain rounded"
                  />
                ) : (
                  <div className="h-36 flex items-center justify-center text-xs text-slate-400">
                    لا توجد صورة مرفقة
                  </div>
                )}
              </div>
            </div>
          )}

          {effectiveMode === 'customer' && (
            <div className="border border-slate-200 rounded-lg p-3 bg-slate-50/70 flex flex-wrap items-center justify-between gap-2 text-xs">
              <div>
                <span className="text-slate-500">المستلم: </span>
                <strong className="text-slate-900">{lastReceiverText || '—'}</strong>
              </div>
              <div className="font-mono-tabular text-slate-600">
                المستلم: أبواب {order.deliveredDoors} · جراجيب {order.deliveredJarjooba} · كفرات {order.deliveredCovers}
              </div>
            </div>
          )}

          {effectiveMode === 'customer' && (order.paymentLogs?.length ?? 0) > 0 && (
            <div className="border border-slate-200 rounded-lg overflow-hidden text-xs">
              <div className="px-3 py-1.5 bg-slate-100 border-b border-slate-200 font-bold text-slate-800">
                سجل الدفعات المستلمة ({order.paymentLogs!.length})
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-right border-collapse">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                    <tr>
                      <th className="py-1.5 px-2.5 text-center">التاريخ</th>
                      <th className="py-1.5 px-2.5 text-center">المبلغ</th>
                      <th className="py-1.5 px-2.5 text-center">المعادل ($)</th>
                      <th className="py-1.5 px-2.5">ملاحظات</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {order.paymentLogs!.map((pl) => (
                      <tr key={pl.id}>
                        <td className="py-1.5 px-2.5 text-center font-mono-tabular">{pl.date}</td>
                        <td className="py-1.5 px-2.5 text-center font-mono-tabular font-semibold">
                          {pl.currency === 'USD' ? `$${formatUsd(pl.amount)}` : `${formatIqd(pl.amount)} د.ع`}
                        </td>
                        <td className="py-1.5 px-2.5 text-center font-mono-tabular text-emerald-700 font-bold">
                          ${formatUsd(pl.amountUsd)}
                        </td>
                        <td className="py-1.5 px-2.5 text-slate-600">{pl.notes || '—'}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {effectiveMode === 'customer' && order.notes && (
            <div className="text-xs text-slate-600 border-t border-slate-200 pt-3">
              <strong>ملاحظات:</strong> {order.notes}
            </div>
          )}

          {effectiveMode === 'customer' && deliveryLogs.length > 0 && (
            <div className="pt-6 mt-6 border-t-2 border-dashed border-slate-300 print:border-t-0 print:mt-0 print:pt-4 print:break-before-page space-y-3 text-xs">
              <div className="flex flex-wrap items-center justify-between gap-2 border-b-2 border-slate-900 pb-2.5">
                <strong className="text-sm text-slate-900">
                  سجل وجبات الاستلام — طلب #{order.orderNumber || '—'} ({order.customerName || '—'})
                </strong>
                <span className="font-semibold text-slate-700">
                  المستلم الأخير: {lastReceiverText || '—'}
                </span>
              </div>
              <div className="border border-slate-200 rounded-lg overflow-hidden bg-white">
                <table className="w-full text-right border-collapse">
                  <thead className="bg-slate-100 border-b border-slate-200 text-slate-700">
                    <tr>
                      <th className="py-2 px-2.5 text-center">الوجبة</th>
                      <th className="py-2 px-2.5 text-center">التاريخ</th>
                      <th className="py-2 px-2.5">اسم المستلم</th>
                      <th className="py-2 px-2.5 text-center">أبواب</th>
                      <th className="py-2 px-2.5 text-center">جراجيب</th>
                      <th className="py-2 px-2.5 text-center">كفرات</th>
                      <th className="py-2 px-2.5">ملاحظات</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {deliveryLogs.map((log, idx) => (
                      <tr key={log.id}>
                        <td className="py-2 px-2.5 text-center font-mono-tabular">{idx + 1}</td>
                        <td className="py-2 px-2.5 text-center font-mono-tabular">{log.date || '—'}</td>
                        <td className="py-2 px-2.5 font-semibold text-slate-900">{log.receiverName || '—'}</td>
                        <td className="py-2 px-2.5 text-center font-mono-tabular">{log.doorsQty}</td>
                        <td className="py-2 px-2.5 text-center font-mono-tabular">{log.jarjoobaQty}</td>
                        <td className="py-2 px-2.5 text-center font-mono-tabular">{log.coversQty}</td>
                        <td className="py-2 px-2.5 text-slate-600">{log.notes || '—'}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 5. Delivery Quantities Modal (نافذة تسجيل الكميات المستلمة وتحديث الحالة)   */
/* -------------------------------------------------------------------------- */

interface DeliveryModalProps {
  order: DoorOrder;
  onSaveDelivery: (
    orderId: string,
    deliveredDoors: number,
    deliveredJarjooba: number,
    deliveredCovers: number,
    receiverName: string,
    newStatus: DeliveryStatus,
    deliveryLogs: DeliveryLog[]
  ) => void;
  onClose: () => void;
}

function computeDeliverySummary(order: DoorOrder, logs: DeliveryLog[]) {
  const totDoors = logs.reduce((s, l) => s + (l.doorsQty || 0), 0);
  const totJar = logs.reduce((s, l) => s + (l.jarjoobaQty || 0), 0);
  const totCov = logs.reduce((s, l) => s + (l.coversQty || 0), 0);
  let lastReceiver = '';
  for (const l of logs) {
    const nm = (l.receiverName || '').trim();
    if (nm) lastReceiver = nm;
  }
  const totalRequired =
    (order.doorsCount || 0) + (order.jarjoobaCount || 0) + (order.coversCount || 0);
  const totalDelivered = totDoors + totJar + totCov;

  let status: DeliveryStatus = 'قيد التصنيع';
  if (totalDelivered > 0) {
    const doorsDone = (order.doorsCount || 0) === 0 || totDoors >= order.doorsCount;
    const jarDone = (order.jarjoobaCount || 0) === 0 || totJar >= order.jarjoobaCount;
    const covDone = (order.coversCount || 0) === 0 || totCov >= order.coversCount;
    status = totalRequired > 0 && doorsDone && jarDone && covDone ? 'تم الاستلام' : 'مستلم جزئياً';
  }

  return { totDoors, totJar, totCov, lastReceiver, status };
}

export const DeliveryModal: React.FC<DeliveryModalProps> = ({
  order,
  onSaveDelivery,
  onClose,
}) => {
  const initialLogs: DeliveryLog[] = useMemo(() => {
    if (order.deliveryLogs && order.deliveryLogs.length > 0) {
      return order.deliveryLogs;
    }
    if (
      (order.deliveredDoors || 0) > 0 ||
      (order.deliveredJarjooba || 0) > 0 ||
      (order.deliveredCovers || 0) > 0
    ) {
      return [
        {
          id: `deliv-legacy-${order.id}`,
          date: order.deliveryDate || new Date().toISOString().slice(0, 10),
          doorsQty: order.deliveredDoors || 0,
          jarjoobaQty: order.deliveredJarjooba || 0,
          coversQty: order.deliveredCovers || 0,
          receiverName: (order.receiverName || '').trim() || 'مستلم سابق',
          notes: 'استلام مسجل مسبقاً',
        },
      ];
    }
    return [];
  }, [
    order.id,
    order.deliveryLogs,
    order.deliveredDoors,
    order.deliveredJarjooba,
    order.deliveredCovers,
    order.deliveryDate,
    order.receiverName,
  ]);

  const [logs, setLogs] = useState<DeliveryLog[]>(initialLogs);
  const [doorsQty, setDoorsQty] = useState(0);
  const [jarQty, setJarQty] = useState(0);
  const [covQty, setCovQty] = useState(0);
  const [delivDate, setDelivDate] = useState(new Date().toISOString().slice(0, 10));
  const [receiverName, setReceiverName] = useState(order.receiverName || '');
  const [notes, setNotes] = useState('');
  const [formError, setFormError] = useState<string | null>(null);

  const summary = useMemo(() => computeDeliverySummary(order, logs), [order, logs]);
  const producedTotals = useMemo(() => getOrderProducedTotals(order), [order]);

  const remDoors = Math.max(0, (order.doorsCount || 0) - summary.totDoors);
  const remJar = Math.max(0, (order.jarjoobaCount || 0) - summary.totJar);
  const remCov = Math.max(0, (order.coversCount || 0) - summary.totCov);

  const availDoors = Math.max(
    0,
    ((order.doorsCount || 0) > 0 ? Math.min(order.doorsCount, producedTotals.doors) : producedTotals.doors) -
      summary.totDoors
  );
  const availJar = Math.max(
    0,
    ((order.jarjoobaCount || 0) > 0
      ? Math.min(order.jarjoobaCount, producedTotals.jarjooba)
      : producedTotals.jarjooba) - summary.totJar
  );
  const availCov = Math.max(
    0,
    ((order.coversCount || 0) > 0 ? Math.min(order.coversCount, producedTotals.covers) : producedTotals.covers) -
      summary.totCov
  );

  const handleAddBatch = (e: React.FormEvent) => {
    e.preventDefault();
    if (doorsQty <= 0 && jarQty <= 0 && covQty <= 0) {
      setFormError('أدخل كمية واحدة على الأقل للاستلام.');
      return;
    }
    const cleanReceiver = receiverName.trim();
    if (!cleanReceiver) {
      setFormError('يرجى إدخال اسم المستلم لهذه الوجبة.');
      return;
    }

    const checks = [
      {
        label: 'الأبواب',
        nextDel: summary.totDoors + doorsQty,
        ordered: Math.max(0, Number(order.doorsCount) || 0),
        produced: producedTotals.doors,
      },
      {
        label: 'الجراجيب',
        nextDel: summary.totJar + jarQty,
        ordered: Math.max(0, Number(order.jarjoobaCount) || 0),
        produced: producedTotals.jarjooba,
      },
      {
        label: 'الكفرات',
        nextDel: summary.totCov + covQty,
        ordered: Math.max(0, Number(order.coversCount) || 0),
        produced: producedTotals.covers,
      },
    ];
    for (const c of checks) {
      if (c.nextDel > c.ordered) {
        setFormError(`التسليم أكبر من الطلب (${c.label}: المطلوب ${c.ordered}، المسلم ${c.nextDel})`);
        return;
      }
      if (c.nextDel > c.produced) {
        setFormError(`التسليم أكبر من التصنيع (${c.label}: المصنّع ${c.produced}، المسلم ${c.nextDel})`);
        return;
      }
    }
    setFormError(null);

    const nextLogs: DeliveryLog[] = [
      ...logs,
      {
        id: `deliv-${Date.now()}`,
        date: delivDate || new Date().toISOString().slice(0, 10),
        doorsQty: Math.max(0, doorsQty),
        jarjoobaQty: Math.max(0, jarQty),
        coversQty: Math.max(0, covQty),
        receiverName: cleanReceiver,
        notes: notes.trim(),
      },
    ];
    const nextSum = computeDeliverySummary(order, nextLogs);
    setLogs(nextLogs);
    onSaveDelivery(
      order.id,
      nextSum.totDoors,
      nextSum.totJar,
      nextSum.totCov,
      nextSum.lastReceiver,
      nextSum.status,
      nextLogs
    );
    setDoorsQty(0);
    setJarQty(0);
    setCovQty(0);
    setNotes('');
  };

  const handleDeleteLog = (id: string) => {
    const nextLogs = logs.filter((l) => l.id !== id);
    const nextSum = computeDeliverySummary(order, nextLogs);
    setLogs(nextLogs);
    onSaveDelivery(
      order.id,
      nextSum.totDoors,
      nextSum.totJar,
      nextSum.totCov,
      nextSum.lastReceiver,
      nextSum.status,
      nextLogs
    );
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[2px] flex items-center justify-center p-2 sm:p-4">
      <div className="bg-white border border-slate-200 rounded-xl w-full max-w-2xl max-h-[92vh] flex flex-col overflow-hidden">
        <div className="px-4 sm:px-5 py-3 border-b border-slate-200 flex items-center justify-between bg-slate-50">
          <div className="flex items-center gap-2 min-w-0">
            <PackageCheck className="w-5 h-5 text-teal-700 shrink-0" />
            <h2 className="text-sm sm:text-base font-bold text-slate-900 truncate">
              سجل وجبات الاستلام — طلب #{order.orderNumber} ({order.customerName})
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-2 text-slate-500 hover:text-slate-900 rounded-lg hover:bg-slate-200/60 transition-colors cursor-pointer"
            aria-label="إغلاق"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 sm:p-5 space-y-4 overflow-y-auto text-sm">
          {/* Status & Summary Bar */}
          <div className="p-3.5 bg-teal-50 border border-teal-200 rounded-xl flex flex-wrap items-center justify-between gap-2 font-bold">
            <div className="flex items-center gap-2">
              <span
                className={
                  summary.status === 'تم الاستلام'
                    ? 'text-emerald-700'
                    : summary.status === 'مستلم جزئياً'
                    ? 'text-amber-700'
                    : 'text-slate-800'
                }
              >
                الحالة: {summary.status}
              </span>
              <span className="text-slate-300">|</span>
              <span className="font-mono-tabular text-teal-900 text-xs sm:text-sm">
                الأبواب: مستلم {summary.totDoors}/مصنّع {producedTotals.doors}/مطلوب {order.doorsCount} (متاح {availDoors}) · الجراجيب: {summary.totJar}/{producedTotals.jarjooba}/{order.jarjoobaCount} · الكفرات: {summary.totCov}/{producedTotals.covers}/{order.coversCount}
              </span>
            </div>
            <button
              type="button"
              onClick={() => {
                if (availDoors === 0 && availJar === 0 && availCov === 0 && (remDoors > 0 || remJar > 0 || remCov > 0)) {
                  setFormError('لا توجد كمية مصنّعة متاحة للتسليم حالياً. يرجى تسجيل الإنتاج أولاً.');
                  return;
                }
                setFormError(null);
                setDoorsQty(availDoors);
                setJarQty(availJar);
                setCovQty(availCov);
              }}
              className="text-teal-700 hover:underline text-sm cursor-pointer"
            >
              استلام المتاح للتسليم
            </button>
          </div>

          {/* Immutability Policy Notice */}
          <div className="p-2.5 bg-slate-100 border border-slate-200 rounded-lg text-xs font-semibold text-slate-700 flex items-center gap-2">
            <ShieldAlert className="w-4 h-4 text-slate-600 shrink-0" />
            <span>وجبات الاستلام المسجلة ثابتة لمنع التضارب — للتصحيح احذف الوجبة وأدخلها من جديد.</span>
          </div>

          {/* Batch Entry Form */}
          <form onSubmit={handleAddBatch} className="border border-slate-200 rounded-xl p-4 space-y-3 bg-slate-50/60">
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
              <div>
                <label className="block text-sm font-bold text-slate-700 mb-1">أبواب مستلمة</label>
                <input
                  type="number"
                  inputMode="numeric"
                  min={0}
                  placeholder="0"
                  value={doorsQty === 0 ? '' : doorsQty}
                  onChange={(e) => {
                    const raw = e.target.value;
                    setDoorsQty(raw === '' ? 0 : Math.max(0, Math.floor(Number(raw) || 0)));
                  }}
                  className="w-full h-10 px-2.5 text-base font-bold font-mono-tabular bg-white border border-slate-300 rounded-lg placeholder:text-slate-300"
                />
              </div>
              <div>
                <label className="block text-sm font-bold text-slate-700 mb-1">جراجيب مستلمة</label>
                <input
                  type="number"
                  inputMode="numeric"
                  min={0}
                  placeholder="0"
                  value={jarQty === 0 ? '' : jarQty}
                  onChange={(e) => {
                    const raw = e.target.value;
                    setJarQty(raw === '' ? 0 : Math.max(0, Math.floor(Number(raw) || 0)));
                  }}
                  className="w-full h-10 px-2.5 text-base font-bold font-mono-tabular bg-white border border-slate-300 rounded-lg placeholder:text-slate-300"
                />
              </div>
              <div>
                <label className="block text-sm font-bold text-slate-700 mb-1">كفرات مستلمة</label>
                <input
                  type="number"
                  inputMode="numeric"
                  min={0}
                  placeholder="0"
                  value={covQty === 0 ? '' : covQty}
                  onChange={(e) => {
                    const raw = e.target.value;
                    setCovQty(raw === '' ? 0 : Math.max(0, Math.floor(Number(raw) || 0)));
                  }}
                  className="w-full h-10 px-2.5 text-base font-bold font-mono-tabular bg-white border border-slate-300 rounded-lg placeholder:text-slate-300"
                />
              </div>
              <div>
                <label className="block text-sm font-bold text-slate-700 mb-1">تاريخ الاستلام</label>
                <input
                  type="date"
                  value={delivDate}
                  onChange={(e) => setDelivDate(e.target.value)}
                  className="w-full h-10 px-2 text-sm font-bold font-mono-tabular bg-white border border-slate-300 rounded-lg"
                />
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label className="block text-sm font-bold text-slate-700 mb-1">اسم المستلم لهذه الوجبة *</label>
                <input
                  type="text"
                  value={receiverName}
                  onChange={(e) => setReceiverName(e.target.value)}
                  placeholder="أدخل اسم المستلم..."
                  className="w-full h-10 px-3 text-base font-bold bg-white border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-sm font-bold text-slate-700 mb-1">ملاحظات</label>
                <input
                  type="text"
                  value={notes}
                  onChange={(e) => setNotes(e.target.value)}
                  placeholder="ملاحظة الاستلام (اختياري)..."
                  className="w-full h-10 px-3 text-base bg-white border border-slate-300 rounded-lg"
                />
              </div>
            </div>

            {formError && (
              <div className="text-xs font-bold text-rose-700 bg-rose-50 border border-rose-200 rounded-lg px-3 py-2">
                {formError}
              </div>
            )}

            <button
              type="submit"
              className="w-full h-11 sm:h-10 px-4 text-sm font-bold text-white bg-teal-700 rounded-lg hover:bg-teal-800 transition-colors cursor-pointer"
            >
              تسجيل وجبة استلام
            </button>
          </form>

          {/* Last Receiver */}
          <div className="text-sm font-bold text-slate-700">
            المستلم المسجل في الطلب (آخر مستلم):{' '}
            <span className="text-slate-900">{summary.lastReceiver || 'لا يوجد مستلم مسجل بعد'}</span>
          </div>

          {/* Batches Table */}
          <div className="border border-slate-200 rounded-xl overflow-x-auto">
            <table className="w-full text-right border-collapse min-w-[540px]">
              <thead className="bg-slate-50 border-b border-slate-200 text-slate-600 text-xs sm:text-sm">
                <tr>
                  <th className="py-2 px-3">التاريخ</th>
                  <th className="py-2 px-3">اسم المستلم</th>
                  <th className="py-2 px-3 text-center">أبواب</th>
                  <th className="py-2 px-3 text-center">جراجيب</th>
                  <th className="py-2 px-3 text-center">كفرات</th>
                  <th className="py-2 px-3">ملاحظات</th>
                  <th className="py-2 px-2"></th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-xs sm:text-sm">
                {logs.length === 0 ? (
                  <tr>
                    <td colSpan={7} className="py-6 text-center text-slate-400">
                      لا توجد وجبات استلام مسجلة بعد لهذا الطلب.
                    </td>
                  </tr>
                ) : (
                  [...logs].reverse().map((l) => (
                    <tr key={l.id}>
                      <td className="py-2 px-3 font-mono-tabular">{l.date}</td>
                      <td className="py-2 px-3 font-bold text-slate-900">{l.receiverName || '—'}</td>
                      <td className="py-2 px-3 text-center font-mono-tabular font-bold">{l.doorsQty}</td>
                      <td className="py-2 px-3 text-center font-mono-tabular font-bold">{l.jarjoobaQty}</td>
                      <td className="py-2 px-3 text-center font-mono-tabular font-bold">{l.coversQty}</td>
                      <td className="py-2 px-3 text-slate-600">{l.notes || '—'}</td>
                      <td className="py-2 px-2 text-left">
                        <button
                          type="button"
                          onClick={() => handleDeleteLog(l.id)}
                          className="p-1 text-slate-400 hover:text-rose-600 cursor-pointer"
                          title="حذف الدفعة"
                        >
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>

        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex justify-end">
          <button
            type="button"
            onClick={onClose}
            className="px-5 h-9 text-sm font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-100 cursor-pointer"
          >
            إغلاق
          </button>
        </div>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 6. Order Full Details Modal (نافذة عرض تفاصيل الطلب الكاملة)               */
/* -------------------------------------------------------------------------- */

interface OrderDetailsModalProps {
  order: DoorOrder;
  canFinance?: boolean;
  canDelivery?: boolean;
  canPayments?: boolean;
  canProduction?: boolean;
  canSiraj?: boolean;
  canPrintClient?: boolean;
  canPrintProd?: boolean;
  onOpenDelivery: () => void;
  onOpenPayments: () => void;
  onOpenProduction: () => void;
  onOpenSiraj: () => void;
  onPrintCustomer: () => void;
  onPrintProduction: () => void;
  onClose: () => void;
}

export const OrderDetailsModal: React.FC<OrderDetailsModalProps> = ({
  order,
  canFinance = true,
  canDelivery = true,
  canPayments = true,
  canProduction = true,
  canSiraj = true,
  canPrintClient = true,
  canPrintProd = true,
  onOpenDelivery,
  onOpenPayments,
  onOpenProduction,
  onOpenSiraj,
  onPrintCustomer,
  onPrintProduction,
  onClose,
}) => {
  const calc = calculateOrder(order);
  const prodTotals = getOrderProducedTotals(order);
  const prodDoors = prodTotals.doors;
  const prodJar = prodTotals.jarjooba;
  const prodCov = prodTotals.covers;
  const fullyDelivered = isOrderFullyDelivered(order);
  const pendingSiraj = isOrderPendingSiraj(order);
  const paymentLogs = order.paymentLogs ?? [];
  const [pdfBusy, setPdfBusy] = useState(false);

  const handleQuickPdf = async () => {
    const targetMode: 'customer' | 'production' =
      canPrintClient && canFinance ? 'customer' : 'production';
    setPdfBusy(true);
    try {
      await downloadOrShareOrderPdf(order, targetMode, canFinance, true);
    } finally {
      setPdfBusy(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[2px] flex items-center justify-center p-2 sm:p-4">
      <div className="bg-white border border-slate-200 rounded-xl w-full max-w-3xl max-h-[92vh] flex flex-col overflow-hidden">
        <div className="px-4 sm:px-5 py-3 border-b border-slate-200 flex items-center justify-between bg-slate-50 gap-2">
          <div className="flex flex-wrap items-center gap-2 min-w-0">
            <Eye className="w-4 h-4 text-teal-700 shrink-0" />
            <h2 className="text-sm font-bold text-slate-900 truncate">
              تفاصيل الطلب #{order.orderNumber} · {order.customerName}
            </h2>
            <span className="text-slate-300">·</span>
            <span
              className={`text-xs font-bold ${
                fullyDelivered
                  ? 'text-emerald-700'
                  : order.deliveryStatus === 'مستلم جزئياً'
                  ? 'text-amber-700'
                  : 'text-slate-600'
              }`}
            >
              {order.deliveryStatus}
            </span>
            {order.sirajSold ? (
              <>
                <span className="text-slate-300">·</span>
                <span className="text-xs font-bold text-emerald-700">
                  ✅ تم البيع في السراج{order.sirajInvoiceNo ? ` (#${order.sirajInvoiceNo})` : ''}
                </span>
              </>
            ) : pendingSiraj ? (
              <>
                <span className="text-slate-300">·</span>
                <span className="text-xs font-bold text-rose-700">⚠️ يجب البيع في السراج</span>
              </>
            ) : null}
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-2 text-slate-500 hover:text-slate-900 rounded-lg hover:bg-slate-200/60 transition-colors cursor-pointer"
            aria-label="إغلاق"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 sm:p-5 space-y-4 overflow-y-auto text-xs">
          {/* Al-Siraj Status Banner */}
          {pendingSiraj && (
            <div className="p-3 rounded-xl border border-rose-200 bg-rose-50 flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2 text-rose-900 font-bold">
                <AlertTriangle className="w-4 h-4 text-rose-700 shrink-0" />
                <span>تم تسليم الطلب بالكامل — يجب بيع الفاتورة في برنامج السراج</span>
              </div>
              {canSiraj && (
                <button
                  type="button"
                  onClick={() => {
                    onClose();
                    onOpenSiraj();
                  }}
                  className="px-3 py-1.5 text-xs font-semibold text-white bg-indigo-700 rounded-lg hover:bg-indigo-800 whitespace-nowrap cursor-pointer min-h-9 sm:min-h-0"
                >
                  تأكيد البيع في السراج
                </button>
              )}
            </div>
          )}

          {order.sirajSold && (
            <div className="p-3 rounded-xl border border-emerald-200 bg-emerald-50 flex flex-wrap items-center justify-between gap-2 text-emerald-900">
              <div className="flex items-center gap-2 font-bold">
                <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
                <span>
                  تم البيع في برنامج السراج
                  {order.sirajInvoiceNo ? ` · رقم الفاتورة: ${order.sirajInvoiceNo}` : ''}
                  {order.sirajSoldDate ? ` · بتاريخ ${order.sirajSoldDate}` : ''}
                </span>
              </div>
              {canSiraj && (
                <button
                  type="button"
                  onClick={() => {
                    onClose();
                    onOpenSiraj();
                  }}
                  className="text-xs font-semibold text-emerald-800 hover:underline cursor-pointer"
                >
                  تعديل بيانات السراج
                </button>
              )}
            </div>
          )}

          {/* Customer & Specifications */}
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 bg-slate-50 border border-slate-200 rounded-xl p-3.5">
            <div><span className="text-slate-500 block">اسم العميل</span><strong className="text-slate-900">{order.customerName}</strong></div>
            <div><span className="text-slate-500 block">رقم الهاتف</span><strong className="font-mono-tabular text-slate-900">{order.phone || '—'}</strong></div>
            <div><span className="text-slate-500 block">المحافظة</span><strong className="text-slate-900">{order.governorate || '—'}</strong></div>
            <div><span className="text-slate-500 block">المستلم</span><strong className="text-slate-900">{order.receiverName || '—'}</strong></div>
            <div><span className="text-slate-500 block">تاريخ الطلب</span><strong className="font-mono-tabular text-slate-900">{order.orderDate || '—'}</strong></div>
            <div><span className="text-slate-500 block">تاريخ التصنيع</span><strong className="font-mono-tabular text-slate-900">{order.manufacturingDate || '—'}</strong></div>
            <div><span className="text-slate-500 block">تاريخ التسليم</span><strong className="font-mono-tabular text-slate-900">{order.deliveryDate || '—'}</strong></div>
            <div><span className="text-slate-500 block">القياس</span><strong className="font-mono-tabular text-slate-900">{order.size || '—'}</strong></div>
            <div><span className="text-slate-500 block">الموديل</span><strong className="text-slate-900">{order.model || '—'}</strong></div>
            <div><span className="text-slate-500 block">اللون</span><strong className="text-slate-900">{order.color || '—'}</strong></div>
            <div><span className="text-slate-500 block">نوع الكيلون</span><strong className="text-slate-900">{order.lockType || '—'}</strong></div>
            <div><span className="text-slate-500 block">الجراجيب / الكفرات</span><strong className="font-mono-tabular text-slate-900">{order.jarjoobaLength || '-'}×{order.jarjoobaWidth || '-'} / {order.coversLength || '-'}</strong></div>
          </div>

          {/* Quantities Matrix */}
          <div className="border border-slate-200 rounded-xl overflow-x-auto">
            <table className="w-full text-right border-collapse min-w-[380px]">
              <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                <tr>
                  <th className="py-2 px-3">الصنف</th>
                  <th className="py-2 px-3 text-center">المطلوب</th>
                  <th className="py-2 px-3 text-center">المنتج</th>
                  <th className="py-2 px-3 text-center">المستلم</th>
                  <th className="py-2 px-3 text-center">المتبقي للاستلام</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                <tr>
                  <td className="py-2 px-3 font-semibold">الأبواب</td>
                  <td className="py-2 px-3 text-center font-mono-tabular">{order.doorsCount}</td>
                  <td className="py-2 px-3 text-center font-mono-tabular text-amber-700 font-semibold">{prodDoors}</td>
                  <td className="py-2 px-3 text-center font-mono-tabular text-emerald-700 font-semibold">{order.deliveredDoors}</td>
                  <td className="py-2 px-3 text-center font-mono-tabular font-bold">{Math.max(0, order.doorsCount - order.deliveredDoors)}</td>
                </tr>
                <tr>
                  <td className="py-2 px-3 font-semibold">الجراجيب</td>
                  <td className="py-2 px-3 text-center font-mono-tabular">{order.jarjoobaCount}</td>
                  <td className="py-2 px-3 text-center font-mono-tabular text-amber-700 font-semibold">{prodJar}</td>
                  <td className="py-2 px-3 text-center font-mono-tabular text-emerald-700 font-semibold">{order.deliveredJarjooba}</td>
                  <td className="py-2 px-3 text-center font-mono-tabular font-bold">{Math.max(0, order.jarjoobaCount - order.deliveredJarjooba)}</td>
                </tr>
                <tr>
                  <td className="py-2 px-3 font-semibold">الكفرات</td>
                  <td className="py-2 px-3 text-center font-mono-tabular">{order.coversCount}</td>
                  <td className="py-2 px-3 text-center font-mono-tabular text-amber-700 font-semibold">{prodCov}</td>
                  <td className="py-2 px-3 text-center font-mono-tabular text-emerald-700 font-semibold">{order.deliveredCovers}</td>
                  <td className="py-2 px-3 text-center font-mono-tabular font-bold">{Math.max(0, order.coversCount - order.deliveredCovers)}</td>
                </tr>
              </tbody>
            </table>
          </div>

          {/* Financials & Door Image */}
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-4 items-start">
            <div className="sm:col-span-2 grid grid-cols-3 gap-3 border border-slate-200 rounded-xl p-3.5 bg-white">
              {canFinance ? (
                <>
                  <div><span className="text-slate-500 block">المبلغ الكلي ($)</span><strong className="font-mono-tabular text-sm text-slate-900">${formatUsd(calc.totalUsd)}</strong></div>
                  <div><span className="text-slate-500 block">إجمالي المدفوع / العربون ($)</span><strong className="font-mono-tabular text-sm text-emerald-700">${formatUsd(calc.depositUsd)}</strong></div>
                  <div><span className="text-slate-500 block">المتبقي ($)</span><strong className="font-mono-tabular text-sm text-rose-700">${formatUsd(calc.remainingUsd)}</strong></div>

                  {paymentLogs.length > 0 && (
                    <div className="col-span-3 pt-2 border-t border-slate-100">
                      <div className="flex items-center justify-between mb-1.5">
                        <span className="font-bold text-slate-700">سجل الدفعات ({paymentLogs.length})</span>
                        {canPayments && (
                          <button
                            type="button"
                            onClick={() => {
                              onClose();
                              onOpenPayments();
                            }}
                            className="text-teal-700 hover:underline font-semibold cursor-pointer"
                          >
                            إضافة / تعديل دفعة
                          </button>
                        )}
                      </div>
                      <div className="divide-y divide-slate-100 border border-slate-100 rounded-lg bg-slate-50/60 max-h-28 overflow-y-auto">
                        {paymentLogs.map((pl) => (
                          <div key={pl.id} className="px-2.5 py-1.5 flex items-center justify-between gap-2 font-mono-tabular">
                            <span className="text-slate-600">{pl.date}</span>
                            <span className="font-bold text-emerald-700">${formatUsd(pl.amountUsd)}</span>
                            <span className="text-slate-500 truncate max-w-[200px] font-sans">
                              {pl.currency === 'IQD'
                                ? `${formatIqd(pl.amount)} د.ع (صرف ${formatIqd(pl.exchangeRate)})${pl.notes ? ` · ${pl.notes}` : ''}`
                                : pl.notes || 'دولار'}
                            </span>
                          </div>
                        ))}
                      </div>
                    </div>
                  )}
                </>
              ) : (
                <div className="col-span-3 text-slate-500">البيانات المالية مخفية حسب صلاحية الحساب الحالي.</div>
              )}

              <div className="col-span-3 pt-2 border-t border-slate-100">
                <span className="text-slate-500 block mb-0.5">تفاصيل وملاحظات إضافية</span>
                <p className="text-slate-800">{order.notes || 'لا توجد تفاصيل إضافية'}</p>
              </div>
            </div>
            <div className="border border-slate-200 rounded-xl p-2 text-center bg-slate-50">
              {order.doorImage ? (
                <img
                  src={order.doorImage}
                  alt="صورة الباب"
                  referrerPolicy="no-referrer"
                  className="w-full h-36 object-contain rounded"
                />
              ) : (
                <div className="h-36 flex items-center justify-center text-slate-400">لا توجد صورة</div>
              )}
            </div>
          </div>
        </div>

        <div className="px-4 sm:px-5 py-3 border-t border-slate-200 bg-slate-50 flex flex-col sm:flex-row sm:flex-wrap items-stretch sm:items-center justify-between gap-2">
          <div className="grid grid-cols-2 sm:flex sm:flex-wrap items-center gap-2">
            {canDelivery && (
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onOpenDelivery();
                }}
                className="px-3 py-2 sm:py-1.5 text-xs font-semibold text-white bg-teal-700 rounded-lg hover:bg-teal-800 whitespace-nowrap cursor-pointer min-h-10 sm:min-h-0"
              >
                قائمة الاستلام
              </button>
            )}
            {canPayments && canFinance && (
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onOpenPayments();
                }}
                className="px-3 py-2 sm:py-1.5 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 whitespace-nowrap cursor-pointer min-h-10 sm:min-h-0"
              >
                تسليم دفعات
              </button>
            )}
            {canProduction && (
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onOpenProduction();
                }}
                className="px-3 py-2 sm:py-1.5 text-xs font-semibold text-amber-900 bg-amber-100 border border-amber-300 rounded-lg hover:bg-amber-200 whitespace-nowrap cursor-pointer min-h-10 sm:min-h-0"
              >
                كمية الإنتاج
              </button>
            )}
            {canSiraj && (
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onOpenSiraj();
                }}
                className={`px-3 py-2 sm:py-1.5 text-xs font-semibold rounded-lg border whitespace-nowrap cursor-pointer min-h-10 sm:min-h-0 ${
                  order.sirajSold
                    ? 'text-emerald-800 bg-emerald-50 border-emerald-300 hover:bg-emerald-100'
                    : pendingSiraj
                    ? 'text-white bg-indigo-700 border-indigo-700 hover:bg-indigo-800'
                    : 'text-indigo-800 bg-indigo-50 border-indigo-200 hover:bg-indigo-100'
                }`}
              >
                {order.sirajSold ? 'تم البيع بالسراج ✅' : 'تأكيد البيع في السراج'}
              </button>
            )}
            {(canPrintProd || (canPrintClient && canFinance)) && (
              <button
                type="button"
                disabled={pdfBusy}
                onClick={() => void handleQuickPdf()}
                className="px-3 py-2 sm:py-1.5 text-xs font-bold text-teal-800 bg-teal-50 border border-teal-200 rounded-lg hover:bg-teal-100 inline-flex items-center justify-center gap-1 whitespace-nowrap cursor-pointer min-h-11 sm:min-h-0"
              >
                {pdfBusy ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Download className="w-3.5 h-3.5" />}
                <span>طباعة / حفظ PDF</span>
              </button>
            )}
            {canPrintClient && canFinance && (
              <button
                type="button"
                onClick={onPrintCustomer}
                className="px-3 py-2 sm:py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-100 whitespace-nowrap cursor-pointer min-h-11 sm:min-h-0"
              >
                فاتورة للعميل
              </button>
            )}
            {canPrintProd && (
              <button
                type="button"
                onClick={onPrintProduction}
                className="px-3 py-2 sm:py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-100 whitespace-nowrap cursor-pointer min-h-11 sm:min-h-0"
              >
                ورقة الإنتاج
              </button>
            )}
          </div>
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 sm:py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-100 whitespace-nowrap cursor-pointer min-h-10 sm:min-h-0"
          >
            إغلاق
          </button>
        </div>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 7. Production Quantity Modal (كمية الإنتاج من هذا الطلب)                 */
/* -------------------------------------------------------------------------- */

interface ProductionModalProps {
  order: DoorOrder;
  onSaveProduction: (
    orderId: string,
    producedDoors: number,
    producedJarjooba: number,
    producedCovers: number,
    logs: ProductionLog[],
    allowSurplus?: boolean
  ) => void;
  onClose: () => void;
}

export const ProductionModal: React.FC<ProductionModalProps> = ({
  order,
  onSaveProduction,
  onClose,
}) => {
  const [logs, setLogs] = useState<ProductionLog[]>(order.productionLogs ?? []);
  const [doorsQty, setDoorsQty] = useState(0);
  const [jarQty, setJarQty] = useState(0);
  const [covQty, setCovQty] = useState(0);
  const [prodDate, setProdDate] = useState(new Date().toISOString().slice(0, 10));
  const [notes, setNotes] = useState('');
  const [prodError, setProdError] = useState<string | null>(null);
  const [pendingSurplusConfirm, setPendingSurplusConfirm] = useState(false);

  const totals = useMemo(() => {
    // FIX3: strictly sum productionLogs only (0 when empty)
    return logs.reduce(
      (acc, l) => ({
        doors: acc.doors + (l.doorsQty || 0),
        jarjooba: acc.jarjooba + (l.jarjoobaQty || 0),
        covers: acc.covers + (l.coversQty || 0),
      }),
      { doors: 0, jarjooba: 0, covers: 0 }
    );
  }, [logs]);

  const remDoors = Math.max(0, order.doorsCount - totals.doors);
  const remJar = Math.max(0, order.jarjoobaCount - totals.jarjooba);
  const remCov = Math.max(0, order.coversCount - totals.covers);

  const commitBatch = (allowSurplus: boolean) => {
    const nextLogs: ProductionLog[] = [
      {
        id: `prod-${Date.now()}`,
        date: prodDate,
        doorsQty: Math.max(0, doorsQty),
        jarjoobaQty: Math.max(0, jarQty),
        coversQty: Math.max(0, covQty),
        notes: notes.trim(),
      },
      ...logs,
    ];
    const nextTotals = nextLogs.reduce(
      (acc, l) => ({
        doors: acc.doors + l.doorsQty,
        jarjooba: acc.jarjooba + l.jarjoobaQty,
        covers: acc.covers + l.coversQty,
      }),
      { doors: 0, jarjooba: 0, covers: 0 }
    );
    setLogs(nextLogs);
    setPendingSurplusConfirm(false);
    setProdError(null);
    onSaveProduction(
      order.id,
      nextTotals.doors,
      nextTotals.jarjooba,
      nextTotals.covers,
      nextLogs,
      allowSurplus
    );
    setDoorsQty(0);
    setJarQty(0);
    setCovQty(0);
    setNotes('');
  };

  const handleAddBatch = (e: React.FormEvent) => {
    e.preventDefault();
    if (doorsQty <= 0 && jarQty <= 0 && covQty <= 0) return;
    setProdError(null);
    commitBatch(true);
  };

  const handleDeleteLog = (id: string) => {
    const nextLogs = logs.filter((l) => l.id !== id);
    const nextTotals = nextLogs.reduce(
      (acc, l) => ({
        doors: acc.doors + l.doorsQty,
        jarjooba: acc.jarjooba + l.jarjoobaQty,
        covers: acc.covers + l.coversQty,
      }),
      { doors: 0, jarjooba: 0, covers: 0 }
    );
    if (
      nextTotals.doors < (order.deliveredDoors || 0) ||
      nextTotals.jarjooba < (order.deliveredJarjooba || 0) ||
      nextTotals.covers < (order.deliveredCovers || 0)
    ) {
      setProdError('لا يمكن حذف وجبة الإنتاج هذه لأن جزءاً منها تم تسليمه للعميل في قائمة الاستلام.');
      return;
    }
    setProdError(null);
    setLogs(nextLogs);
    onSaveProduction(order.id, nextTotals.doors, nextTotals.jarjooba, nextTotals.covers, nextLogs);
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[2px] flex items-center justify-center p-2 sm:p-4">
      <div className="bg-white border border-slate-200 rounded-xl w-full max-w-xl max-h-[92vh] flex flex-col overflow-hidden">
        <div className="px-4 sm:px-5 py-3 border-b border-slate-200 flex items-center justify-between bg-slate-50">
          <div className="flex items-center gap-2 min-w-0">
            <Factory className="w-4 h-4 text-amber-700 shrink-0" />
            <h2 className="text-sm font-bold text-slate-900 truncate">
              كمية الإنتاج — طلب #{order.orderNumber} ({order.customerName})
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-2 text-slate-500 hover:text-slate-900 rounded-lg hover:bg-slate-200/60 cursor-pointer"
            aria-label="إغلاق"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 sm:p-5 space-y-4 overflow-y-auto text-xs">
          <div className="p-3 bg-teal-50 border border-teal-200 rounded-lg flex flex-wrap items-center justify-between gap-2 font-semibold text-teal-900">
            <span className="font-mono-tabular">
              الأبواب: {totals.doors}/{order.doorsCount} · الجراجيب: {totals.jarjooba}/{order.jarjoobaCount} · الكفرات: {totals.covers}/{order.coversCount}
            </span>
            <button
              type="button"
              onClick={() => {
                setDoorsQty(remDoors);
                setJarQty(remJar);
                setCovQty(remCov);
              }}
              className="text-teal-700 hover:underline cursor-pointer"
            >
              تعبئة المتبقي للإنتاج
            </button>
          </div>

          <div className="p-2.5 bg-slate-100 border border-slate-200 rounded-lg text-xs font-semibold text-slate-700 flex items-center gap-2">
            <ShieldAlert className="w-4 h-4 text-slate-600 shrink-0" />
            <span>وجبات الإنتاج المسجلة ثابتة لمنع التضارب — للتصحيح احذف الوجبة وأدخلها من جديد.</span>
          </div>

          {prodError && (
            <div className="text-xs font-bold text-rose-700 bg-rose-50 border border-rose-200 rounded-lg px-3 py-2">
              {prodError}
            </div>
          )}

          {pendingSurplusConfirm && (
            <div className="p-3 bg-amber-50 border border-amber-300 rounded-xl space-y-2.5 text-amber-950">
              <div className="font-bold flex items-center gap-1.5">
                <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0" />
                <span>الكمية المدخلة تتجاوز المطلوب بالطلب — هل تريد ترحيل الفائض إلى الإنتاج المخزني؟</span>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => commitBatch(true)}
                  className="min-h-10 px-3.5 py-1.5 rounded-lg bg-amber-700 text-white font-bold hover:bg-amber-800 cursor-pointer"
                >
                  تأكيد وحفظ مع ترحيل الفائض
                </button>
                <button
                  type="button"
                  onClick={() => setPendingSurplusConfirm(false)}
                  className="min-h-10 px-3.5 py-1.5 rounded-lg bg-white border border-amber-300 text-amber-900 font-semibold hover:bg-amber-100 cursor-pointer"
                >
                  إلغاء وتعديل الكمية
                </button>
              </div>
            </div>
          )}

          <form onSubmit={handleAddBatch} className="border border-slate-200 rounded-xl p-3.5 space-y-3 bg-slate-50/50">
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5">
              <div>
                <label className="block text-slate-600 mb-1">أبواب منتجة</label>
                <input
                  type="number"
                  inputMode="numeric"
                  min={0}
                  placeholder="0"
                  value={doorsQty === 0 ? '' : doorsQty}
                  onChange={(e) => {
                    const raw = e.target.value;
                    setDoorsQty(raw === '' ? 0 : Math.max(0, Math.floor(Number(raw) || 0)));
                  }}
                  className="w-full h-10 sm:h-9 px-2.5 font-mono-tabular text-base sm:text-sm bg-white border border-slate-200 rounded-lg placeholder:text-slate-300"
                />
              </div>
              <div>
                <label className="block text-slate-600 mb-1">جراجيب منتجة</label>
                <input
                  type="number"
                  inputMode="numeric"
                  min={0}
                  placeholder="0"
                  value={jarQty === 0 ? '' : jarQty}
                  onChange={(e) => {
                    const raw = e.target.value;
                    setJarQty(raw === '' ? 0 : Math.max(0, Math.floor(Number(raw) || 0)));
                  }}
                  className="w-full h-10 sm:h-9 px-2.5 font-mono-tabular text-base sm:text-sm bg-white border border-slate-200 rounded-lg placeholder:text-slate-300"
                />
              </div>
              <div>
                <label className="block text-slate-600 mb-1">كفرات منتجة</label>
                <input
                  type="number"
                  inputMode="numeric"
                  min={0}
                  placeholder="0"
                  value={covQty === 0 ? '' : covQty}
                  onChange={(e) => {
                    const raw = e.target.value;
                    setCovQty(raw === '' ? 0 : Math.max(0, Math.floor(Number(raw) || 0)));
                  }}
                  className="w-full h-10 sm:h-9 px-2.5 font-mono-tabular text-base sm:text-sm bg-white border border-slate-200 rounded-lg placeholder:text-slate-300"
                />
              </div>
              <div>
                <label className="block text-slate-600 mb-1">تاريخ الإنتاج</label>
                <input
                  type="date"
                  value={prodDate}
                  onChange={(e) => setProdDate(e.target.value)}
                  className="w-full h-10 sm:h-9 px-2 font-mono-tabular bg-white border border-slate-200 rounded-lg"
                />
              </div>
            </div>
            <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-2">
              <input
                type="text"
                value={notes}
                onChange={(e) => setNotes(e.target.value)}
                placeholder="ملاحظة وجبة الإنتاج..."
                className="flex-1 h-10 sm:h-9 px-2.5 bg-white border border-slate-200 rounded-lg"
              />
              <button
                type="submit"
                className="h-11 sm:h-9 px-4 font-semibold text-white bg-teal-700 rounded-lg hover:bg-teal-800 cursor-pointer"
              >
                تسجيل وجبة إنتاج
              </button>
            </div>
          </form>

          <div className="border border-slate-200 rounded-xl overflow-x-auto">
            <table className="w-full text-right border-collapse min-w-[420px]">
              <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                <tr>
                  <th className="py-2 px-3">التاريخ</th>
                  <th className="py-2 px-2 text-center">أبواب</th>
                  <th className="py-2 px-2 text-center">جرجوبة</th>
                  <th className="py-2 px-2 text-center">كفرات</th>
                  <th className="py-2 px-3">ملاحظات</th>
                  <th className="py-2 px-2 text-center">حذف</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {logs.length === 0 ? (
                  <tr>
                    <td colSpan={6} className="py-6 text-center text-slate-400">
                      لا توجد وجبات إنتاج مسجلة بعد
                    </td>
                  </tr>
                ) : (
                  logs.map((l) => (
                    <tr key={l.id}>
                      <td className="py-2 px-3 font-mono-tabular">{l.date}</td>
                      <td className="py-2 px-2 text-center font-mono-tabular">{l.doorsQty}</td>
                      <td className="py-2 px-2 text-center font-mono-tabular">{l.jarjoobaQty}</td>
                      <td className="py-2 px-2 text-center font-mono-tabular">{l.coversQty}</td>
                      <td className="py-2 px-3 text-slate-600">{l.notes || '—'}</td>
                      <td className="py-2 px-2 text-center">
                        <button
                          type="button"
                          onClick={() => handleDeleteLog(l.id)}
                          className="text-rose-600 hover:text-rose-800 cursor-pointer"
                          aria-label="حذف"
                        >
                          <Trash2 className="w-3.5 h-3.5 inline" />
                        </button>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 8. Warehouse Modal (المخزن: فصل CNC عن الوجه الجاهز + ربط الشريط والقشرة) */
/* -------------------------------------------------------------------------- */

interface WarehouseModalProps {
  items: WarehouseItem[];
  movements: WarehouseMovement[];
  bomRules: BomRule[];
  lockTypeItems?: LockTypeItem[];
  onSaveLockType?: (payload: {
    id?: string;
    name: string;
    qty: number;
    minAlert: number;
    imageData?: string;
    notes?: string;
  }) => Promise<boolean> | void;
  onDeleteLockType?: (id: string) => Promise<boolean> | void;
  onAddIncoming: (
    name: string,
    unit: string,
    qty: number,
    minAlert: number,
    date: string,
    notes: string,
    category: WarehouseCategory,
    itemKind?: WarehouseItemKind,
    defaultVeneer?: string,
    defaultEdgeBand?: string,
    imageData?: string,
    itemCode?: string
  ) => void;
  onAddConsumed: (name: string, qty: number, orderNumber: string, date: string, notes: string) => void;
  onDeleteItem: (name: string) => void;
  onRenameItem: (oldName: string, newName: string) => boolean;
  onAdjustStock: (name: string, targetRemaining: number, date: string, notes: string) => void;
  onSaveBomRule: (
    doorType: BomDoorType,
    sizeBracket: BomSizeBracket,
    itemName: string,
    unit: string,
    qtyPerDoor: number
  ) => void;
  onDeleteBomRule: (ruleId: string) => void;
  onResetDefaults: () => void;
  onClose: () => void;
}

export const WarehouseModal: React.FC<WarehouseModalProps> = ({
  items,
  movements,
  bomRules,
  lockTypeItems = [],
  onSaveLockType,
  onDeleteLockType,
  onAddIncoming,
  onAddConsumed,
  onDeleteItem,
  onRenameItem,
  onAdjustStock,
  onSaveBomRule,
  onDeleteBomRule,
  onResetDefaults,
  onClose,
}) => {
  const [tab, setTab] = useState<'balance' | 'incoming' | 'consumed' | 'bom' | 'preview' | 'locks'>('balance');
  const lockImgInputRef = React.useRef<HTMLInputElement>(null);
  const [lockEditId, setLockEditId] = useState<string>('');
  const [lockName, setLockName] = useState('');
  const [lockQty, setLockQty] = useState(0);
  const [lockMin, setLockMin] = useState(0);
  const [lockNotes, setLockNotes] = useState('');
  const [lockImageData, setLockImageData] = useState('');
  const [lockError, setLockError] = useState<string | null>(null);
  const [balanceFilter, setBalanceFilter] = useState<
    'all' | 'shared' | 'veneer' | 'edge_band' | 'face_large' | 'face_small' | 'critical'
  >('all');
  const [balanceSearch, setBalanceSearch] = useState('');
  const [calcJarLen, setCalcJarLen] = useState<'0' | '210' | '240' | '270' | '300'>('300');
  const [calcCovLen, setCalcCovLen] = useState<'0' | '230' | '250' | '300' | '315'>('250');
  const [previewVeneerName, setPreviewVeneerName] = useState<string>('all');
  const [previewFaceName, setPreviewFaceName] = useState<string>('all');
  const [previewOtherName, setPreviewOtherName] = useState<string>('all');

  // Incoming form state
  const matImgInputRef = React.useRef<HTMLInputElement>(null);
  const [inKind, setInKind] = useState<WarehouseItemKind>('veneer');
  const [inName, setInName] = useState('');
  const [inItemCode, setInItemCode] = useState('');
  const [inUnit, setInUnit] = useState('m2');
  const [inQty, setInQty] = useState(0);
  const [inMin, setInMin] = useState(30);
  const [inDefaultVeneer, setInDefaultVeneer] = useState('');
  const [inDefaultEdgeBand, setInDefaultEdgeBand] = useState('');
  const [inImageData, setInImageData] = useState('');
  const [inDate, setInDate] = useState(new Date().toISOString().slice(0, 10));
  const [inNotes, setInNotes] = useState('');
  const [dismissedVenPrompt, setDismissedVenPrompt] = useState('');
  const [dismissedEdgePrompt, setDismissedEdgePrompt] = useState('');
  const [quickVenQty, setQuickVenQty] = useState(0);
  const [quickEdgeQty, setQuickEdgeQty] = useState(0);
  const [cardPanel, setCardPanel] = useState<'none' | 'rename' | 'adjust' | 'delete'>('none');
  const [renameInput, setRenameInput] = useState('');
  const [adjustQtyInput, setAdjustQtyInput] = useState(0);
  const [adjustNoteInput, setAdjustNoteInput] = useState('');

  // Consumed form & filter state
  const [outName, setOutName] = useState(items[0]?.name ?? '');
  const [outQty, setOutQty] = useState(0);
  const [outOrder, setOutOrder] = useState('');
  const [outDate, setOutDate] = useState(new Date().toISOString().slice(0, 10));
  const [outNotes, setOutNotes] = useState('');
  const [movFilter, setMovFilter] = useState<'all' | WarehouseCategory>('all');

  // Separated BOM form states (Panel 1: CNC, Panel 2: Ready-made Imported)
  const [cncBracket, setCncBracket] = useState<BomSizeBracket>('small');
  const [cncItemName, setCncItemName] = useState('قشرة');
  const [cncUnit, setCncUnit] = useState('m2');
  const [cncQty, setCncQty] = useState(0);

  const [impBracket, setImpBracket] = useState<BomSizeBracket>('small');
  const [impItemName, setImpItemName] = useState('وجه باب جاهز 91*215');
  const [impUnit, setImpUnit] = useState('قطعة');
  const [impQty, setImpQty] = useState(0);

  const balanceStats = useMemo(
    () => computeApproxDoorsCapacity(items, bomRules, 0, 0),
    [items, bomRules]
  );

  const { itemDoorCaps } = balanceStats;

  const criticalItems = useMemo(() => computeCriticalWarehouseItems(items), [items]);
  const criticalNames = useMemo(() => new Set(criticalItems.map((i) => i.name)), [criticalItems]);

  const topAlertsSummary = useMemo(() => {
    const depleted = items.filter((it) => {
      const hasActivity = (Number(it.incomingQty) || 0) > 0 || (Number(it.consumedQty) || 0) > 0;
      return hasActivity && getWarehouseItemStatus(it).remaining <= 0;
    });
    const nearLow = items.filter((it) => getWarehouseItemStatus(it).tone === 'warning');
    const unlinkedFaces = items.filter((it) => {
      const k = resolveItemKind(it);
      return (k === 'face_large' || k === 'face_small') && !(it.defaultVeneer || '').trim();
    });
    const missingEdge = items.filter((it) => {
      const k = resolveItemKind(it);
      return (k === 'face_large' || k === 'face_small' || k === 'veneer') && !(it.defaultEdgeBand || '').trim();
    });
    const missingImages = items.filter((it) => {
      const k = resolveItemKind(it);
      return (k === 'face_large' || k === 'face_small' || k === 'veneer' || k === 'edge_band') && !it.imageData;
    });

    const coreCandidates = items.filter((it) => {
      const k = resolveItemKind(it);
      return k === 'mdf' || k === 'edge_band' || it.name.includes('خشب جام');
    });
    let bottleneck: { item: WarehouseItem; cap: number } | null = null;
    for (const it of coreCandidates) {
      const caps = itemDoorCaps[it.name];
      const minCap =
        caps?.large !== undefined && caps?.small !== undefined
          ? Math.min(caps.large, caps.small)
          : caps?.small ?? caps?.large ?? 0;
      if (!bottleneck || minCap < bottleneck.cap) {
        bottleneck = { item: it, cap: minCap };
      }
    }

    const firstSetupItem = unlinkedFaces[0] || missingEdge[0] || missingImages[0];
    const setupIssueIds = new Set<string>([
      ...unlinkedFaces.map((i) => i.id),
      ...missingEdge.map((i) => i.id),
      ...missingImages.map((i) => i.id),
    ]);
    return {
      depleted,
      nearLow,
      unlinkedFaces,
      missingEdge,
      missingImages,
      setupIssuesCount: setupIssueIds.size,
      firstSetupItem,
      bottleneck,
      latestMovement: movements[0],
    };
  }, [items, movements, itemDoorCaps]);

  const { sharedAndMdfItems, veneerItems, edgeBandItems, faceLargeItems, faceSmallItems } = useMemo(() => {
    const sharedMdf: WarehouseItem[] = [];
    const veneer: WarehouseItem[] = [];
    const edgeBand: WarehouseItem[] = [];
    const faceL: WarehouseItem[] = [];
    const faceS: WarehouseItem[] = [];
    for (const it of items) {
      const kind = resolveItemKind(it);
      if (kind === 'veneer') veneer.push(it);
      else if (kind === 'edge_band') edgeBand.push(it);
      else if (kind === 'face_large') faceL.push(it);
      else if (kind === 'face_small') faceS.push(it);
      else sharedMdf.push(it);
    }
    return {
      sharedAndMdfItems: sharedMdf,
      veneerItems: veneer,
      edgeBandItems: edgeBand,
      faceLargeItems: faceL,
      faceSmallItems: faceS,
    };
  }, [items]);

  const veneerColorNames = useMemo(
    () => veneerItems.map((v) => extractVeneerColorName(v.name)),
    [veneerItems]
  );

  const edgeBandNames = useMemo(
    () => edgeBandItems.map((e) => extractEdgeBandName(e.name)),
    [edgeBandItems]
  );

  const cncRules = useMemo(() => bomRules.filter((r) => r.doorType === 'cnc'), [bomRules]);
  const importedRules = useMemo(() => bomRules.filter((r) => r.doorType === 'imported'), [bomRules]);

  const filteredMovements = useMemo(() => {
    if (movFilter === 'all') return movements;
    return movements.filter((m) => {
      if (m.category) return m.category === movFilter;
      const it = items.find((i) => i.name === m.itemName);
      return it ? resolveItemCategory(it, bomRules) === movFilter : movFilter === 'shared';
    });
  }, [movements, movFilter, items, bomRules]);

  const resolveFormattedIncomingName = (rawName: string, kind: WarehouseItemKind): string => {
    const raw = rawName.trim();
    if (!raw) return '';
    if (kind === 'veneer') return formatVeneerItemName(raw);
    if (kind === 'edge_band') return formatEdgeBandItemName(raw);
    if (kind === 'face_large') return formatFaceItemName(raw, 'large');
    if (kind === 'face_small') return formatFaceItemName(raw, 'small');
    return raw;
  };

  const matchedIncomingItem = useMemo(() => {
    const raw = inName.trim().toLowerCase();
    const formatted = resolveFormattedIncomingName(inName, inKind).toLowerCase();
    if (!raw) return undefined;
    return items.find(
      (it) => it.name.trim().toLowerCase() === raw || it.name.trim().toLowerCase() === formatted
    );
  }, [items, inName, inKind]);

  const linkedVeneerCard = useMemo(
    () =>
      (inKind === 'face_large' || inKind === 'face_small') && inDefaultVeneer.trim()
        ? findVeneerItemByColor(items, inDefaultVeneer)
        : undefined,
    [items, inKind, inDefaultVeneer]
  );

  const linkedEdgeCard = useMemo(
    () =>
      (inKind === 'veneer' || inKind === 'face_large' || inKind === 'face_small') &&
      inDefaultEdgeBand.trim()
        ? findEdgeBandItemByName(items, inDefaultEdgeBand)
        : undefined,
    [items, inKind, inDefaultEdgeBand]
  );

  const handleKindChange = (kind: WarehouseItemKind) => {
    setInKind(kind);
    if (kind === 'veneer') {
      setInUnit('m2');
      setInMin(30);
    } else if (kind === 'edge_band') {
      setInUnit('m');
      setInMin(70);
    } else if (kind === 'mdf') {
      setInName('لوح MDF 280*210');
      setInUnit('قطعة');
      setInMin(10);
    } else if (kind === 'face_large' || kind === 'face_small') {
      setInUnit('قطعة');
      setInMin(20);
    } else {
      setInUnit('m3');
      setInMin(0.2);
    }
  };

  const resetIncomingCard = () => {
    setInName('');
    setInItemCode('');
    setInQty(0);
    setInNotes('');
    setInDefaultVeneer('');
    setInDefaultEdgeBand('');
    setInImageData('');
    setDismissedVenPrompt('');
    setDismissedEdgePrompt('');
    setCardPanel('none');
    if (inKind === 'veneer') {
      setInUnit('m2');
      setInMin(30);
    } else if (inKind === 'edge_band') {
      setInUnit('m');
      setInMin(70);
    } else if (inKind === 'face_large' || inKind === 'face_small' || inKind === 'mdf') {
      setInUnit('قطعة');
      setInMin(inKind === 'mdf' ? 10 : 20);
    } else {
      setInUnit('m3');
      setInMin(0.2);
    }
  };

  const handleInNameChange = (val: string) => {
    setInName(val);
    setCardPanel('none');
    const rawLower = val.trim().toLowerCase();
    const fmtLower = resolveFormattedIncomingName(val, inKind).toLowerCase();
    const matched = items.find(
      (it) =>
        it.name.trim().toLowerCase() === rawLower || it.name.trim().toLowerCase() === fmtLower
    );
    if (matched) {
      setInUnit(matched.unit);
      setInMin(matched.minAlert);
      setInKind(resolveItemKind(matched));
      setInItemCode(matched.itemCode || '');
      setInDefaultVeneer(matched.defaultVeneer || '');
      setInDefaultEdgeBand(matched.defaultEdgeBand || '');
      setInImageData(matched.imageData || '');
    } else {
      setInItemCode('');
      setInImageData('');
    }
  };

  const handleMatImageUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const compressed = await compressImageToDataUrl(file, 800, 80 * 1024);
      if (compressed) setInImageData(compressed);
    } catch {
      // ignore invalid image
    }
  };

  const handleCreateLinkedCard = (linkType: 'veneer' | 'edge_band') => {
    if (linkType === 'veneer') {
      const targetName = formatVeneerItemName(inDefaultVeneer.trim());
      if (!targetName) return;
      onAddIncoming(
        targetName,
        'm2',
        0,
        30,
        inDate,
        'إنشاء بطاقة قشرة من نافذة الربط',
        'cnc',
        'veneer'
      );
      setQuickVenQty(0);
    } else {
      const targetName = formatEdgeBandItemName(inDefaultEdgeBand.trim());
      if (!targetName) return;
      onAddIncoming(
        targetName,
        'm',
        0,
        70,
        inDate,
        'إنشاء بطاقة شريط حافة من نافذة الربط',
        'shared',
        'edge_band'
      );
      setQuickEdgeQty(0);
    }
  };

  const handleQuickTopupLinkedCard = (card: WarehouseItem, qtyVal: number, reset: () => void) => {
    if (qtyVal <= 0) return;
    const kind = resolveItemKind(card);
    const cat = resolveItemCategory(card, bomRules);
    onAddIncoming(
      card.name,
      card.unit,
      qtyVal,
      card.minAlert,
      inDate,
      'تزويد سريع من صفحة الربط',
      cat,
      kind
    );
    reset();
  };

  const handleIncoming = (e: React.FormEvent) => {
    e.preventDefault();
    const raw = inName.trim();
    if (!raw) return;
    if (inQty <= 0 && !matchedIncomingItem) return;

    let finalName = raw;
    let finalCat: WarehouseCategory = 'shared';
    if (inKind === 'veneer') {
      finalName = formatVeneerItemName(raw);
      finalCat = 'cnc';
    } else if (inKind === 'edge_band') {
      finalName = formatEdgeBandItemName(raw);
      finalCat = 'shared';
    } else if (inKind === 'mdf') {
      finalName = raw || 'لوح MDF 280*210';
      finalCat = 'cnc';
    } else if (inKind === 'face_large') {
      finalName = formatFaceItemName(raw, 'large');
      finalCat = 'imported';
    } else if (inKind === 'face_small') {
      finalName = formatFaceItemName(raw, 'small');
      finalCat = 'imported';
    }

    const supportsImage =
      inKind === 'veneer' ||
      inKind === 'edge_band' ||
      inKind === 'face_large' ||
      inKind === 'face_small';

    onAddIncoming(
      finalName,
      inUnit.trim() || 'قطعة',
      Math.max(0, inQty),
      inMin,
      inDate,
      inNotes.trim(),
      finalCat,
      inKind,
      inDefaultVeneer.trim() || undefined,
      inDefaultEdgeBand.trim() || undefined,
      supportsImage ? inImageData : undefined,
      inItemCode.trim()
    );
    if (!outName) setOutName(finalName);
    setInQty(0);
    setInNotes('');
    setInItemCode('');
    setInDefaultVeneer('');
    setInDefaultEdgeBand('');
    setInImageData('');
    setCardPanel('none');
    setTab('balance');
  };

  const handleConsumed = (e: React.FormEvent) => {
    e.preventDefault();
    const target = outName || items[0]?.name;
    if (!target || outQty <= 0) return;
    onAddConsumed(target, outQty, outOrder.trim(), outDate, outNotes.trim());
    setOutQty(0);
    setOutOrder('');
    setOutNotes('');
    setTab('balance');
  };

  const handleSaveCncBom = (e: React.FormEvent) => {
    e.preventDefault();
    if (!cncItemName.trim() || cncQty <= 0) return;
    onSaveBomRule('cnc', cncBracket, cncItemName.trim(), cncUnit.trim() || 'قطعة', cncQty);
    setCncQty(0);
  };

  const handleSaveImpBom = (e: React.FormEvent) => {
    e.preventDefault();
    if (!impItemName.trim() || impQty <= 0) return;
    onSaveBomRule('imported', impBracket, impItemName.trim(), impUnit.trim() || 'قطعة', impQty);
    setImpQty(0);
  };

  const openQuickIncoming = (it: WarehouseItem) => {
    const kind = resolveItemKind(it);
    setInKind(kind);
    if (kind === 'veneer') setInName(extractVeneerColorName(it.name));
    else if (kind === 'edge_band') setInName(extractEdgeBandName(it.name));
    else if (kind === 'face_large' || kind === 'face_small') setInName(extractFaceModelName(it.name));
    else setInName(it.name);
    setInUnit(it.unit);
    setInMin(it.minAlert);
    setInItemCode(it.itemCode || '');
    setInDefaultVeneer(it.defaultVeneer || '');
    setInDefaultEdgeBand(it.defaultEdgeBand || '');
    setInImageData(it.imageData || '');
    setInQty(0);
    setInNotes('');
    setCardPanel('none');
    setTab('incoming');
  };

  const formatCapDisplay = (it: WarehouseItem, kind: WarehouseItemKind, rem: number): string => {
    if (rem <= 0) return '0 باب';
    const caps = itemDoorCaps[it.name];
    if (!caps) return '—';
    if (kind === 'face_large') return caps.large !== undefined ? `≈ ${caps.large} باب` : '—';
    if (kind === 'face_small') return caps.small !== undefined ? `≈ ${caps.small} باب` : '—';
    const parts: string[] = [];
    if (caps.small !== undefined) parts.push(`≤215: ${caps.small}`);
    if (caps.large !== undefined) parts.push(`216–233: ${caps.large}`);
    return parts.length ? parts.join(' | ') : '—';
  };

  const kindSectionLabel = (kind: WarehouseItemKind): { label: string; cls: string } => {
    if (kind === 'veneer') return { label: 'قشرة خارجية', cls: 'text-sky-700' };
    if (kind === 'edge_band') return { label: 'شريط حافة', cls: 'text-indigo-700' };
    if (kind === 'face_large') return { label: 'وجه عالي 91×235', cls: 'text-amber-700' };
    if (kind === 'face_small') return { label: 'وجه ناصي 91×215', cls: 'text-teal-700' };
    if (kind === 'mdf') return { label: 'لوح MDF', cls: 'text-slate-700' };
    return { label: 'مادة أساسية', cls: 'text-slate-700' };
  };

  const visibleBalanceItems = useMemo(() => {
    const q = balanceSearch.trim().toLowerCase();
    const kindOrder: Record<WarehouseItemKind, number> = {
      shared: 0,
      mdf: 1,
      veneer: 2,
      edge_band: 3,
      face_large: 4,
      face_small: 5,
    };
    return items
      .filter((it) => {
        const kind = resolveItemKind(it);
        if (balanceFilter === 'shared' && kind !== 'shared' && kind !== 'mdf') return false;
        if (balanceFilter === 'veneer' && kind !== 'veneer') return false;
        if (balanceFilter === 'edge_band' && kind !== 'edge_band') return false;
        if (balanceFilter === 'face_large' && kind !== 'face_large') return false;
        if (balanceFilter === 'face_small' && kind !== 'face_small') return false;
        if (balanceFilter === 'critical' && !criticalNames.has(it.name)) return false;
        if (q) {
          const hay = `${it.name} ${it.itemCode || ''} ${it.defaultVeneer || ''} ${it.defaultEdgeBand || ''} ${it.unit}`.toLowerCase();
          if (!hay.includes(q)) return false;
        }
        return true;
      })
      .sort((a, b) => {
        const ka = kindOrder[resolveItemKind(a)] ?? 9;
        const kb = kindOrder[resolveItemKind(b)] ?? 9;
        if (ka !== kb) return ka - kb;
        return a.name.localeCompare(b.name, 'ar');
      });
  }, [items, balanceFilter, balanceSearch, criticalNames]);

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[2px] flex items-center justify-center p-2 sm:p-4">
      <div className="bg-white border border-slate-200 rounded-xl w-full max-w-[96vw] xl:max-w-[1360px] max-h-[94vh] flex flex-col overflow-hidden">
        <div className="px-5 py-3 border-b border-slate-200 flex items-center justify-between bg-slate-50/70">
          <div className="flex items-center gap-2.5">
            <Warehouse className="w-4 h-4 text-teal-700 shrink-0" />
            <div>
              <h2 className="text-sm font-bold text-slate-900 leading-tight">إدارة المخزن</h2>
              <p className="text-[11px] text-slate-500">
                متابعة الأرصدة والقدرة الإنتاجية (CNC والأوجه الجاهزة) وحركات الصرف والوارد
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-500 hover:text-slate-900 rounded-lg hover:bg-slate-200/60 cursor-pointer"
            aria-label="إغلاق"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 sm:p-5 space-y-3.5 overflow-y-auto text-[12px]">
          {/* Top Operational Alerts & Insights Strip */}
          <div className="grid grid-cols-2 lg:grid-cols-4 border border-slate-200 rounded-lg divide-y lg:divide-y-0 lg:divide-x lg:divide-x-reverse divide-slate-200 bg-slate-50/50">
            {/* 1. Depleted / Negative Stock */}
            <button
              type="button"
              onClick={() => {
                setTab('balance');
                setBalanceFilter(topAlertsSummary.depleted.length > 0 ? 'critical' : 'all');
              }}
              className={`px-3.5 py-2.5 flex items-center justify-between gap-2 text-right transition-colors cursor-pointer ${
                topAlertsSummary.depleted.length > 0 ? 'bg-rose-50/70 hover:bg-rose-50' : 'hover:bg-slate-100/70'
              }`}
            >
              <div className="min-w-0">
                <div className="text-[11px] text-slate-700 font-semibold">مواد نافذة أو بالسالب</div>
                <div className={`text-[10px] truncate ${topAlertsSummary.depleted.length > 0 ? 'text-rose-700 font-semibold' : 'text-emerald-700'}`}>
                  {topAlertsSummary.depleted.length > 0
                    ? topAlertsSummary.depleted.slice(0, 2).map((i) => i.name).join(' · ')
                    : 'لا توجد مواد نافذة حالياً'}
                </div>
              </div>
              <div
                className={`text-base font-bold font-mono-tabular whitespace-nowrap ${
                  topAlertsSummary.depleted.length > 0 ? 'text-rose-700' : 'text-emerald-700'
                }`}
              >
                {topAlertsSummary.depleted.length}
              </div>
            </button>

            {/* 2. Near Critical Threshold */}
            <button
              type="button"
              onClick={() => {
                setTab('balance');
                setBalanceFilter(topAlertsSummary.nearLow.length > 0 ? 'critical' : 'all');
              }}
              className={`px-3.5 py-2.5 flex items-center justify-between gap-2 text-right transition-colors cursor-pointer ${
                topAlertsSummary.nearLow.length > 0 ? 'bg-amber-50/60 hover:bg-amber-50' : 'hover:bg-slate-100/70'
              }`}
            >
              <div className="min-w-0">
                <div className="text-[11px] text-slate-700 font-semibold">قريبة من الحد الحرج</div>
                <div className={`text-[10px] truncate ${topAlertsSummary.nearLow.length > 0 ? 'text-amber-800 font-semibold' : 'text-slate-400'}`}>
                  {topAlertsSummary.nearLow.length > 0
                    ? topAlertsSummary.nearLow.slice(0, 2).map((i) => i.name).join(' · ')
                    : 'جميع الأرصدة فوق الحد الحرج'}
                </div>
              </div>
              <div
                className={`text-base font-bold font-mono-tabular whitespace-nowrap ${
                  topAlertsSummary.nearLow.length > 0 ? 'text-amber-700' : 'text-slate-600'
                }`}
              >
                {topAlertsSummary.nearLow.length}
              </div>
            </button>

            {/* 3. Setup Completeness: Unlinked Faces / Missing Images */}
            <button
              type="button"
              onClick={() => {
                if (topAlertsSummary.firstSetupItem) {
                  openQuickIncoming(topAlertsSummary.firstSetupItem);
                } else {
                  setTab('incoming');
                }
              }}
              className="px-3.5 py-2.5 flex items-center justify-between gap-2 text-right hover:bg-slate-100/70 transition-colors cursor-pointer"
            >
              <div className="min-w-0">
                <div className="text-[11px] text-slate-700 font-semibold">تهيئة الروابط والصور</div>
                <div className="text-[10px] text-slate-500 truncate">
                  {topAlertsSummary.unlinkedFaces.length > 0
                    ? `${topAlertsSummary.unlinkedFaces.length} وجه جاهز بدون قشرة مرتبطة`
                    : topAlertsSummary.missingEdge.length > 0
                    ? `${topAlertsSummary.missingEdge.length} صنف بدون شريط حافة مرتبط`
                    : topAlertsSummary.missingImages.length > 0
                    ? `${topAlertsSummary.missingImages.length} صنف بدون صورة للفاتورة`
                    : 'جميع الروابط والصور مكتملة'}
                </div>
              </div>
              <div
                className={`text-base font-bold font-mono-tabular whitespace-nowrap ${
                  topAlertsSummary.unlinkedFaces.length > 0
                    ? 'text-amber-700'
                    : topAlertsSummary.setupIssuesCount > 0
                    ? 'text-sky-700'
                    : 'text-emerald-700'
                }`}
              >
                {topAlertsSummary.setupIssuesCount}
              </div>
            </button>

            {/* 4. Core Bottleneck & Latest Movement */}
            <button
              type="button"
              onClick={() => setTab('consumed')}
              className="px-3.5 py-2.5 flex items-center justify-between gap-2 text-right hover:bg-slate-100/70 transition-colors cursor-pointer"
            >
              <div className="min-w-0">
                <div className="text-[11px] text-slate-700 font-semibold">
                  {topAlertsSummary.bottleneck
                    ? `أقل مادة أساسية: ${topAlertsSummary.bottleneck.item.name}`
                    : 'حركات المخزن'}
                </div>
                <div className="text-[10px] text-slate-500 truncate font-mono-tabular">
                  {topAlertsSummary.latestMovement
                    ? `آخر حركة: ${topAlertsSummary.latestMovement.date} (${topAlertsSummary.latestMovement.type} · ${topAlertsSummary.latestMovement.itemName})`
                    : 'لا توجد حركات مسجلة بعد'}
                </div>
              </div>
              <div
                className={`text-sm font-bold font-mono-tabular whitespace-nowrap ${
                  topAlertsSummary.bottleneck && getWarehouseItemStatus(topAlertsSummary.bottleneck.item).remaining <= 0
                    ? 'text-rose-700'
                    : 'text-teal-800'
                }`}
              >
                {topAlertsSummary.bottleneck
                  ? `${getWarehouseItemStatus(topAlertsSummary.bottleneck.item).remaining} ${topAlertsSummary.bottleneck.item.unit}`
                  : `${movements.length}`}
              </div>
            </button>
          </div>

          {criticalItems.length > 0 && (
            <div className="rounded-lg border border-rose-200 bg-rose-50/70 px-3.5 py-2 text-rose-900 flex flex-wrap items-center justify-between gap-2 text-[11px]">
              <div className="flex flex-wrap items-center gap-2">
                <span className="font-bold whitespace-nowrap">
                  تنبيه نواقص وحد حرج ({criticalItems.length} مادة):
                </span>
                <span className="text-rose-800">
                  {criticalItems
                    .slice(0, 5)
                    .map((it) => `${it.name} (${getWarehouseItemStatus(it).remaining} ${it.unit})`)
                    .join(' · ')}
                  {criticalItems.length > 5 ? ` · +${criticalItems.length - 5} أخرى` : ''}
                </span>
              </div>
              <button
                type="button"
                onClick={() => {
                  setTab('balance');
                  setBalanceFilter('critical');
                }}
                className="px-2.5 py-1 text-[11px] font-semibold bg-white text-rose-700 border border-rose-200 rounded-md hover:bg-rose-100 cursor-pointer whitespace-nowrap shrink-0"
              >
                عرض النواقص فقط
              </button>
            </div>
          )}

          {/* Main Navigation Tabs */}
          <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 pb-2.5">
            <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-lg">
              {[
                { id: 'balance', label: `رصيد المخزن (${items.length})` },
                { id: 'incoming', label: 'تزويد وارد / إضافة مادة' },
                { id: 'consumed', label: 'الصرف والحركات' },
                { id: 'bom', label: 'تركيبة المواد' },
                { id: 'preview', label: 'معاينة وحاسبة الباب الكامل' },
                { id: 'locks', label: `8) أنواع الكيلونات (${lockTypeItems.length})` },
              ].map((t) => (
                <button
                  key={t.id}
                  type="button"
                  onClick={() => setTab(t.id as typeof tab)}
                  className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md font-semibold cursor-pointer text-[11px] transition-colors whitespace-nowrap shrink-0 ${
                    tab === t.id
                      ? t.id === 'preview'
                        ? 'bg-teal-700 text-white shadow-xs'
                        : 'bg-white text-slate-900 shadow-xs'
                      : t.id === 'preview'
                      ? 'text-teal-800 hover:bg-teal-50'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {t.id === 'preview' && <Eye className="w-3.5 h-3.5" />}
                  <span>{t.label}</span>
                </button>
              ))}
            </div>

            {tab === 'balance' && (
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => setTab('preview')}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-[11px] font-semibold text-teal-800 bg-teal-50 border border-teal-200 hover:bg-teal-100 rounded-lg cursor-pointer whitespace-nowrap shrink-0"
                >
                  <Eye className="w-3.5 h-3.5" />
                  <span>معاينة الباب الكامل</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setInQty(0);
                    setTab('incoming');
                  }}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-[11px] font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded-lg cursor-pointer whitespace-nowrap shrink-0"
                >
                  <Plus className="w-3.5 h-3.5" />
                  <span>إدخال مادة / شريط / قشرة</span>
                </button>
              </div>
            )}
          </div>

          {tab === 'balance' && (
            <div className="space-y-3">
              {/* Filter & Search Toolbar */}
              <div className="flex flex-wrap items-center justify-between gap-2.5">
                <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-lg">
                  {[
                    { id: 'all', label: `الكل (${items.length})` },
                    { id: 'shared', label: `أساسية و MDF (${sharedAndMdfItems.length})` },
                    { id: 'veneer', label: `القشرات (${veneerItems.length})` },
                    { id: 'edge_band', label: `أشرطة الحافة (${edgeBandItems.length})` },
                    { id: 'face_large', label: `أوجه 91×235 (${faceLargeItems.length})` },
                    { id: 'face_small', label: `أوجه 91×215 (${faceSmallItems.length})` },
                    { id: 'critical', label: `نواقص وحرجة (${criticalItems.length})` },
                  ].map((f) => (
                    <button
                      key={f.id}
                      type="button"
                      onClick={() => setBalanceFilter(f.id as typeof balanceFilter)}
                      className={`px-2.5 py-1 rounded-md text-[11px] font-medium cursor-pointer transition-colors whitespace-nowrap shrink-0 ${
                        balanceFilter === f.id
                          ? f.id === 'critical'
                            ? 'bg-rose-700 text-white'
                            : 'bg-white text-slate-900 shadow-xs font-semibold'
                          : f.id === 'critical' && criticalItems.length > 0
                          ? 'text-rose-700 hover:bg-rose-50'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      {f.label}
                    </button>
                  ))}
                </div>

                <div className="relative w-full sm:w-64">
                  <Search className="w-3.5 h-3.5 text-slate-400 absolute right-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={balanceSearch}
                    onChange={(e) => setBalanceSearch(e.target.value)}
                    placeholder="بحث باسم المادة أو اللون أو الربط..."
                    className="w-full h-9 sm:h-8 pr-8 pl-2.5 bg-white border border-slate-200 rounded-lg text-xs sm:text-[11px] focus:outline-none focus:border-teal-600"
                  />
                </div>
              </div>

              {/* Mobile Card View for Warehouse Inventory */}
              <div className="md:hidden space-y-2">
                {visibleBalanceItems.length === 0 ? (
                  <div className="py-8 text-center text-slate-400 border border-slate-200 rounded-lg bg-white">
                    <div>لا توجد أصناف مطابقة للفلتر أو البحث الحالي.</div>
                    {(balanceFilter !== 'all' || balanceSearch.trim() !== '') && (
                      <button
                        type="button"
                        onClick={() => {
                          setBalanceFilter('all');
                          setBalanceSearch('');
                        }}
                        className="mt-2 px-3 py-1.5 text-xs font-semibold text-teal-700 bg-teal-50 rounded-md hover:bg-teal-100 cursor-pointer"
                      >
                        عرض جميع الأصناف
                      </button>
                    )}
                  </div>
                ) : (
                  visibleBalanceItems.map((it) => {
                    const st = getWarehouseItemStatus(it);
                    const kind = resolveItemKind(it);
                    const sec = kindSectionLabel(kind);
                    const capDisplay = formatCapDisplay(it, kind, st.remaining);
                    return (
                      <div
                        key={it.id}
                        className={`p-3 rounded-xl border bg-white space-y-2 ${
                          st.isCritical ? 'border-rose-300 bg-rose-50/35' : 'border-slate-200'
                        }`}
                      >
                        <div className="flex items-start justify-between gap-2">
                          <div className="min-w-0">
                            <span className={`text-[10px] font-bold ${sec.cls}`}>{sec.label}</span>
                            <div className="font-bold text-sm text-slate-900 truncate">{it.name}</div>
                            {it.itemCode && (
                              <div className="text-[11px] font-mono-tabular text-slate-500">كود: {it.itemCode}</div>
                            )}
                          </div>
                          <span
                            className={`text-[11px] font-bold px-2 py-0.5 rounded-md shrink-0 ${
                              st.tone === 'danger'
                                ? 'bg-rose-100 text-rose-800'
                                : st.tone === 'warning'
                                ? 'bg-amber-100 text-amber-800'
                                : st.tone === 'muted'
                                ? 'bg-slate-100 text-slate-600'
                                : 'bg-emerald-100 text-emerald-800'
                            }`}
                          >
                            {st.label}
                          </span>
                        </div>

                        <div className="grid grid-cols-3 gap-2 text-center bg-slate-50 border border-slate-100 rounded-lg p-2 font-mono-tabular">
                          <div>
                            <div className="text-[10px] text-slate-500">المتبقي</div>
                            <div className={`text-sm font-bold ${st.remaining <= 0 && (it.incomingQty > 0 || it.consumedQty > 0) ? 'text-rose-700' : 'text-slate-900'}`}>
                              {st.remaining} {it.unit}
                            </div>
                          </div>
                          <div>
                            <div className="text-[10px] text-slate-500">يكفي</div>
                            <div className="text-xs font-bold text-teal-800 pt-0.5">{capDisplay}</div>
                          </div>
                          <div>
                            <div className="text-[10px] text-slate-500">الحد الحرج</div>
                            <div className="text-xs text-slate-600 pt-0.5">{it.minAlert}</div>
                          </div>
                        </div>

                        <div className="flex items-center gap-2 pt-0.5">
                          <button
                            type="button"
                            onClick={() => openQuickIncoming(it)}
                            className="flex-1 min-h-10 px-3 text-xs font-bold text-teal-800 bg-teal-50 border border-teal-200 rounded-lg hover:bg-teal-100 cursor-pointer"
                          >
                            + تزويد وارد
                          </button>
                          <button
                            type="button"
                            onClick={() => onDeleteItem(it.name)}
                            className="min-h-10 px-3 text-rose-600 bg-rose-50 border border-rose-200 rounded-lg hover:bg-rose-100 cursor-pointer"
                            aria-label={`حذف ${it.name}`}
                          >
                            <Trash2 className="w-4 h-4" />
                          </button>
                        </div>
                      </div>
                    );
                  })
                )}
              </div>

              {/* Desktop Aligned Inventory Table */}
              <div className="hidden md:block border border-slate-200 rounded-lg overflow-hidden bg-white">
                <div className="overflow-x-auto">
                  <table className="w-full text-right border-collapse min-w-[920px] text-[11px]">
                    <thead className="bg-slate-50 border-b border-slate-200 text-slate-600 text-[11px]">
                      <tr>
                        <th className="py-2 px-3">القسم</th>
                        <th className="py-2 px-3">المادة / الموديل / اللون</th>
                        <th className="py-2 px-2.5">الربط (قشرة / شريط)</th>
                        <th className="py-2 px-2 text-center">الوحدة</th>
                        <th className="py-2 px-2 text-center">الوارد</th>
                        <th className="py-2 px-2 text-center">المستهلك</th>
                        <th className="py-2 px-2 text-center">المتبقي</th>
                        <th className="py-2 px-2.5 text-center">يكفي تقريباً (باب)</th>
                        <th className="py-2 px-2 text-center">الحد الحرج</th>
                        <th className="py-2 px-2 text-center">الحالة</th>
                        <th className="py-2 px-2.5 text-center">إجراء</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {visibleBalanceItems.length === 0 ? (
                        <tr>
                          <td colSpan={11} className="py-8 text-center text-slate-400">
                            <div>لا توجد أصناف مطابقة للفلتر أو البحث الحالي.</div>
                            {(balanceFilter !== 'all' || balanceSearch.trim() !== '') && (
                              <button
                                type="button"
                                onClick={() => {
                                  setBalanceFilter('all');
                                  setBalanceSearch('');
                                }}
                                className="mt-2 px-3 py-1 text-[11px] font-semibold text-teal-700 bg-teal-50 rounded-md hover:bg-teal-100 cursor-pointer"
                              >
                                عرض جميع الأصناف
                              </button>
                            )}
                          </td>
                        </tr>
                      ) : (
                        visibleBalanceItems.map((it) => {
                          const st = getWarehouseItemStatus(it);
                          const kind = resolveItemKind(it);
                          const sec = kindSectionLabel(kind);
                          const linkParts: string[] = [];
                          if (it.defaultVeneer) linkParts.push(`قشرة: ${it.defaultVeneer}`);
                          if (it.defaultEdgeBand) linkParts.push(`شريط: ${it.defaultEdgeBand}`);

                          const capDisplay = formatCapDisplay(it, kind, st.remaining);

                          return (
                            <tr
                              key={it.id}
                              className={`hover:bg-slate-50/70 transition-colors ${
                                st.isCritical ? 'bg-rose-50/35' : ''
                              }`}
                            >
                              <td className={`py-2 px-3 font-semibold whitespace-nowrap ${sec.cls}`}>
                                {sec.label}
                              </td>
                              <td className="py-2 px-3 font-bold text-slate-900">
                                <div>{it.name}</div>
                                {it.itemCode && (
                                  <div className="text-[10px] font-mono-tabular font-normal text-slate-500">
                                    كود: {it.itemCode}
                                  </div>
                                )}
                              </td>
                              <td className="py-2 px-2.5 text-slate-600">
                                {linkParts.length ? linkParts.join(' · ') : '—'}
                              </td>
                              <td className="py-2 px-2 text-center text-slate-600">{it.unit}</td>
                              <td className="py-2 px-2 text-center font-mono-tabular text-slate-700">
                                {it.incomingQty}
                              </td>
                              <td className="py-2 px-2 text-center font-mono-tabular text-amber-700">
                                {it.consumedQty}
                              </td>
                              <td
                                className={`py-2 px-2 text-center font-mono-tabular font-bold ${
                                  st.remaining <= 0 && (it.incomingQty > 0 || it.consumedQty > 0)
                                    ? 'text-rose-700'
                                    : 'text-slate-900'
                                }`}
                              >
                                {st.remaining}
                              </td>
                              <td className="py-2 px-2.5 text-center font-mono-tabular font-semibold text-teal-800 whitespace-nowrap">
                                {capDisplay}
                              </td>
                              <td className="py-2 px-2 text-center font-mono-tabular text-slate-500">
                                {it.minAlert}
                              </td>
                              <td className="py-2 px-2 text-center font-semibold whitespace-nowrap">
                                {st.tone === 'danger' && <span className="text-rose-700">{st.label}</span>}
                                {st.tone === 'warning' && <span className="text-amber-700">{st.label}</span>}
                                {st.tone === 'muted' && <span className="text-slate-500">{st.label}</span>}
                                {st.tone === 'ok' && <span className="text-emerald-700">{st.label}</span>}
                              </td>
                              <td className="py-2 px-2.5 text-center whitespace-nowrap">
                                <div className="inline-flex items-center gap-2">
                                  <button
                                    type="button"
                                    onClick={() => openQuickIncoming(it)}
                                    className="px-2 py-0.5 text-[10px] font-semibold text-teal-800 bg-teal-50 border border-teal-200 rounded hover:bg-teal-100 cursor-pointer"
                                    title="تزويد كمية واردة أو تعديل الربط"
                                  >
                                    + وارد
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => onDeleteItem(it.name)}
                                    className="text-rose-600 hover:text-rose-800 cursor-pointer p-0.5"
                                    aria-label={`حذف ${it.name}`}
                                  >
                                    <Trash2 className="w-3.5 h-3.5 inline" />
                                  </button>
                                </div>
                              </td>
                            </tr>
                          );
                        })
                      )}
                    </tbody>
                  </table>
                </div>
              </div>

              <div className="flex flex-wrap items-center justify-between gap-2 pt-0.5">
                <button
                  type="button"
                  onClick={onResetDefaults}
                  className="px-3 py-1.5 text-[11px] font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-lg cursor-pointer"
                >
                  تهيئة مواد التركيبة الافتراضية
                </button>
                <span className="text-[11px] text-slate-500">
                  تُخصم المواد والقشرات والأوجه وأشرطة الحافة تلقائياً عند حفظ أو تعديل أي فاتورة وتُعاد عند حذفها.
                </span>
              </div>
            </div>
          )}

          {tab === 'incoming' && (() => {
            const targetItemName = resolveFormattedIncomingName(inName, inKind);
            const curRemaining = matchedIncomingItem
              ? getWarehouseItemStatus(matchedIncomingItem).remaining
              : 0;
            const projectedRemaining = roundQty(curRemaining + (Number(inQty) || 0));
            const supportsImage =
              inKind === 'veneer' ||
              inKind === 'edge_band' ||
              inKind === 'face_large' ||
              inKind === 'face_small';

            const renderLinkedEdgeNotice = () => {
              const rawEdge = inDefaultEdgeBand.trim();
              if (!rawEdge) return null;
              if (linkedEdgeCard) {
                const eSt = getWarehouseItemStatus(linkedEdgeCard);
                return (
                  <div className="mt-1.5 flex flex-wrap items-center justify-between gap-2 px-2.5 py-1.5 rounded-md border border-teal-200 bg-teal-50/70 text-[11px]">
                    <div className="text-teal-900">
                      <span className="font-semibold">بطاقة {linkedEdgeCard.name} موجودة</span>
                      <span className="mx-1 text-slate-400">·</span>
                      <span>
                        المتبقي:{' '}
                        <strong className={`font-mono-tabular ${eSt.remaining <= 0 ? 'text-rose-700' : 'text-teal-800'}`}>
                          {eSt.remaining} {linkedEdgeCard.unit}
                        </strong>
                      </span>
                    </div>
                    <div className="flex items-center gap-1.5">
                      <input
                        type="number"
                        min={0}
                        step="0.1"
                        value={quickEdgeQty || ''}
                        onChange={(e) => setQuickEdgeQty(Number(e.target.value) || 0)}
                        placeholder="كمية..."
                        className="w-20 h-7 px-2 bg-white border border-slate-300 rounded text-[11px] font-mono-tabular"
                      />
                      <button
                        type="button"
                        onClick={() =>
                          handleQuickTopupLinkedCard(linkedEdgeCard, quickEdgeQty, () =>
                            setQuickEdgeQty(0)
                          )
                        }
                        disabled={quickEdgeQty <= 0}
                        className="px-2.5 h-7 rounded bg-teal-700 text-white font-semibold hover:bg-teal-800 disabled:bg-slate-200 disabled:text-slate-400 cursor-pointer whitespace-nowrap"
                      >
                        تزويد كميتها
                      </button>
                    </div>
                  </div>
                );
              }
              if (dismissedEdgePrompt === rawEdge) return null;
              return (
                <div className="mt-1.5 flex flex-wrap items-center justify-between gap-2 px-2.5 py-1.5 rounded-md border border-amber-300 bg-amber-50 text-[11px]">
                  <span className="text-amber-900 font-medium">
                    بطاقة شريط الحافة «{formatEdgeBandItemName(rawEdge)}» غير موجودة — إضافة بطاقة المادة؟
                  </span>
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => handleCreateLinkedCard('edge_band')}
                      className="px-2.5 py-1 rounded bg-amber-700 text-white font-semibold hover:bg-amber-800 cursor-pointer whitespace-nowrap"
                    >
                      نعم، إضافة البطاقة
                    </button>
                    <button
                      type="button"
                      onClick={() => setDismissedEdgePrompt(rawEdge)}
                      className="px-2 py-1 rounded bg-white border border-slate-300 text-slate-700 hover:bg-slate-100 cursor-pointer whitespace-nowrap"
                    >
                      لا
                    </button>
                  </div>
                </div>
              );
            };

            const renderLinkedVeneerNotice = () => {
              const rawVen = inDefaultVeneer.trim();
              if (!rawVen) return null;
              if (linkedVeneerCard) {
                const vSt = getWarehouseItemStatus(linkedVeneerCard);
                return (
                  <div className="mt-1.5 flex flex-wrap items-center justify-between gap-2 px-2.5 py-1.5 rounded-md border border-sky-200 bg-sky-50/70 text-[11px]">
                    <div className="text-sky-900">
                      <span className="font-semibold">بطاقة {linkedVeneerCard.name} موجودة</span>
                      <span className="mx-1 text-slate-400">·</span>
                      <span>
                        المتبقي:{' '}
                        <strong className={`font-mono-tabular ${vSt.remaining <= 0 ? 'text-rose-700' : 'text-sky-800'}`}>
                          {vSt.remaining} {linkedVeneerCard.unit}
                        </strong>
                      </span>
                    </div>
                    <div className="flex items-center gap-1.5">
                      <input
                        type="number"
                        min={0}
                        step="0.1"
                        value={quickVenQty || ''}
                        onChange={(e) => setQuickVenQty(Number(e.target.value) || 0)}
                        placeholder="كمية..."
                        className="w-20 h-7 px-2 bg-white border border-slate-300 rounded text-[11px] font-mono-tabular"
                      />
                      <button
                        type="button"
                        onClick={() =>
                          handleQuickTopupLinkedCard(linkedVeneerCard, quickVenQty, () =>
                            setQuickVenQty(0)
                          )
                        }
                        disabled={quickVenQty <= 0}
                        className="px-2.5 h-7 rounded bg-sky-700 text-white font-semibold hover:bg-sky-800 disabled:bg-slate-200 disabled:text-slate-400 cursor-pointer whitespace-nowrap"
                      >
                        تزويد كميتها
                      </button>
                    </div>
                  </div>
                );
              }
              if (dismissedVenPrompt === rawVen) return null;
              return (
                <div className="mt-1.5 flex flex-wrap items-center justify-between gap-2 px-2.5 py-1.5 rounded-md border border-amber-300 bg-amber-50 text-[11px]">
                  <span className="text-amber-900 font-medium">
                    بطاقة القشرة «{formatVeneerItemName(rawVen)}» غير موجودة — إضافة بطاقة المادة؟
                  </span>
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => handleCreateLinkedCard('veneer')}
                      className="px-2.5 py-1 rounded bg-amber-700 text-white font-semibold hover:bg-amber-800 cursor-pointer whitespace-nowrap"
                    >
                      نعم، إضافة البطاقة
                    </button>
                    <button
                      type="button"
                      onClick={() => setDismissedVenPrompt(rawVen)}
                      className="px-2 py-1 rounded bg-white border border-slate-300 text-slate-700 hover:bg-slate-100 cursor-pointer whitespace-nowrap"
                    >
                      لا
                    </button>
                  </div>
                </div>
              );
            };

            const latestMovement = matchedIncomingItem
              ? movements.find((m) => m.itemName === matchedIncomingItem.name)
              : undefined;

            const deleteDeps = matchedIncomingItem
              ? {
                  bomCount: bomRules.filter((r) => r.itemName === matchedIncomingItem.name).length,
                  linkedByItems: items
                    .filter((it) => {
                      if (it.name === matchedIncomingItem.name) return false;
                      const mLow = matchedIncomingItem.name.trim().toLowerCase();
                      const mVen = extractVeneerColorName(matchedIncomingItem.name).toLowerCase();
                      const mEdg = extractEdgeBandName(matchedIncomingItem.name).toLowerCase();
                      const dv = (it.defaultVeneer || '').trim().toLowerCase();
                      const de = (it.defaultEdgeBand || '').trim().toLowerCase();
                      return (
                        (dv && (dv === mLow || (mVen && dv === mVen))) ||
                        (de && (de === mLow || (mEdg && de === mEdg)))
                      );
                    })
                    .map((it) => it.name),
                }
              : { bomCount: 0, linkedByItems: [] as string[] };

            return (
            <form onSubmit={handleIncoming} className="border border-slate-200 rounded-lg p-3.5 space-y-3 bg-slate-50/40">
              {/* Card Management Header Bar */}
              <div className="flex flex-wrap items-center justify-between gap-2 pb-2.5 border-b border-slate-200">
                <div className="flex items-center gap-2 text-[11px]">
                  <span className="font-bold text-slate-800">إدارة بطاقة المادة:</span>
                  {matchedIncomingItem ? (
                    <span className="px-2 py-0.5 rounded bg-teal-50 border border-teal-200 text-teal-800 font-semibold">
                      بطاقة مسجلة ({matchedIncomingItem.name})
                    </span>
                  ) : (
                    <span className="px-2 py-0.5 rounded bg-slate-100 border border-slate-200 text-slate-600">
                      إدخال جديد / اختر مادة لتعديلها
                    </span>
                  )}
                </div>
                <div className="flex flex-wrap items-center gap-1.5">
                  <button
                    type="button"
                    onClick={resetIncomingCard}
                    className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md border border-slate-200 bg-white text-slate-700 hover:bg-slate-100 text-[11px] font-semibold cursor-pointer whitespace-nowrap"
                  >
                    <RotateCcw className="w-3 h-3" />
                    <span>بطاقة جديدة / تفريغ</span>
                  </button>
                  {matchedIncomingItem && (
                    <>
                      <button
                        type="button"
                        onClick={() => {
                          if (cardPanel === 'rename') {
                            setCardPanel('none');
                          } else {
                            setRenameInput(matchedIncomingItem.name);
                            setCardPanel('rename');
                          }
                        }}
                        className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-md border text-[11px] font-semibold cursor-pointer whitespace-nowrap ${
                          cardPanel === 'rename'
                            ? 'bg-sky-700 text-white border-sky-700'
                            : 'bg-sky-50 text-sky-800 border-sky-200 hover:bg-sky-100'
                        }`}
                      >
                        <Pencil className="w-3 h-3" />
                        <span>تعديل الاسم</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          if (cardPanel === 'adjust') {
                            setCardPanel('none');
                          } else {
                            setAdjustQtyInput(curRemaining);
                            setAdjustNoteInput('');
                            setCardPanel('adjust');
                          }
                        }}
                        className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-md border text-[11px] font-semibold cursor-pointer whitespace-nowrap ${
                          cardPanel === 'adjust'
                            ? 'bg-amber-700 text-white border-amber-700'
                            : 'bg-amber-50 text-amber-800 border-amber-200 hover:bg-amber-100'
                        }`}
                      >
                        <SlidersHorizontal className="w-3 h-3" />
                        <span>تعديل الرصيد (جرد)</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => setCardPanel(cardPanel === 'delete' ? 'none' : 'delete')}
                        className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-md border text-[11px] font-semibold cursor-pointer whitespace-nowrap ${
                          cardPanel === 'delete'
                            ? 'bg-rose-700 text-white border-rose-700'
                            : 'bg-rose-50 text-rose-700 border-rose-200 hover:bg-rose-100'
                        }`}
                      >
                        <Trash2 className="w-3 h-3" />
                        <span>حذف البطاقة</span>
                      </button>
                    </>
                  )}
                </div>
              </div>

              {/* Inline Action Panel: Rename / Adjust Stock / Safe Delete */}
              {matchedIncomingItem && cardPanel === 'rename' && (
                <div className="p-2.5 rounded-lg border border-sky-200 bg-sky-50/70 space-y-2">
                  <div className="text-[11px] font-bold text-sky-900">
                    تعديل اسم بطاقة المادة (سيتم تحديث جميع الحركات والروابط والتركيبة تلقائياً)
                  </div>
                  <div className="flex flex-wrap items-center gap-2">
                    <input
                      type="text"
                      value={renameInput}
                      onChange={(e) => setRenameInput(e.target.value)}
                      placeholder="الاسم الجديد للبطاقة..."
                      className="flex-1 min-w-[200px] h-8 px-2.5 bg-white border border-sky-300 rounded-md text-[11px]"
                    />
                    <button
                      type="button"
                      onClick={() => {
                        const nextTrim = renameInput.trim();
                        if (!nextTrim || nextTrim === matchedIncomingItem.name) return;
                        if (onRenameItem(matchedIncomingItem.name, nextTrim)) {
                          const k = resolveItemKind(matchedIncomingItem);
                          if (k === 'veneer') setInName(extractVeneerColorName(nextTrim));
                          else if (k === 'edge_band') setInName(extractEdgeBandName(nextTrim));
                          else if (k === 'face_large' || k === 'face_small')
                            setInName(extractFaceModelName(nextTrim));
                          else setInName(nextTrim);
                          setCardPanel('none');
                        }
                      }}
                      className="px-3 h-8 rounded-md bg-sky-700 text-white text-[11px] font-semibold hover:bg-sky-800 cursor-pointer whitespace-nowrap"
                    >
                      حفظ الاسم الجديد
                    </button>
                    <button
                      type="button"
                      onClick={() => setCardPanel('none')}
                      className="px-2.5 h-8 rounded-md bg-white border border-slate-300 text-slate-700 text-[11px] hover:bg-slate-100 cursor-pointer"
                    >
                      إلغاء
                    </button>
                  </div>
                </div>
              )}

              {matchedIncomingItem && cardPanel === 'adjust' && (
                <div className="p-2.5 rounded-lg border border-amber-200 bg-amber-50/70 space-y-2">
                  <div className="flex flex-wrap items-center justify-between gap-2 text-[11px]">
                    <span className="font-bold text-amber-900">
                      تعديل كمية المخزون الفعلي (تسوية جردية)
                    </span>
                    <span className="text-amber-800 font-mono-tabular">
                      الرصيد المسجل حالياً: <strong>{curRemaining} {matchedIncomingItem.unit}</strong>
                    </span>
                  </div>
                  <div className="grid grid-cols-1 sm:grid-cols-4 gap-2 items-center">
                    <div>
                      <label className="block text-[10px] text-amber-900 mb-0.5">
                        الرصيد الفعلي بعد الجرد ({matchedIncomingItem.unit})
                      </label>
                      <input
                        type="number"
                        step="0.001"
                        value={adjustQtyInput}
                        onChange={(e) => setAdjustQtyInput(Number(e.target.value) || 0)}
                        className="w-full h-8 px-2.5 bg-white border border-amber-300 rounded-md text-[11px] font-mono-tabular"
                      />
                    </div>
                    <div className="sm:col-span-2">
                      <label className="block text-[10px] text-amber-900 mb-0.5">
                        سبب التسوية الجردية (اختياري)
                      </label>
                      <input
                        type="text"
                        value={adjustNoteInput}
                        onChange={(e) => setAdjustNoteInput(e.target.value)}
                        placeholder="مثال: جرد فعلي نهاية الشهر أو تصحيح رصيد..."
                        className="w-full h-8 px-2.5 bg-white border border-amber-300 rounded-md text-[11px]"
                      />
                    </div>
                    <div className="flex items-end gap-1.5 pt-3 sm:pt-4">
                      <button
                        type="button"
                        onClick={() => {
                          onAdjustStock(
                            matchedIncomingItem.name,
                            adjustQtyInput,
                            inDate,
                            adjustNoteInput
                          );
                          setCardPanel('none');
                        }}
                        className="flex-1 h-8 px-2.5 rounded-md bg-amber-700 text-white text-[11px] font-semibold hover:bg-amber-800 cursor-pointer whitespace-nowrap"
                      >
                        تطبيق التسوية
                      </button>
                      <button
                        type="button"
                        onClick={() => setCardPanel('none')}
                        className="h-8 px-2.5 rounded-md bg-white border border-slate-300 text-slate-700 text-[11px] hover:bg-slate-100 cursor-pointer"
                      >
                        إلغاء
                      </button>
                    </div>
                  </div>
                </div>
              )}

              {matchedIncomingItem && cardPanel === 'delete' && (
                <div className="p-2.5 rounded-lg border border-rose-300 bg-rose-50/80 space-y-2">
                  <div className="text-[11px] font-bold text-rose-900">
                    تأكيد حذف بطاقة «{matchedIncomingItem.name}» بالكامل من المخزن؟
                  </div>
                  {(deleteDeps.bomCount > 0 || deleteDeps.linkedByItems.length > 0) && (
                    <div className="text-[11px] text-rose-800 bg-white/80 border border-rose-200 rounded px-2.5 py-1.5">
                      ⚠️ تنبيه ارتباط: هذه المادة مرتبطة بـ{' '}
                      {deleteDeps.bomCount > 0 ? `${deleteDeps.bomCount} قاعدة في تركيبة المواد` : ''}
                      {deleteDeps.bomCount > 0 && deleteDeps.linkedByItems.length > 0 ? ' و' : ''}
                      {deleteDeps.linkedByItems.length > 0
                        ? `${deleteDeps.linkedByItems.length} صنف (${deleteDeps.linkedByItems.slice(0, 3).join('، ')})`
                        : ''}
                      .
                    </div>
                  )}
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={() => {
                        onDeleteItem(matchedIncomingItem.name);
                        resetIncomingCard();
                      }}
                      className="px-3 py-1.5 rounded-md bg-rose-700 text-white text-[11px] font-semibold hover:bg-rose-800 cursor-pointer"
                    >
                      تأكيد الحذف نهائياً
                    </button>
                    <button
                      type="button"
                      onClick={() => setCardPanel('none')}
                      className="px-3 py-1.5 rounded-md bg-white border border-slate-300 text-slate-700 text-[11px] hover:bg-slate-100 cursor-pointer"
                    >
                      إلغاء
                    </button>
                  </div>
                </div>
              )}

              <div>
                <label className="block text-slate-700 font-semibold mb-1.5">1) اختر نوع المادة المراد إدخالها *</label>
                <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-1.5">
                  {[
                    { id: 'veneer', label: 'قشرة خارجية (m2)' },
                    { id: 'edge_band', label: 'شريط الحافة (m)' },
                    { id: 'face_large', label: 'وجه جاهز 91×235' },
                    { id: 'face_small', label: 'وجه جاهز 91×215' },
                    { id: 'mdf', label: 'لوح MDF 280×210' },
                    { id: 'shared', label: 'خشب جام / أخرى' },
                  ].map((k) => (
                    <button
                      key={k.id}
                      type="button"
                      onClick={() => handleKindChange(k.id as WarehouseItemKind)}
                      className={`px-2.5 py-2 rounded-lg border text-[11px] font-semibold cursor-pointer transition-colors whitespace-nowrap ${
                        inKind === k.id
                          ? 'bg-teal-700 text-white border-teal-700'
                          : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-100'
                      }`}
                    >
                      {k.label}
                    </button>
                  ))}
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
                <div className="sm:col-span-2">
                  <label className="block text-slate-600 mb-1">
                    {inKind === 'veneer'
                      ? 'اسم / لون القشرة *'
                      : inKind === 'edge_band'
                      ? 'اسم / نوع شريط الحافة *'
                      : inKind === 'face_large' || inKind === 'face_small'
                      ? 'اسم موديل الوجه الجاهز (مثل XING-01) *'
                      : 'اسم المادة *'}
                  </label>
                  <input
                    type="text"
                    list="warehouse-items-list"
                    value={inName}
                    onChange={(e) => handleInNameChange(e.target.value)}
                    placeholder={
                      inKind === 'veneer'
                        ? 'مثال: جوزي غامق'
                        : inKind === 'edge_band'
                        ? 'مثال: LR-182 أو جوزي غامق'
                        : inKind === 'face_large' || inKind === 'face_small'
                        ? 'مثال: XING-01 أو AGI-001'
                        : 'اختر مادة أو اكتب اسماً جديداً...'
                    }
                    className="w-full h-8 px-2.5 bg-white border border-slate-200 rounded-lg text-[11px]"
                  />
                  <datalist id="warehouse-items-list">
                    {items.map((it) => (
                      <option key={it.id} value={it.name} />
                    ))}
                  </datalist>
                </div>
                <div>
                  <label className="block text-slate-600 mb-1">الكمية الواردة *</label>
                  <input
                    type="number"
                    min={0}
                    step="0.001"
                    value={inQty}
                    onChange={(e) => setInQty(Number(e.target.value) || 0)}
                    className="w-full h-8 px-2.5 font-mono-tabular bg-white border border-slate-200 rounded-lg text-[11px]"
                  />
                </div>
                <div>
                  <label className="block text-slate-600 mb-1">الوحدة</label>
                  <input
                    type="text"
                    value={inUnit}
                    onChange={(e) => setInUnit(e.target.value)}
                    placeholder="m2 / قطعة / m / m3"
                    className="w-full h-8 px-2.5 bg-white border border-slate-200 rounded-lg text-[11px]"
                  />
                </div>
                <div>
                  <label className="block text-slate-600 mb-1">الحد الحرج للتنبيه</label>
                  <input
                    type="number"
                    min={0}
                    step="0.001"
                    value={inMin}
                    onChange={(e) => setInMin(Number(e.target.value) || 0)}
                    className="w-full h-8 px-2.5 font-mono-tabular bg-white border border-slate-200 rounded-lg text-[11px]"
                  />
                </div>
                <div>
                  <label className="block text-slate-600 mb-1">التاريخ</label>
                  <input
                    type="date"
                    value={inDate}
                    onChange={(e) => setInDate(e.target.value)}
                    className="w-full h-8 px-2.5 font-mono-tabular bg-white border border-slate-200 rounded-lg text-[11px]"
                  />
                </div>

                {(inKind === 'face_large' || inKind === 'face_small') && (
                  <div className="sm:col-span-3 grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                    <div>
                      <label className="block text-slate-600 mb-1">
                        القشرة المرتبطة (للجرجوب والكفرات — تُعبأ تلقائياً في اللون)
                      </label>
                      <input
                        type="text"
                        list="incoming-veneers-list"
                        value={inDefaultVeneer}
                        onChange={(e) => {
                          setInDefaultVeneer(e.target.value);
                          setDismissedVenPrompt('');
                        }}
                        placeholder="اختياري: اسم القشرة الخاصة بهذا الوجه الجاهز..."
                        className="w-full h-8 px-2.5 bg-white border border-slate-200 rounded-lg text-[11px]"
                      />
                      {renderLinkedVeneerNotice()}
                    </div>
                    <div>
                      <label className="block text-slate-600 mb-1">
                        شريط الحافة المرتبط بهذا الوجه الجاهز
                      </label>
                      <input
                        type="text"
                        list="incoming-edge-bands-list"
                        value={inDefaultEdgeBand}
                        onChange={(e) => {
                          setInDefaultEdgeBand(e.target.value);
                          setDismissedEdgePrompt('');
                        }}
                        placeholder="اختياري: اسم/لون شريط الحافة الخاص بهذا الوجه..."
                        className="w-full h-8 px-2.5 bg-white border border-slate-200 rounded-lg text-[11px]"
                      />
                      {renderLinkedEdgeNotice()}
                    </div>
                  </div>
                )}

                {inKind === 'veneer' && (
                  <div className="sm:col-span-3">
                    <label className="block text-slate-600 mb-1">
                      شريط الحافة المرتبط بهذه القشرة (لـ CNC)
                    </label>
                    <input
                      type="text"
                      list="incoming-edge-bands-list"
                      value={inDefaultEdgeBand}
                      onChange={(e) => {
                        setInDefaultEdgeBand(e.target.value);
                        setDismissedEdgePrompt('');
                      }}
                      placeholder="اختياري: اسم/لون شريط الحافة الخاص بهذه القشرة..."
                      className="w-full h-8 px-2.5 bg-white border border-slate-200 rounded-lg text-[11px]"
                    />
                    {renderLinkedEdgeNotice()}
                  </div>
                )}

                <datalist id="incoming-veneers-list">
                  {veneerColorNames.map((v) => (
                    <option key={v} value={v} />
                  ))}
                </datalist>
                <datalist id="incoming-edge-bands-list">
                  {edgeBandNames.map((eb) => (
                    <option key={eb} value={eb} />
                  ))}
                </datalist>

                {supportsImage && (
                  <div className="sm:col-span-3">
                    <label className="block text-slate-600 mb-1">
                      صورة المادة (تظهر تلقائياً عند اختيار هذا الصنف في فاتورة العميل)
                    </label>
                    <input
                      ref={matImgInputRef}
                      type="file"
                      accept="image/*"
                      onChange={handleMatImageUpload}
                      className="hidden"
                    />
                    <div className="flex items-center gap-3 p-2 bg-white border border-slate-200 rounded-lg">
                      {inImageData ? (
                        <img
                          src={inImageData}
                          alt={targetItemName || 'صورة المادة'}
                          referrerPolicy="no-referrer"
                          className="w-12 h-12 rounded object-cover border border-slate-200 shrink-0"
                        />
                      ) : (
                        <div className="w-12 h-12 rounded border border-dashed border-slate-300 bg-slate-50 flex items-center justify-center text-slate-400 shrink-0">
                          <ImageIcon className="w-4 h-4" />
                        </div>
                      )}
                      <div className="flex-1 min-w-0 text-[11px] text-slate-600 truncate">
                        {inImageData
                          ? 'تم إرفاق صورة للمادة (ستُعرض في الفاتورة عند اختيارها)'
                          : 'اختياري: أرفق صورة للوجه الجاهز أو القشرة أو الشريط'}
                      </div>
                      <div className="flex items-center gap-1.5 shrink-0">
                        <button
                          type="button"
                          onClick={() => matImgInputRef.current?.click()}
                          className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded bg-teal-50 border border-teal-200 text-teal-800 font-semibold hover:bg-teal-100 cursor-pointer"
                        >
                          <Upload className="w-3.5 h-3.5" />
                          <span>{inImageData ? 'تغيير الصورة' : 'اختر صورة'}</span>
                        </button>
                        {inImageData && (
                          <button
                            type="button"
                            onClick={() => setInImageData('')}
                            className="px-2 py-1.5 rounded bg-white border border-slate-200 text-rose-700 hover:bg-rose-50 cursor-pointer"
                          >
                            إزالة
                          </button>
                        )}
                      </div>
                    </div>
                  </div>
                )}

                <div>
                  <label className="block text-slate-600 mb-1">كود المادة / المورد (اختياري)</label>
                  <input
                    type="text"
                    value={inItemCode}
                    onChange={(e) => setInItemCode(e.target.value)}
                    placeholder="مثال: FK-181 أو SUP-04"
                    className="w-full h-8 px-2.5 font-mono-tabular bg-white border border-slate-200 rounded-lg text-[11px]"
                  />
                </div>
                <div className="sm:col-span-2">
                  <label className="block text-slate-600 mb-1">ملاحظات</label>
                  <input
                    type="text"
                    value={inNotes}
                    onChange={(e) => setInNotes(e.target.value)}
                    className="w-full h-8 px-2.5 bg-white border border-slate-200 rounded-lg text-[11px]"
                  />
                </div>
              </div>

              {items.length > 0 && (
                <div className="space-y-1 pt-1">
                  {[
                    { label: 'مواد مشتركة و MDF:', list: sharedAndMdfItems, activeCls: 'bg-slate-100 border-slate-400 text-slate-900' },
                    { label: 'القشرات الخارجية:', list: veneerItems, activeCls: 'bg-sky-50 border-sky-400 text-sky-900' },
                    { label: 'أشرطة الحافة:', list: edgeBandItems, activeCls: 'bg-indigo-50 border-indigo-400 text-indigo-900' },
                    { label: 'أوجه عالية 91×235:', list: faceLargeItems, activeCls: 'bg-amber-50 border-amber-400 text-amber-900' },
                    { label: 'أوجه ناصية 91×215:', list: faceSmallItems, activeCls: 'bg-teal-50 border-teal-400 text-teal-900' },
                  ]
                    .filter((g) => g.list.length > 0)
                    .map((grp) => (
                      <div key={grp.label} className="flex flex-wrap items-center gap-1">
                        <span className="text-[10px] text-slate-500 min-w-[115px]">{grp.label}</span>
                        {grp.list.map((it) => (
                          <button
                            key={it.id}
                            type="button"
                            onClick={() => handleInNameChange(it.name)}
                            className={`px-2 py-0.5 rounded border text-[10px] cursor-pointer ${
                              inName === it.name || matchedIncomingItem?.id === it.id
                                ? `${grp.activeCls} font-semibold`
                                : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'
                            }`}
                          >
                            {it.name}
                          </button>
                        ))}
                      </div>
                    ))}
                </div>
              )}

              <button
                type="submit"
                className="w-full px-4 py-2 font-semibold text-white bg-teal-700 rounded-lg hover:bg-teal-800 cursor-pointer"
              >
                {inQty <= 0 && matchedIncomingItem
                  ? 'حفظ تعديلات البطاقة (الكود والصورة والربط)'
                  : 'إضافة للمخزن (تزويد وارد)'}
              </button>

              {/* Live Remaining Balance & Card Summary Directly Under the Submit Button */}
              <div
                className={`px-3 py-2 rounded-lg border text-xs space-y-1 ${
                  matchedIncomingItem
                    ? curRemaining <= 0
                      ? 'bg-rose-50 border-rose-200 text-rose-900'
                      : 'bg-teal-50/70 border-teal-200 text-teal-900'
                    : 'bg-white border-slate-200 text-slate-600'
                }`}
              >
                {matchedIncomingItem ? (
                  <>
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <div>
                        <span className="font-semibold">المتبقي الحالي ({matchedIncomingItem.name}): </span>
                        <strong className="font-mono-tabular text-sm">
                          {curRemaining} {matchedIncomingItem.unit}
                        </strong>
                        {inQty > 0 && (
                          <>
                            <span className="mx-1.5 text-slate-400">·</span>
                            <span>
                              المتوقع بعد الإضافة:{' '}
                              <strong className="font-mono-tabular text-emerald-800">
                                {projectedRemaining} {matchedIncomingItem.unit}
                              </strong>
                            </span>
                          </>
                        )}
                      </div>
                      <div className="font-mono-tabular text-[11px] font-semibold text-slate-700">
                        يكفي تقريباً: {formatCapDisplay(matchedIncomingItem, resolveItemKind(matchedIncomingItem), curRemaining)}
                      </div>
                    </div>
                    <div className="flex flex-wrap items-center gap-3 text-[11px] text-slate-600 pt-1 border-t border-slate-200/70 font-mono-tabular">
                      <span>إجمالي الوارد: <strong>{matchedIncomingItem.incomingQty}</strong></span>
                      <span>إجمالي المستهلك: <strong>{matchedIncomingItem.consumedQty}</strong></span>
                      {matchedIncomingItem.itemCode && (
                        <span>كود: <strong>{matchedIncomingItem.itemCode}</strong></span>
                      )}
                      {latestMovement && (
                        <span>
                          آخر حركة: {latestMovement.date} ({latestMovement.type} · {latestMovement.qty})
                        </span>
                      )}
                    </div>
                  </>
                ) : targetItemName ? (
                  <div>
                    <span className="font-semibold">بطاقة جديدة ({targetItemName}): </span>
                    <span>سيتم إنشاؤها برصيد مبدئي </span>
                    <strong className="font-mono-tabular">{inQty || 0} {inUnit}</strong>
                  </div>
                ) : (
                  <span>اختر مادة أو اكتب اسمها لعرض الكمية المتبقية لها هنا مباشرة.</span>
                )}
              </div>
            </form>
            );
          })()}

          {tab === 'consumed' && (
            <div className="space-y-3">
              <form onSubmit={handleConsumed} className="border border-slate-200 rounded-lg p-3.5 space-y-2.5 bg-slate-50/40">
                <div className="grid grid-cols-1 sm:grid-cols-4 gap-2.5">
                  <div>
                    <label className="block text-slate-600 mb-1">المادة</label>
                    <select
                      value={outName || items[0]?.name || ''}
                      onChange={(e) => setOutName(e.target.value)}
                      className="w-full h-8 px-2 bg-white border border-slate-200 rounded-lg text-[11px]"
                    >
                      {items.map((it) => (
                        <option key={it.id} value={it.name}>
                          {it.name} ({getCategoryLabel(resolveItemCategory(it, bomRules))})
                        </option>
                      ))}
                    </select>
                  </div>
                  <div>
                    <label className="block text-slate-600 mb-1">الكمية المستهلكة</label>
                    <input
                      type="number"
                      min={0}
                      step="0.001"
                      value={outQty}
                      onChange={(e) => setOutQty(Number(e.target.value) || 0)}
                      className="w-full h-8 px-2.5 font-mono-tabular bg-white border border-slate-200 rounded-lg text-[11px]"
                    />
                  </div>
                  <div>
                    <label className="block text-slate-600 mb-1">رقم الطلب (اختياري)</label>
                    <input
                      type="text"
                      value={outOrder}
                      onChange={(e) => setOutOrder(e.target.value)}
                      className="w-full h-8 px-2.5 bg-white border border-slate-200 rounded-lg text-[11px]"
                    />
                  </div>
                  <div>
                    <label className="block text-slate-600 mb-1">التاريخ</label>
                    <input
                      type="date"
                      value={outDate}
                      onChange={(e) => setOutDate(e.target.value)}
                      className="w-full h-8 px-2.5 font-mono-tabular bg-white border border-slate-200 rounded-lg text-[11px]"
                    />
                  </div>
                </div>
                <div className="flex items-center gap-2">
                  <input
                    type="text"
                    value={outNotes}
                    onChange={(e) => setOutNotes(e.target.value)}
                    placeholder="ملاحظات الصرف..."
                    className="flex-1 h-8 px-2.5 bg-white border border-slate-200 rounded-lg text-[11px]"
                  />
                  <button
                    type="submit"
                    className="px-4 py-1.5 font-semibold text-amber-900 bg-amber-100 border border-amber-300 rounded-lg hover:bg-amber-200 cursor-pointer"
                  >
                    تسجيل استهلاك يدوي
                  </button>
                </div>
              </form>

              <div className="flex flex-wrap items-center gap-1.5">
                <span className="text-slate-500">تصفية الحركات:</span>
                {[
                  { id: 'all', label: 'الكل' },
                  { id: 'cnc', label: 'CNC وقشرات' },
                  { id: 'imported', label: 'الأوجه الجاهزة' },
                  { id: 'shared', label: 'مواد مشتركة وأشرطة' },
                ].map((f) => (
                  <button
                    key={f.id}
                    type="button"
                    onClick={() => setMovFilter(f.id as typeof movFilter)}
                    className={`px-2.5 py-1 rounded-md border text-[10px] font-medium cursor-pointer ${
                      movFilter === f.id
                        ? 'bg-slate-900 text-white border-slate-900'
                        : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-50'
                    }`}
                  >
                    {f.label}
                  </button>
                ))}
              </div>

              <div className="border border-slate-200 rounded-lg overflow-hidden">
                <table className="w-full text-right border-collapse text-[11px]">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-600 text-[10px]">
                    <tr>
                      <th className="py-1.5 px-2.5">التاريخ</th>
                      <th className="py-1.5 px-2.5">المادة</th>
                      <th className="py-1.5 px-2.5 text-center">التصنيف</th>
                      <th className="py-1.5 px-2.5 text-center">النوع</th>
                      <th className="py-1.5 px-2.5 text-center">الكمية</th>
                      <th className="py-1.5 px-2.5">رقم الطلب</th>
                      <th className="py-1.5 px-2.5">ملاحظات</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {filteredMovements.length === 0 ? (
                      <tr>
                        <td colSpan={7} className="py-5 text-center text-slate-400">
                          لا توجد حركات مسجلة في هذا التصنيف
                        </td>
                      </tr>
                    ) : (
                      filteredMovements.map((m) => {
                        const isAuto = m.notes.startsWith(AUTO_INVOICE_PREFIX);
                        const cat: WarehouseCategory =
                          m.category ||
                          (() => {
                            const it = items.find((i) => i.name === m.itemName);
                            return it ? resolveItemCategory(it, bomRules) : 'shared';
                          })();
                        return (
                          <tr key={m.id} className={isAuto ? 'bg-sky-50/40' : ''}>
                            <td className="py-1.5 px-2.5 font-mono-tabular">{m.date}</td>
                            <td className="py-1.5 px-2.5 font-semibold">{m.itemName}</td>
                            <td className="py-1.5 px-2.5 text-center">
                              <span
                                className={`text-[10px] font-semibold ${
                                  cat === 'cnc'
                                    ? 'text-sky-700'
                                    : cat === 'imported'
                                    ? 'text-amber-700'
                                    : 'text-slate-600'
                                }`}
                              >
                                {getCategoryLabel(cat)}
                              </span>
                            </td>
                            <td className="py-1.5 px-2.5 text-center">{m.type}</td>
                            <td className="py-1.5 px-2.5 text-center font-mono-tabular">{m.qty}</td>
                            <td className="py-1.5 px-2.5 font-mono-tabular">{m.orderNumber || '—'}</td>
                            <td className="py-1.5 px-2.5 text-slate-600">{m.notes || '—'}</td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {tab === 'bom' && (
            <div className="space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2 p-2.5 rounded-lg bg-slate-50 border border-slate-200 text-slate-700">
                <div>
                  الموديل المحتوي على <strong>CNC- + رقم/حرف</strong> يذهب لقسم CNC، وباقي الموديلات تذهب للأوجه الجاهزة. اللون يحدد القشرة والشريط تلقائياً.
                </div>
                <button
                  type="button"
                  onClick={onResetDefaults}
                  className="px-3 py-1 font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-100 cursor-pointer"
                >
                  استعادة التركيبة الافتراضية
                </button>
              </div>

              <div className="grid grid-cols-1 lg:grid-cols-2 gap-3 items-start">
                {/* Panel 1: CNC */}
                <div className="border border-sky-200 rounded-lg overflow-hidden bg-white">
                  <div className="px-3 py-2 bg-sky-50 border-b border-sky-200">
                    <div className="font-bold text-sky-950">
                      1) CNC (الموديل يبدأ بـ CNC- + رقم/حرف)
                    </div>
                    <div className="text-[10px] text-sky-800">
                      لوح MDF 280×210 + قشرة (من خانة اللون) + خشب جام + شريط حافة مرتبط
                    </div>
                  </div>

                  <form onSubmit={handleSaveCncBom} className="p-2.5 bg-sky-50/30 border-b border-sky-100 space-y-2">
                    <div className="grid grid-cols-2 gap-2">
                      <div>
                        <label className="block text-slate-600 mb-1">القياس</label>
                        <select
                          value={cncBracket}
                          onChange={(e) => setCncBracket(e.target.value as BomSizeBracket)}
                          className="w-full h-8 px-2 bg-white border border-slate-200 rounded-lg text-[11px]"
                        >
                          <option value="small">90×215 فما دون (ناصية)</option>
                          <option value="large">90×216 إلى 90×233 (عالية)</option>
                        </select>
                      </div>
                      <div>
                        <label className="block text-slate-600 mb-1">المادة</label>
                        <input
                          type="text"
                          list="bom-cnc-items"
                          value={cncItemName}
                          onChange={(e) => {
                            setCncItemName(e.target.value);
                            const m = items.find((i) => i.name === e.target.value.trim());
                            if (m) setCncUnit(m.unit);
                          }}
                          className="w-full h-8 px-2 bg-white border border-slate-200 rounded-lg text-[11px]"
                        />
                        <datalist id="bom-cnc-items">
                          <option value="قشرة" />
                          <option value="لوح MDF 280*210" />
                          <option value="خشب جام" />
                          <option value="شريط الحافة" />
                        </datalist>
                      </div>
                      <div>
                        <label className="block text-slate-600 mb-1">الكمية / باب</label>
                        <input
                          type="number"
                          min={0}
                          step="0.001"
                          value={cncQty}
                          onChange={(e) => setCncQty(Number(e.target.value) || 0)}
                          className="w-full h-8 px-2 font-mono-tabular bg-white border border-slate-200 rounded-lg text-[11px]"
                        />
                      </div>
                      <div>
                        <label className="block text-slate-600 mb-1">الوحدة</label>
                        <input
                          type="text"
                          value={cncUnit}
                          onChange={(e) => setCncUnit(e.target.value)}
                          className="w-full h-8 px-2 bg-white border border-slate-200 rounded-lg text-[11px]"
                        />
                      </div>
                    </div>
                    <button
                      type="submit"
                      className="w-full py-1.5 font-semibold text-white bg-sky-700 rounded-lg hover:bg-sky-800 cursor-pointer"
                    >
                      إضافة / تحديث قاعدة CNC
                    </button>
                  </form>

                  <table className="w-full text-right border-collapse">
                    <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                      <tr>
                        <th className="py-2 px-3">القياس</th>
                        <th className="py-2 px-3">المادة</th>
                        <th className="py-2 px-2 text-center">الوحدة</th>
                        <th className="py-2 px-2 text-center">الكمية / باب</th>
                        <th className="py-2 px-2 text-center">حذف</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {cncRules.map((rule) => (
                        <tr key={rule.id}>
                          <td className="py-2 px-3 font-mono-tabular">
                            {rule.sizeBracket === 'small' ? '≤ 215' : '216–233'}
                          </td>
                          <td className="py-2 px-3 font-semibold">{rule.itemName}</td>
                          <td className="py-2 px-2 text-center">{rule.unit}</td>
                          <td className="py-2 px-2 text-center font-mono-tabular font-bold">{rule.qtyPerDoor}</td>
                          <td className="py-2 px-2 text-center">
                            <button
                              type="button"
                              onClick={() => onDeleteBomRule(rule.id)}
                              className="text-rose-600 hover:text-rose-800 cursor-pointer"
                              aria-label={`حذف قاعدة ${rule.itemName}`}
                            >
                              <Trash2 className="w-3.5 h-3.5 inline" />
                            </button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                {/* Panel 2: Ready-Made Imported Face */}
                <div className="border border-amber-200 rounded-xl overflow-hidden bg-white">
                  <div className="px-4 py-2.5 bg-amber-50 border-b border-amber-200">
                    <div className="font-bold text-amber-950">
                      2) الأوجه الجاهزة (بدون CNC-)
                    </div>
                    <div className="text-[11px] text-amber-800">
                      وجهان حسب الموديل في (91×215 أو 91×235) + خشب جام + شريط حافة
                    </div>
                  </div>

                  <form onSubmit={handleSaveImpBom} className="p-3 bg-amber-50/30 border-b border-amber-100 space-y-2.5">
                    <div className="grid grid-cols-2 gap-2">
                      <div>
                        <label className="block text-slate-600 mb-1">القياس</label>
                        <select
                          value={impBracket}
                          onChange={(e) => setImpBracket(e.target.value as BomSizeBracket)}
                          className="w-full h-8 px-2 bg-white border border-slate-200 rounded-lg"
                        >
                          <option value="small">90×215 فما دون (وجه 91×215)</option>
                          <option value="large">90×216–90×233 (وجه 91×235)</option>
                        </select>
                      </div>
                      <div>
                        <label className="block text-slate-600 mb-1">المادة</label>
                        <input
                          type="text"
                          list="bom-imp-items"
                          value={impItemName}
                          onChange={(e) => {
                            setImpItemName(e.target.value);
                            const m = items.find((i) => i.name === e.target.value.trim());
                            if (m) setImpUnit(m.unit);
                          }}
                          className="w-full h-8 px-2 bg-white border border-slate-200 rounded-lg"
                        />
                        <datalist id="bom-imp-items">
                          <option value="وجه باب جاهز 91*215" />
                          <option value="وجه باب جاهز 91*235" />
                          <option value="خشب جام" />
                          <option value="شريط الحافة" />
                        </datalist>
                      </div>
                      <div>
                        <label className="block text-slate-600 mb-1">الكمية / باب</label>
                        <input
                          type="number"
                          min={0}
                          step="0.001"
                          value={impQty}
                          onChange={(e) => setImpQty(Number(e.target.value) || 0)}
                          className="w-full h-8 px-2 font-mono-tabular bg-white border border-slate-200 rounded-lg"
                        />
                      </div>
                      <div>
                        <label className="block text-slate-600 mb-1">الوحدة</label>
                        <input
                          type="text"
                          value={impUnit}
                          onChange={(e) => setImpUnit(e.target.value)}
                          className="w-full h-8 px-2 bg-white border border-slate-200 rounded-lg"
                        />
                      </div>
                    </div>
                    <button
                      type="submit"
                      className="w-full py-1.5 font-semibold text-white bg-amber-700 rounded-lg hover:bg-amber-800 cursor-pointer"
                    >
                      إضافة / تحديث قاعدة الوجه الجاهز
                    </button>
                  </form>

                  <table className="w-full text-right border-collapse">
                    <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                      <tr>
                        <th className="py-2 px-3">القياس</th>
                        <th className="py-2 px-3">المادة</th>
                        <th className="py-2 px-2 text-center">الوحدة</th>
                        <th className="py-2 px-2 text-center">الكمية / باب</th>
                        <th className="py-2 px-2 text-center">حذف</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {importedRules.map((rule) => (
                        <tr key={rule.id}>
                          <td className="py-2 px-3 font-mono-tabular">
                            {rule.sizeBracket === 'small' ? '91×215' : '91×235'}
                          </td>
                          <td className="py-2 px-3 font-semibold">{rule.itemName}</td>
                          <td className="py-2 px-2 text-center">{rule.unit}</td>
                          <td className="py-2 px-2 text-center font-mono-tabular font-bold">{rule.qtyPerDoor}</td>
                          <td className="py-2 px-2 text-center">
                            <button
                              type="button"
                              onClick={() => onDeleteBomRule(rule.id)}
                              className="text-rose-600 hover:text-rose-800 cursor-pointer"
                              aria-label={`حذف قاعدة ${rule.itemName}`}
                            >
                              <Trash2 className="w-3.5 h-3.5 inline" />
                            </button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>

              {/* Reference: Jarjooba & Covers Veneer Tables */}
              <div className="border border-teal-200 rounded-xl p-3 bg-teal-50/40 text-slate-700 space-y-1.5">
                <div className="font-bold text-teal-950">
                  3) استهلاك القشرة للجراجيب والكفرات (تُخصم من رصيد القشرة المطابقة لخانة اللون في الطلب):
                </div>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-3 text-[11px] font-mono-tabular">
                  <div className="bg-white border border-teal-100 rounded-lg p-2">
                    <div className="font-bold text-slate-800 mb-1">أ) الجراجيب مع الأبواب (يعتمد عدد الأبواب تلقائياً):</div>
                    <div>• إدخال 210 (طول 5.5 م) = 2 م² | • إدخال 240 (6 م) = 2 م²</div>
                    <div>• إدخال 270 (6.5 م) = 2.5 م² | • إدخال 300 (8 م) = 3 م²</div>
                    <div className="text-teal-800 font-semibold mt-1">• بدون أبواب (جرجوب فقط): العدد × (الطول بالسم ÷ 100) × 0.4 م²</div>
                  </div>
                  <div className="bg-white border border-teal-100 rounded-lg p-2">
                    <div className="font-bold text-slate-800 mb-1">ب) الكفرات مع الأبواب (يعتمد عدد الأبواب تلقائياً):</div>
                    <div>• إدخال 230 (11.5 م) = 3 م² | • إدخال 250 (12.5 م) = 3.25 م²</div>
                    <div>• إدخال 300 (14.5 م) = 3.8 م² | • إدخال 315 (15.5 م) = 4 م²</div>
                    <div className="text-teal-800 font-semibold mt-1">• بدون أبواب (كفرات فقط): العدد × (الطول بالسم ÷ 100) × 0.3 م²</div>
                  </div>
                </div>
              </div>
            </div>
          )}

          {tab === 'preview' && (() => {
            const previewCap = computeApproxDoorsCapacity(
              items,
              bomRules,
              Number(calcJarLen) || 0,
              Number(calcCovLen) || 0
            );
            const accV = previewCap.accVeneerPerDoor;
            const remPos = (it: WarehouseItem) =>
              Math.max(0, roundQty((Number(it.incomingQty) || 0) - (Number(it.consumedQty) || 0)));

            const selectedVeneerItem =
              previewVeneerName !== 'all' ? veneerItems.find((v) => v.name === previewVeneerName) : undefined;
            const selectedFaceItem =
              previewFaceName !== 'all'
                ? [...faceSmallItems, ...faceLargeItems].find((f) => f.name === previewFaceName)
                : undefined;
            const otherPool = [...sharedAndMdfItems, ...edgeBandItems];
            const selectedOtherItem =
              previewOtherName !== 'all' ? otherPool.find((o) => o.name === previewOtherName) : undefined;

            const activeVeneerRem = selectedVeneerItem
              ? remPos(selectedVeneerItem)
              : veneerItems.reduce((s, v) => s + remPos(v), 0);
            const cncSmallFromVeneer = Math.floor(activeVeneerRem / previewCap.cncFullVenS);
            const cncLargeFromVeneer = Math.floor(activeVeneerRem / previewCap.cncFullVenL);

            const mdfCapS = sharedAndMdfItems
              .filter((i) => resolveItemKind(i) === 'mdf')
              .reduce((s, i) => s + (previewCap.itemDoorCaps[i.name]?.small || 0), 0);
            const mdfCapL = sharedAndMdfItems
              .filter((i) => resolveItemKind(i) === 'mdf')
              .reduce((s, i) => s + (previewCap.itemDoorCaps[i.name]?.large || 0), 0);
            const woodCapS = sharedAndMdfItems
              .filter((i) => i.name.includes('خشب جام'))
              .reduce((s, i) => s + (previewCap.itemDoorCaps[i.name]?.small || 0), 0);
            const woodCapL = sharedAndMdfItems
              .filter((i) => i.name.includes('خشب جام'))
              .reduce((s, i) => s + (previewCap.itemDoorCaps[i.name]?.large || 0), 0);
            const edgeCapS = edgeBandItems.reduce(
              (s, i) => s + (previewCap.itemDoorCaps[i.name]?.small || 0),
              0
            );
            const edgeCapL = edgeBandItems.reduce(
              (s, i) => s + (previewCap.itemDoorCaps[i.name]?.large || 0),
              0
            );

            // If user picked a specific MDF / Wood / Edge item in "بقية المواد", reflect its cap when positive
            const otherCaps = selectedOtherItem ? previewCap.itemDoorCaps[selectedOtherItem.name] : undefined;
            const cncSmallCard =
              selectedOtherItem && otherCaps?.small !== undefined && otherCaps.small > 0
                ? Math.min(cncSmallFromVeneer, otherCaps.small)
                : cncSmallFromVeneer;
            const cncLargeCard =
              selectedOtherItem && otherCaps?.large !== undefined && otherCaps.large > 0
                ? Math.min(cncLargeFromVeneer, otherCaps.large)
                : cncLargeFromVeneer;

            const cncAlertsS: string[] = [];
            if (mdfCapS === 0) cncAlertsS.push('لوح MDF: 0');
            if (woodCapS === 0) cncAlertsS.push('خشب جام: 0');
            if (edgeCapS === 0) cncAlertsS.push('شريط الحافة ناقص (0)');

            const cncAlertsL: string[] = [];
            if (mdfCapL === 0) cncAlertsL.push('لوح MDF: 0');
            if (woodCapL === 0) cncAlertsL.push('خشب جام: 0');
            if (edgeCapL === 0) cncAlertsL.push('شريط الحافة ناقص (0)');

            const evalFace = (targetFaces: WarehouseItem[], kindTarget: 'face_small' | 'face_large') => {
              const matching = targetFaces.filter((f) => resolveItemKind(f) === kindTarget);
              if (matching.length === 0) {
                return { faceDoors: 0, withVeneerDoors: 0, veneerNote: 'لا يوجد صنف مختار' };
              }
              const faceDoors = matching.reduce((s, f) => s + Math.floor(remPos(f) / 2), 0);
              if (accV <= 0) {
                return { faceDoors, withVeneerDoors: faceDoors, veneerNote: 'باب فقط بدون ملحقات' };
              }
              if (matching.length === 1) {
                const f = matching[0];
                const bn = previewCap.itemBottlenecks[f.name];
                if (bn) {
                  return {
                    faceDoors,
                    withVeneerDoors: bn.veneerOnly,
                    veneerNote: `قشرة ${bn.veneerColor} تكفي ${bn.veneerOnly} فقط`,
                  };
                }
                if (f.defaultVeneer) {
                  const vItem = veneerItems.find(
                    (v) =>
                      extractVeneerColorName(v.name).toLowerCase() ===
                      extractVeneerColorName(f.defaultVeneer || '').toLowerCase()
                  );
                  if (!vItem || remPos(vItem) <= 0) {
                    return {
                      faceDoors,
                      withVeneerDoors: 0,
                      veneerNote: `تنبيه: قشرة ${f.defaultVeneer} غير متوفرة/0 م² للملحقات`,
                    };
                  }
                  const vOnly = Math.floor(remPos(vItem) / accV);
                  return {
                    faceDoors,
                    withVeneerDoors: Math.min(faceDoors, vOnly),
                    veneerNote: `مع قشرة ${f.defaultVeneer}: يكفي ${Math.min(faceDoors, vOnly)} باب كامل`,
                  };
                }
              }
              const sumWithV = matching.reduce(
                (s, f) => s + (kindTarget === 'face_large' ? previewCap.itemDoorCaps[f.name]?.large || 0 : previewCap.itemDoorCaps[f.name]?.small || 0),
                0
              );
              return {
                faceDoors,
                withVeneerDoors: sumWithV,
                veneerNote: `حسب الأوجه وقشراتها المرتبطة: ${sumWithV} باب`,
              };
            };

            const smallFacesEval = evalFace(
              selectedFaceItem ? [selectedFaceItem] : faceSmallItems,
              'face_small'
            );
            const largeFacesEval = evalFace(
              selectedFaceItem ? [selectedFaceItem] : faceLargeItems,
              'face_large'
            );

            return (
              <div className="space-y-3.5">
                {/* Interactive Selection Bar: Jarjooba, Covers, Veneer, Ready Face, Other Material */}
                <div className="rounded-lg border border-teal-200 bg-teal-50/45 p-3 space-y-2.5">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <span className="font-bold text-teal-950 text-[12px]">
                      حاسبة ومعاينة الباب الكامل (اختر القياس ونوع القشرة أو الوجه الجاهز أو أي مادة):
                    </span>
                    <span className="text-[11px] font-mono-tabular font-semibold text-teal-900">
                      {accV > 0
                        ? `القشرة للباب الكامل: ناصي CNC ${previewCap.cncFullVenS} م² · عالي CNC ${previewCap.cncFullVenL} م² · ملحق وجه جاهز ${accV} م²`
                        : `الوضع الحالي: باب فقط (ناصي ${previewCap.cncBaseVenS} م² · عالي ${previewCap.cncBaseVenL} م²)`}
                    </span>
                  </div>

                  <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-2">
                    <div>
                      <label className="block text-[10px] font-semibold text-slate-600 mb-1">طول الجرجوب</label>
                      <select
                        value={calcJarLen}
                        onChange={(e) => setCalcJarLen(e.target.value as typeof calcJarLen)}
                        className="w-full h-8 px-2 bg-white border border-teal-300 rounded-md text-[11px] font-semibold text-slate-900"
                      >
                        <option value="0">بدون جرجوب (0 م²)</option>
                        <option value="210">210 (2 م²)</option>
                        <option value="240">240 (2 م²)</option>
                        <option value="270">270 (2.5 م²)</option>
                        <option value="300">300 (3 م²)</option>
                      </select>
                    </div>
                    <div>
                      <label className="block text-[10px] font-semibold text-slate-600 mb-1">طول الكفرات</label>
                      <select
                        value={calcCovLen}
                        onChange={(e) => setCalcCovLen(e.target.value as typeof calcCovLen)}
                        className="w-full h-8 px-2 bg-white border border-teal-300 rounded-md text-[11px] font-semibold text-slate-900"
                      >
                        <option value="0">بدون كفرات (0 م²)</option>
                        <option value="230">230 (3 م²)</option>
                        <option value="250">250 (3.25 م²)</option>
                        <option value="300">300 (3.8 م²)</option>
                        <option value="315">315 (4 م²)</option>
                      </select>
                    </div>
                    <div>
                      <label className="block text-[10px] font-semibold text-slate-600 mb-1">القشرة (لـ CNC)</label>
                      <select
                        value={previewVeneerName}
                        onChange={(e) => setPreviewVeneerName(e.target.value)}
                        className="w-full h-8 px-2 bg-white border border-sky-300 rounded-md text-[11px] font-semibold text-slate-900"
                      >
                        <option value="all">كل القشرات المتوفرة</option>
                        {veneerItems.map((v) => (
                          <option key={v.id} value={v.name}>
                            {v.name} ({getWarehouseItemStatus(v).remaining} {v.unit})
                          </option>
                        ))}
                      </select>
                    </div>
                    <div>
                      <label className="block text-[10px] font-semibold text-slate-600 mb-1">الوجه الجاهز</label>
                      <select
                        value={previewFaceName}
                        onChange={(e) => setPreviewFaceName(e.target.value)}
                        className="w-full h-8 px-2 bg-white border border-amber-300 rounded-md text-[11px] font-semibold text-slate-900"
                      >
                        <option value="all">كل الأوجه الجاهزة</option>
                        {[...faceSmallItems, ...faceLargeItems].map((f) => (
                          <option key={f.id} value={f.name}>
                            {f.name} ({getWarehouseItemStatus(f).remaining} {f.unit})
                          </option>
                        ))}
                      </select>
                    </div>
                    <div>
                      <label className="block text-[10px] font-semibold text-slate-600 mb-1">بقية المواد (MDF / خشب / شريط)</label>
                      <select
                        value={previewOtherName}
                        onChange={(e) => setPreviewOtherName(e.target.value)}
                        className="w-full h-8 px-2 bg-white border border-slate-300 rounded-md text-[11px] font-semibold text-slate-900"
                      >
                        <option value="all">تلقائي (جميع المواد المشتركة)</option>
                        {otherPool.map((o) => (
                          <option key={o.id} value={o.name}>
                            {o.name} ({getWarehouseItemStatus(o).remaining} {o.unit})
                          </option>
                        ))}
                      </select>
                    </div>
                  </div>
                </div>

                {/* Live Top 4 Result Cards for Selected Material + Accessories */}
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 border border-teal-200 rounded-lg divide-y sm:divide-y-0 sm:divide-x sm:divide-x-reverse divide-teal-100 bg-white">
                  <div className="px-3.5 py-2.5 flex items-center justify-between gap-2">
                    <div className="min-w-0">
                      <div className="text-[11px] text-slate-700 font-semibold">CNC ناصي (≤ 215)</div>
                      <div className="text-[10px] text-slate-500 truncate">
                        {selectedVeneerItem ? selectedVeneerItem.name : 'مجموع القشرات المتوفرة'} ({cncSmallFromVeneer} باب)
                      </div>
                      {cncAlertsS.length > 0 && (
                        <div className="text-[10px] text-rose-700 font-semibold">
                          تنبيه: {cncAlertsS.join(' · ')}
                        </div>
                      )}
                    </div>
                    <div className="text-lg font-bold font-mono-tabular text-amber-800 whitespace-nowrap">
                      {cncSmallCard} باب
                    </div>
                  </div>

                  <div className="px-3.5 py-2.5 flex items-center justify-between gap-2">
                    <div className="min-w-0">
                      <div className="text-[11px] text-slate-700 font-semibold">CNC عالي (216–233)</div>
                      <div className="text-[10px] text-slate-500 truncate">
                        {selectedVeneerItem ? selectedVeneerItem.name : 'مجموع القشرات المتوفرة'} ({cncLargeFromVeneer} باب)
                      </div>
                      {cncAlertsL.length > 0 && (
                        <div className="text-[10px] text-rose-700 font-semibold">
                          تنبيه: {cncAlertsL.join(' · ')}
                        </div>
                      )}
                    </div>
                    <div className="text-lg font-bold font-mono-tabular text-sky-800 whitespace-nowrap">
                      {cncLargeCard} باب
                    </div>
                  </div>

                  <div className="px-3.5 py-2.5 flex items-center justify-between gap-2">
                    <div className="min-w-0">
                      <div className="text-[11px] text-slate-700 font-semibold">وجه جاهز ناصي (91×215)</div>
                      <div className="text-[10px] text-slate-500 truncate">
                        {smallFacesEval.veneerNote}
                      </div>
                      {(woodCapS === 0 || edgeCapS === 0) && (
                        <div className="text-[10px] text-rose-700 font-semibold">
                          تنبيه: {[woodCapS === 0 ? 'خشب جام 0' : '', edgeCapS === 0 ? 'شريط الحافة 0' : ''].filter(Boolean).join(' · ')}
                        </div>
                      )}
                    </div>
                    <div className="text-lg font-bold font-mono-tabular text-teal-800 whitespace-nowrap">
                      {smallFacesEval.faceDoors} باب
                    </div>
                  </div>

                  <div className="px-3.5 py-2.5 flex items-center justify-between gap-2">
                    <div className="min-w-0">
                      <div className="text-[11px] text-slate-700 font-semibold">وجه جاهز عالي (91×235)</div>
                      <div className="text-[10px] text-slate-500 truncate">
                        {largeFacesEval.veneerNote}
                      </div>
                      {(woodCapL === 0 || edgeCapL === 0) && (
                        <div className="text-[10px] text-rose-700 font-semibold">
                          تنبيه: {[woodCapL === 0 ? 'خشب جام 0' : '', edgeCapL === 0 ? 'شريط الحافة 0' : ''].filter(Boolean).join(' · ')}
                        </div>
                      )}
                    </div>
                    <div className="text-lg font-bold font-mono-tabular text-indigo-800 whitespace-nowrap">
                      {largeFacesEval.faceDoors} باب
                    </div>
                  </div>
                </div>

                {selectedOtherItem && (
                  <div className="rounded-lg border border-slate-200 bg-slate-50 px-3.5 py-2 flex flex-wrap items-center justify-between gap-2 text-[11px]">
                    <span className="font-semibold text-slate-800">
                      المادة المختارة: {selectedOtherItem.name} · المتبقي: {getWarehouseItemStatus(selectedOtherItem).remaining} {selectedOtherItem.unit}
                    </span>
                    <span className="font-mono-tabular font-bold text-teal-800">
                      تكفي تقريباً: {formatCapDisplay(selectedOtherItem, resolveItemKind(selectedOtherItem), getWarehouseItemStatus(selectedOtherItem).remaining)}
                    </span>
                  </div>
                )}

                {/* Preview Table (Click any row to focus top cards on it) */}
                <div className="border border-slate-200 rounded-lg overflow-hidden bg-white">
                  <div className="overflow-x-auto">
                    <table className="w-full text-right border-collapse min-w-[820px] text-[11px]">
                      <thead className="bg-slate-50 border-b border-slate-200 text-slate-600 text-[11px]">
                        <tr>
                          <th className="py-2 px-3">القسم</th>
                          <th className="py-2 px-3">المادة / الموديل / اللون (اضغط للاختيار)</th>
                          <th className="py-2 px-2.5">الربط (قشرة / شريط)</th>
                          <th className="py-2 px-2 text-center">الوحدة</th>
                          <th className="py-2 px-2 text-center">المتبقي</th>
                          <th className="py-2 px-2.5 text-center">يكفي (مع الملحقات المختارة)</th>
                          <th className="py-2 px-2 text-center">الحالة</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {visibleBalanceItems.map((it) => {
                          const st = getWarehouseItemStatus(it);
                          const kind = resolveItemKind(it);
                          const sec = kindSectionLabel(kind);
                          const linkParts: string[] = [];
                          if (it.defaultVeneer) linkParts.push(`قشرة: ${it.defaultVeneer}`);
                          if (it.defaultEdgeBand) linkParts.push(`شريط: ${it.defaultEdgeBand}`);

                          const capObj = previewCap.itemDoorCaps[it.name];
                          let capStr = '—';
                          if (st.remaining <= 0) {
                            capStr = '0 باب';
                          } else if (capObj) {
                            if (kind === 'face_large') capStr = `≈ ${capObj.large ?? 0} باب`;
                            else if (kind === 'face_small') capStr = `≈ ${capObj.small ?? 0} باب`;
                            else capStr = `≤215: ${capObj.small ?? 0} | 216–233: ${capObj.large ?? 0}`;
                          }
                          const bn = previewCap.itemBottlenecks[it.name];
                          const isSelected =
                            it.name === previewVeneerName ||
                            it.name === previewFaceName ||
                            it.name === previewOtherName;

                          return (
                            <tr
                              key={it.id}
                              onClick={() => {
                                if (kind === 'veneer') setPreviewVeneerName(it.name);
                                else if (kind === 'face_large' || kind === 'face_small') setPreviewFaceName(it.name);
                                else setPreviewOtherName(it.name);
                              }}
                              className={`cursor-pointer transition-colors ${
                                isSelected
                                  ? 'bg-teal-50/80'
                                  : st.isCritical
                                  ? 'bg-rose-50/35 hover:bg-rose-50/60'
                                  : 'hover:bg-slate-50/80'
                              }`}
                            >
                              <td className={`py-2 px-3 font-semibold whitespace-nowrap ${sec.cls}`}>
                                {sec.label}
                              </td>
                              <td className="py-2 px-3 font-bold text-slate-900">{it.name}</td>
                              <td className="py-2 px-2.5 text-slate-600">
                                {linkParts.length ? linkParts.join(' · ') : '—'}
                              </td>
                              <td className="py-2 px-2 text-center text-slate-600">{it.unit}</td>
                              <td
                                className={`py-2 px-2 text-center font-mono-tabular font-bold ${
                                  st.remaining <= 0 && (it.incomingQty > 0 || it.consumedQty > 0)
                                    ? 'text-rose-700'
                                    : 'text-slate-900'
                                }`}
                              >
                                {st.remaining}
                              </td>
                              <td className="py-2 px-2.5 text-center font-mono-tabular font-bold text-teal-800 whitespace-nowrap">
                                <div>{capStr}</div>
                                {bn && (
                                  <div className="text-[10px] font-normal text-rose-700">
                                    العائق: قشرة {bn.veneerColor} ({bn.veneerOnly})
                                  </div>
                                )}
                              </td>
                              <td className="py-2 px-2 text-center font-semibold whitespace-nowrap">
                                {st.tone === 'danger' && <span className="text-rose-700">{st.label}</span>}
                                {st.tone === 'warning' && <span className="text-amber-700">{st.label}</span>}
                                {st.tone === 'muted' && <span className="text-slate-500">{st.label}</span>}
                                {st.tone === 'ok' && <span className="text-emerald-700">{st.label}</span>}
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>
            );
          })()}

          {tab === 'locks' && (() => {
            const resetLockForm = () => {
              setLockEditId('');
              setLockName('');
              setLockQty(0);
              setLockMin(0);
              setLockNotes('');
              setLockImageData('');
              setLockError(null);
            };

            const handleLockImageUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
              const file = e.target.files?.[0];
              e.target.value = '';
              if (!file) return;
              try {
                const compressed = await compressImageToDataUrl(file, 600, 60 * 1024);
                if (compressed) setLockImageData(compressed);
              } catch {
                setLockError('تعذّر قراءة الصورة المختارة.');
              }
            };

            const handleSaveLock = async (e: React.FormEvent) => {
              e.preventDefault();
              const nm = lockName.trim();
              if (!nm) {
                setLockError('يرجى إدخال اسم نوع الكيلون.');
                return;
              }
              if (!onSaveLockType) return;
              setLockError(null);
              const ok = await onSaveLockType({
                id: lockEditId || undefined,
                name: nm,
                qty: Math.max(0, Number(lockQty) || 0),
                minAlert: Math.max(0, Number(lockMin) || 0),
                imageData: lockImageData,
                notes: lockNotes.trim(),
              });
              if (ok !== false) resetLockForm();
            };

            return (
              <div className="space-y-4">
                <div className="border border-slate-200 rounded-xl p-3.5 bg-slate-50/70 space-y-2.5">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <h3 className="text-sm font-bold text-slate-900">
                        8) كتالوج أنواع الكيلونات (يدوي — بدون خصم تلقائي)
                      </h3>
                      <p className="text-[11px] text-slate-500">
                        تُستخدم هذه القائمة لاختيار نوع الكيلون وعرض صورته والعدد المتوفر داخل الطلبات. يتم تعديل العدد يدوياً فقط.
                      </p>
                    </div>
                    {lockEditId && (
                      <button
                        type="button"
                        onClick={resetLockForm}
                        className="px-3 py-1 text-xs font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-100 cursor-pointer"
                      >
                        إضافة نوع جديد
                      </button>
                    )}
                  </div>

                  <form onSubmit={(e) => void handleSaveLock(e)} className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-2.5 items-end">
                    <div className="lg:col-span-2">
                      <label className="block text-[11px] font-bold text-slate-700 mb-1">اسم نوع الكيلون</label>
                      <input
                        type="text"
                        value={lockName}
                        onChange={(e) => setLockName(e.target.value)}
                        placeholder="مثال: كيلون تركي ملكي"
                        className="w-full h-9 px-2.5 bg-white border border-slate-300 rounded-lg text-xs font-semibold"
                      />
                    </div>
                    <div>
                      <label className="block text-[11px] font-bold text-slate-700 mb-1">العدد المتوفر</label>
                      <input
                        type="number"
                        min={0}
                        step="1"
                        value={lockQty}
                        onChange={(e) => setLockQty(Math.max(0, Number(e.target.value) || 0))}
                        className="w-full h-9 px-2.5 bg-white border border-slate-300 rounded-lg text-xs font-mono-tabular font-bold"
                      />
                    </div>
                    <div>
                      <label className="block text-[11px] font-bold text-slate-700 mb-1">حد التنبيه</label>
                      <input
                        type="number"
                        min={0}
                        step="1"
                        value={lockMin}
                        onChange={(e) => setLockMin(Math.max(0, Number(e.target.value) || 0))}
                        className="w-full h-9 px-2.5 bg-white border border-slate-300 rounded-lg text-xs font-mono-tabular"
                      />
                    </div>
                    <div className="flex items-center gap-2">
                      <input
                        ref={lockImgInputRef}
                        type="file"
                        accept="image/*"
                        onChange={(e) => void handleLockImageUpload(e)}
                        className="hidden"
                      />
                      <button
                        type="button"
                        onClick={() => lockImgInputRef.current?.click()}
                        className="h-9 px-2.5 flex-1 inline-flex items-center justify-center gap-1 bg-white border border-slate-300 rounded-lg text-xs font-semibold text-slate-700 hover:bg-slate-100 cursor-pointer"
                      >
                        <Upload className="w-3.5 h-3.5" />
                        <span>{lockImageData ? 'تغيير الصورة' : 'صورة الشكل'}</span>
                      </button>
                      {lockImageData && (
                        <button
                          type="button"
                          onClick={() => setLockImageData('')}
                          title="إزالة الصورة"
                          className="h-9 w-9 inline-flex items-center justify-center rounded-lg border border-rose-200 text-rose-600 bg-white hover:bg-rose-50 cursor-pointer"
                        >
                          <X className="w-3.5 h-3.5" />
                        </button>
                      )}
                    </div>
                    <div className="sm:col-span-2 lg:col-span-4 flex items-center gap-2.5">
                      {lockImageData && (
                        <img
                          src={lockImageData}
                          alt="معاينة الكيلون"
                          className="w-10 h-10 rounded-lg object-cover border border-slate-300 bg-white shrink-0"
                        />
                      )}
                      <input
                        type="text"
                        value={lockNotes}
                        onChange={(e) => setLockNotes(e.target.value)}
                        placeholder="ملاحظات اختيارية (القياس، المنشأ، اللون...)"
                        className="flex-1 h-9 px-2.5 bg-white border border-slate-300 rounded-lg text-xs"
                      />
                    </div>
                    <div>
                      <button
                        type="submit"
                        disabled={!onSaveLockType}
                        className="w-full h-9 px-3 bg-teal-700 text-white rounded-lg text-xs font-bold hover:bg-teal-800 disabled:opacity-50 cursor-pointer"
                      >
                        {lockEditId ? 'تحديث الكيلون' : 'حفظ وإضافة'}
                      </button>
                    </div>
                  </form>

                  {lockError && (
                    <div className="text-xs font-bold text-rose-700 bg-rose-50 border border-rose-200 rounded-lg px-3 py-1.5">
                      {lockError}
                    </div>
                  )}
                </div>

                <div className="border border-slate-200 rounded-xl overflow-x-auto bg-white">
                  <table className="w-full text-right border-collapse min-w-[560px]">
                    <thead className="bg-slate-50 border-b border-slate-200 text-[11px] font-bold text-slate-600">
                      <tr>
                        <th className="py-2 px-3 w-16 text-center">الشكل</th>
                        <th className="py-2 px-3">اسم الكيلون</th>
                        <th className="py-2 px-3 text-center">العدد</th>
                        <th className="py-2 px-3 text-center">حد التنبيه</th>
                        <th className="py-2 px-3 text-center">الحالة</th>
                        <th className="py-2 px-3">ملاحظات</th>
                        <th className="py-2 px-3 text-center w-24">إجراء</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 text-xs">
                      {lockTypeItems.length === 0 ? (
                        <tr>
                          <td colSpan={7} className="py-8 text-center text-slate-400">
                            لا توجد أنواع كيلونات مضافة بعد.
                          </td>
                        </tr>
                      ) : (
                        lockTypeItems.map((lk) => {
                          const isNone = lk.name.trim() === 'بدون';
                          const isLow = !isNone && lk.minAlert > 0 && lk.qty <= lk.minAlert;
                          return (
                            <tr key={lk.id} className="hover:bg-slate-50/70">
                              <td className="py-2 px-3 text-center">
                                {lk.imageData ? (
                                  <img
                                    src={lk.imageData}
                                    alt={lk.name}
                                    className="w-10 h-10 rounded-lg object-cover border border-slate-200 mx-auto"
                                  />
                                ) : (
                                  <div className="w-10 h-10 rounded-lg bg-slate-100 border border-slate-200 flex items-center justify-center text-slate-400 mx-auto">
                                    <ImageIcon className="w-4 h-4" />
                                  </div>
                                )}
                              </td>
                              <td className="py-2 px-3 font-bold text-slate-900">{lk.name}</td>
                              <td className="py-2 px-3 text-center font-mono-tabular font-bold text-slate-900">
                                {isNone ? '—' : lk.qty}
                              </td>
                              <td className="py-2 px-3 text-center font-mono-tabular text-slate-500">
                                {isNone ? '—' : lk.minAlert}
                              </td>
                              <td className="py-2 px-3 text-center">
                                {isNone ? (
                                  <span className="text-slate-400">—</span>
                                ) : isLow ? (
                                  <span className="text-rose-700 font-bold">ناقص</span>
                                ) : (
                                  <span className="text-emerald-700 font-semibold">متوفر</span>
                                )}
                              </td>
                              <td className="py-2 px-3 text-slate-600 max-w-[200px] truncate">
                                {lk.notes || '—'}
                              </td>
                              <td className="py-2 px-3 text-center">
                                <div className="inline-flex items-center gap-1">
                                  <button
                                    type="button"
                                    onClick={() => {
                                      setLockEditId(lk.id);
                                      setLockName(lk.name);
                                      setLockQty(lk.qty);
                                      setLockMin(lk.minAlert);
                                      setLockNotes(lk.notes || '');
                                      setLockImageData(lk.imageData || '');
                                      setLockError(null);
                                    }}
                                    className="p-1.5 rounded-md text-slate-600 hover:bg-slate-200/70 hover:text-slate-900 cursor-pointer"
                                    title="تعديل"
                                  >
                                    <Pencil className="w-3.5 h-3.5" />
                                  </button>
                                  {!isNone && onDeleteLockType && (
                                    <button
                                      type="button"
                                      onClick={() => void onDeleteLockType(lk.id)}
                                      className="p-1.5 rounded-md text-slate-400 hover:bg-rose-50 hover:text-rose-600 cursor-pointer"
                                      title="حذف"
                                    >
                                      <Trash2 className="w-3.5 h-3.5" />
                                    </button>
                                  )}
                                </div>
                              </td>
                            </tr>
                          );
                        })
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            );
          })()}
        </div>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 9. Payment Installments Modal (تسليم دفعات مالية)                          */
/* -------------------------------------------------------------------------- */

interface PaymentModalProps {
  order: DoorOrder;
  onSavePayments: (orderId: string, depositInput: number, paymentLogs: PaymentLog[]) => void;
  onClose: () => void;
}

export const PaymentModal: React.FC<PaymentModalProps> = ({
  order,
  onSavePayments,
  onClose,
}) => {
  const defaultRate = order.exchangeRate > 0 ? order.exchangeRate : 1700;

  const initialLogs: PaymentLog[] = useMemo(() => {
    if (order.paymentLogs && order.paymentLogs.length > 0) {
      return order.paymentLogs;
    }
    const rawDep = Math.max(0, order.depositInput || 0);
    if (rawDep > 0) {
      const usdVal = order.currency === 'USD' ? rawDep : rawDep / defaultRate;
      return [
        {
          id: `pay-legacy-${order.id}`,
          date: order.orderDate || new Date().toISOString().slice(0, 10),
          amount: rawDep,
          currency: order.currency || 'IQD',
          exchangeRate: defaultRate,
          amountUsd: Number(usdVal.toFixed(2)),
          notes: 'عربون / دفعة مسجلة مسبقاً',
        },
      ];
    }
    return [];
  }, [order.id, order.paymentLogs, order.depositInput, order.currency, order.orderDate, defaultRate]);

  const [logs, setLogs] = useState<PaymentLog[]>(initialLogs);
  const [payCurrency, setPayCurrency] = useState<CurrencyType>(order.currency || 'IQD');
  const [payRate, setPayRate] = useState<number>(defaultRate);
  const [payAmount, setPayAmount] = useState<number>(0);
  const [payDate, setPayDate] = useState<string>(new Date().toISOString().slice(0, 10));
  const [payNotes, setPayNotes] = useState<string>('');
  const [formError, setFormError] = useState<string | null>(null);

  const baseCalc = useMemo(() => calculateOrder(order), [order]);
  const totalUsd = baseCalc.totalUsd;
  const totalPaidUsd = useMemo(
    () => logs.reduce((s, l) => s + Math.max(0, Number(l.amountUsd) || 0), 0),
    [logs]
  );
  const remainingUsd = Math.max(0, totalUsd - totalPaidUsd);

  const syncOrderDeposit = (nextLogs: PaymentLog[]) => {
    const sumUsd = nextLogs.reduce((s, l) => s + Math.max(0, Number(l.amountUsd) || 0), 0);
    const nextDepositInput =
      order.currency === 'USD'
        ? Number(sumUsd.toFixed(2))
        : Math.round(sumUsd * defaultRate);
    onSavePayments(order.id, nextDepositInput, nextLogs);
  };

  const handleAddPayment = (e: React.FormEvent) => {
    e.preventDefault();
    if (payAmount <= 0) {
      setFormError('يرجى إدخال مبلغ الدفعة أكبر من صفر.');
      return;
    }
    if (payCurrency === 'IQD' && (!Number.isFinite(payRate) || payRate <= 0)) {
      setFormError('يرجى إدخال سعر صرف صحيح أكبر من صفر عند الدفع بالدينار.');
      return;
    }
    const effectiveRate = payCurrency === 'USD' ? 1 : payRate;
    const usdEquivalent = payCurrency === 'USD' ? payAmount : payAmount / effectiveRate;
    setFormError(null);

    const nextLogs: PaymentLog[] = [
      ...logs,
      {
        id: `pay-${Date.now()}`,
        date: payDate || new Date().toISOString().slice(0, 10),
        amount: payAmount,
        currency: payCurrency,
        exchangeRate: payCurrency === 'USD' ? 1 : effectiveRate,
        amountUsd: Number(usdEquivalent.toFixed(2)),
        notes: payNotes.trim(),
      },
    ];
    setLogs(nextLogs);
    syncOrderDeposit(nextLogs);
    setPayAmount(0);
    setPayNotes('');
  };

  const handleDeletePayment = (id: string) => {
    const nextLogs = logs.filter((l) => l.id !== id);
    setLogs(nextLogs);
    syncOrderDeposit(nextLogs);
  };

  const handleFillRemaining = () => {
    setFormError(null);
    if (remainingUsd <= 0) return;
    if (payCurrency === 'USD') {
      setPayAmount(Number(remainingUsd.toFixed(2)));
    } else {
      const r = payRate > 0 ? payRate : defaultRate;
      setPayAmount(Math.round(remainingUsd * r));
    }
    if (!payNotes.trim()) {
      setPayNotes('تسديد المبلغ المتبقي');
    }
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[2px] flex items-center justify-center p-2 sm:p-4">
      <div className="bg-white border border-slate-200 rounded-xl w-full max-w-2xl max-h-[92vh] flex flex-col overflow-hidden">
        <div className="px-4 sm:px-5 py-3 border-b border-slate-200 flex items-center justify-between bg-slate-50">
          <div className="flex items-center gap-2 min-w-0">
            <Banknote className="w-5 h-5 text-emerald-700 shrink-0" />
            <h2 className="text-sm sm:text-base font-bold text-slate-900 truncate">
              تسليم دفعات مالية — طلب #{order.orderNumber} ({order.customerName})
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-2 text-slate-500 hover:text-slate-900 rounded-lg hover:bg-slate-200/60 transition-colors cursor-pointer"
            aria-label="إغلاق"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 sm:p-5 space-y-4 overflow-y-auto text-sm">
          {/* Summary Bar (USD-only) */}
          <div className="grid grid-cols-3 border border-slate-200 rounded-xl divide-x divide-x-reverse divide-slate-200 bg-slate-50">
            <div className="p-3">
              <div className="text-xs text-slate-500">المبلغ الكلي ($)</div>
              <div className="font-mono-tabular text-base font-bold text-slate-900">
                ${formatUsd(totalUsd)}
              </div>
            </div>
            <div className="p-3">
              <div className="text-xs text-slate-500">إجمالي المدفوع ($)</div>
              <div className="font-mono-tabular text-base font-bold text-emerald-700">
                ${formatUsd(totalPaidUsd)}
              </div>
            </div>
            <div className="p-3">
              <div className="text-xs text-slate-500">المتبقي ($)</div>
              <div className="font-mono-tabular text-base font-bold text-rose-700">
                ${formatUsd(remainingUsd)}
              </div>
            </div>
          </div>

          {/* Payment Entry Form */}
          <form onSubmit={handleAddPayment} className="border border-slate-200 rounded-xl p-4 space-y-3 bg-slate-50/60">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-bold text-slate-700">إضافة دفعة مالية جديدة</span>
              {remainingUsd > 0 && (
                <button
                  type="button"
                  onClick={handleFillRemaining}
                  className="text-xs font-bold text-emerald-700 hover:underline cursor-pointer"
                >
                  تسديد المتبقي بالكامل (${formatUsd(remainingUsd)})
                </button>
              )}
            </div>

            <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">المبلغ المدفوع</label>
                <input
                  type="number"
                  min={0}
                  step="any"
                  value={payAmount || ''}
                  onChange={(e) => setPayAmount(Math.max(0, Number(e.target.value) || 0))}
                  placeholder="0"
                  className="w-full h-10 px-2.5 text-sm font-bold font-mono-tabular bg-white border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">العملة</label>
                <select
                  value={payCurrency}
                  onChange={(e) => setPayCurrency(e.target.value as CurrencyType)}
                  className="w-full h-10 px-2.5 text-sm font-bold bg-white border border-slate-300 rounded-lg"
                >
                  <option value="IQD">د.ع (دينار)</option>
                  <option value="USD">$ (دولار)</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">سعر الصرف</label>
                <input
                  type="number"
                  min={1}
                  disabled={payCurrency === 'USD'}
                  value={payCurrency === 'USD' ? 1 : payRate}
                  onChange={(e) => setPayRate(Math.max(1, Number(e.target.value) || defaultRate))}
                  className="w-full h-10 px-2.5 text-sm font-bold font-mono-tabular bg-white border border-slate-300 rounded-lg disabled:bg-slate-100 disabled:text-slate-400"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">تاريخ الدفع</label>
                <input
                  type="date"
                  value={payDate}
                  onChange={(e) => setPayDate(e.target.value)}
                  className="w-full h-10 px-2 text-xs font-bold font-mono-tabular bg-white border border-slate-300 rounded-lg"
                />
              </div>
            </div>

            <div className="flex flex-col sm:flex-row gap-2.5">
              <input
                type="text"
                value={payNotes}
                onChange={(e) => setPayNotes(e.target.value)}
                placeholder="ملاحظات الدفعة (مثال: دفعة ثانية، واصل نقدي...)..."
                className="flex-1 h-10 px-3 text-sm bg-white border border-slate-300 rounded-lg"
              />
              <button
                type="submit"
                className="h-11 sm:h-10 px-5 text-sm font-bold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 transition-colors whitespace-nowrap cursor-pointer"
              >
                تسجيل الدفعة
              </button>
            </div>

            {formError && (
              <div className="text-xs font-bold text-rose-700 bg-rose-50 border border-rose-200 rounded-lg px-3 py-2">
                {formError}
              </div>
            )}
          </form>

          {/* Payment Logs Table */}
          <div className="border border-slate-200 rounded-xl overflow-x-auto">
            <table className="w-full text-right border-collapse min-w-[520px]">
              <thead className="bg-slate-50 border-b border-slate-200 text-slate-600 text-xs">
                <tr>
                  <th className="py-2 px-3">التاريخ</th>
                  <th className="py-2 px-3 text-center">المبلغ</th>
                  <th className="py-2 px-3 text-center">سعر الصرف</th>
                  <th className="py-2 px-3 text-center">المعادل ($)</th>
                  <th className="py-2 px-3">ملاحظات</th>
                  <th className="py-2 px-2"></th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-xs sm:text-sm">
                {logs.length === 0 ? (
                  <tr>
                    <td colSpan={6} className="py-6 text-center text-slate-400">
                      لا توجد دفعات مالية مسجلة لهذا الطلب بعد.
                    </td>
                  </tr>
                ) : (
                  [...logs].reverse().map((l) => (
                    <tr key={l.id}>
                      <td className="py-2 px-3 font-mono-tabular">{l.date}</td>
                      <td className="py-2 px-3 text-center font-mono-tabular font-bold text-slate-900">
                        {l.currency === 'USD' ? `$${formatUsd(l.amount)}` : `${formatIqd(l.amount)} د.ع`}
                      </td>
                      <td className="py-2 px-3 text-center font-mono-tabular text-slate-500">
                        {l.currency === 'USD' ? '—' : formatIqd(l.exchangeRate)}
                      </td>
                      <td className="py-2 px-3 text-center font-mono-tabular font-bold text-emerald-700">
                        ${formatUsd(l.amountUsd)}
                      </td>
                      <td className="py-2 px-3 text-slate-600">{l.notes || '—'}</td>
                      <td className="py-2 px-2 text-left">
                        <button
                          type="button"
                          onClick={() => handleDeletePayment(l.id)}
                          className="p-1 text-slate-400 hover:text-rose-600 cursor-pointer"
                          title="حذف الدفعة"
                        >
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>

        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex justify-end">
          <button
            type="button"
            onClick={onClose}
            className="px-5 h-9 text-sm font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-100 cursor-pointer"
          >
            إغلاق
          </button>
        </div>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 10. Al-Siraj Sale Status Modal (تأكيد ومتابعة البيع في برنامج السراج)      */
/* -------------------------------------------------------------------------- */

interface SirajSaleModalProps {
  order: DoorOrder;
  onSaveSiraj: (orderId: string, sirajSold: boolean, sirajInvoiceNo: string, sirajSoldDate: string) => void;
  onClose: () => void;
}

export const SirajSaleModal: React.FC<SirajSaleModalProps> = ({
  order,
  onSaveSiraj,
  onClose,
}) => {
  const calc = calculateOrder(order);
  const fullyDelivered = isOrderFullyDelivered(order);
  const [invoiceNo, setInvoiceNo] = useState(order.sirajInvoiceNo || '');
  const [soldDate, setSoldDate] = useState(
    order.sirajSoldDate || new Date().toISOString().slice(0, 10)
  );

  const handleConfirmSale = (e: React.FormEvent) => {
    e.preventDefault();
    onSaveSiraj(order.id, true, invoiceNo.trim(), soldDate || new Date().toISOString().slice(0, 10));
    onClose();
  };

  const handleUndoSale = () => {
    onSaveSiraj(order.id, false, '', '');
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[2px] flex items-center justify-center p-4">
      <div className="bg-white border border-slate-200 rounded-xl w-full max-w-lg flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between bg-slate-50">
          <div className="flex items-center gap-2 min-w-0">
            <Receipt className="w-5 h-5 text-indigo-700 shrink-0" />
            <h2 className="text-sm font-bold text-slate-900 truncate">
              حالة البيع في برنامج السراج — طلب #{order.orderNumber}
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-500 hover:text-slate-900 rounded-lg hover:bg-slate-200/60 transition-colors cursor-pointer"
            aria-label="إغلاق"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <form onSubmit={handleConfirmSale} className="p-5 space-y-4 text-xs sm:text-sm">
          <div className="p-3.5 rounded-xl border border-slate-200 bg-slate-50 space-y-1.5">
            <div className="flex items-center justify-between">
              <span className="text-slate-500">العميل:</span>
              <strong className="text-slate-900">{order.customerName}</strong>
            </div>
            <div className="flex items-center justify-between">
              <span className="text-slate-500">حالة الاستلام:</span>
              <strong className={fullyDelivered ? 'text-emerald-700' : 'text-amber-700'}>
                {fullyDelivered ? 'تم الاستلام بالكامل ✅' : `${order.deliveryStatus} (لم يكتمل الاستلام)`}
              </strong>
            </div>
            <div className="flex items-center justify-between font-mono-tabular">
              <span className="text-slate-500 font-sans">المبلغ الكلي / المدفوع / المتبقي:</span>
              <strong className="text-slate-900">
                ${formatUsd(calc.totalUsd)} / ${formatUsd(calc.depositUsd)} / ${formatUsd(calc.remainingUsd)}
              </strong>
            </div>
          </div>

          {order.sirajSold ? (
            <div className="p-3 rounded-xl border border-emerald-200 bg-emerald-50 text-emerald-900 font-bold flex items-center gap-2">
              <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
              <span>هذا الطلب مسجل كمباع في برنامج السراج حالياً.</span>
            </div>
          ) : fullyDelivered ? (
            <div className="p-3 rounded-xl border border-rose-200 bg-rose-50 text-rose-900 font-bold flex items-center gap-2">
              <AlertTriangle className="w-4 h-4 text-rose-700 shrink-0" />
              <span>تم استلام هذا الطلب بالكامل — يجب بيع الفاتورة في برنامج السراج.</span>
            </div>
          ) : (
            <div className="p-3 rounded-xl border border-amber-200 bg-amber-50 text-amber-900 text-xs">
              ملاحظة: التنبيه التلقائي للبيع في السراج يظهر بعد اكتمال استلام الطلب بالكامل، ويمكنك تأكيد البيع الآن يدوياً إذا أردت.
            </div>
          )}

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div>
              <label className="block text-xs font-bold text-slate-700 mb-1">
                رقم فاتورة السراج (اختياري)
              </label>
              <input
                type="text"
                value={invoiceNo}
                onChange={(e) => setInvoiceNo(e.target.value)}
                placeholder="مثال: S-2045"
                className="w-full h-10 px-3 text-sm font-mono-tabular bg-white border border-slate-300 rounded-lg"
              />
            </div>
            <div>
              <label className="block text-xs font-bold text-slate-700 mb-1">
                تاريخ البيع في السراج
              </label>
              <input
                type="date"
                value={soldDate}
                onChange={(e) => setSoldDate(e.target.value)}
                className="w-full h-10 px-2.5 text-sm font-mono-tabular bg-white border border-slate-300 rounded-lg"
              />
            </div>
          </div>

          <div className="pt-2 flex flex-wrap items-center justify-between gap-2 border-t border-slate-200">
            {order.sirajSold ? (
              <button
                type="button"
                onClick={handleUndoSale}
                className="px-3.5 h-10 text-xs font-semibold text-rose-700 bg-rose-50 border border-rose-200 rounded-lg hover:bg-rose-100 cursor-pointer"
              >
                إلغاء حالة البيع بالسراج
              </button>
            ) : (
              <span />
            )}
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={onClose}
                className="px-4 h-10 text-xs font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-100 cursor-pointer"
              >
                إلغاء
              </button>
              <button
                type="submit"
                className="px-5 h-10 text-xs font-bold text-white bg-indigo-700 rounded-lg hover:bg-indigo-800 cursor-pointer"
              >
                {order.sirajSold ? 'حفظ تعديل السراج ✅' : 'تأكيد: تم البيع في السراج ✅'}
              </button>
            </div>
          </div>
        </form>
      </div>
    </div>
  );
};
