import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowUpDown,
  SearchX,
  Plus,
  PackageCheck,
  Factory,
  Eye,
  Banknote,
  Receipt,
  Printer,
  MoreVertical,
  Phone,
  Tag,
} from 'lucide-react';
import { DoorOrder, FilterState, OrderSortOption } from '../types';
import {
  calculateOrder,
  formatUsd,
  getOrderProducedTotals,
  isOrderFullyDelivered,
  isOrderPendingSiraj,
} from '../utils/calculations';

interface OrdersTableProps {
  orders: DoorOrder[];
  allOrders?: DoorOrder[];
  selectedOrderId: string | null;
  filters: FilterState;
  onSelectOrder: (order: DoorOrder) => void;
  onOpenDetails: (order: DoorOrder) => void;
  onOpenDelivery: (order: DoorOrder) => void;
  onOpenPayments: (order: DoorOrder) => void;
  onOpenProduction: (order: DoorOrder) => void;
  onOpenSiraj: (order: DoorOrder) => void;
  onPrintCustomer?: (order: DoorOrder) => void;
  onPrintProduction?: (order: DoorOrder) => void;
  onPrintLabels?: (order: DoorOrder) => void;
  onStatusFilterChange: (status: FilterState['statusFilter']) => void;
  onSortChange: (sortBy: OrderSortOption) => void;
  onResetFilters: () => void;
  onNewOrder: () => void;
  overdueCount: number;
  upcomingCount: number;
  sirajPendingCount: number;
  finishedProdCount?: number;
  onOpenAlerts: () => void;
  canDelivery?: boolean;
  canPayments?: boolean;
  canFinance?: boolean;
  canProduction?: boolean;
  canSiraj?: boolean;
  canNewOrder?: boolean;
  canAlerts?: boolean;
  canPrintClient?: boolean;
  canPrintProd?: boolean;
}

function compareOrderNumberDesc(a: DoorOrder, b: DoorOrder): number {
  const na = Number(a.orderNumber);
  const nb = Number(b.orderNumber);
  if (!Number.isNaN(na) && !Number.isNaN(nb) && na !== nb) {
    return nb - na;
  }
  const strCmp = b.orderNumber.localeCompare(a.orderNumber);
  if (strCmp !== 0) return strCmp;
  return (b.orderDate || '').localeCompare(a.orderDate || '');
}

export const OrdersTable: React.FC<OrdersTableProps> = ({
  orders,
  allOrders,
  selectedOrderId,
  filters,
  onSelectOrder,
  onOpenDetails,
  onOpenDelivery,
  onOpenPayments,
  onOpenProduction,
  onOpenSiraj,
  onPrintCustomer,
  onPrintProduction,
  onPrintLabels,
  onStatusFilterChange,
  onSortChange,
  onResetFilters,
  onNewOrder,
  overdueCount,
  upcomingCount,
  sirajPendingCount,
  finishedProdCount,
  onOpenAlerts,
  canDelivery = true,
  canPayments = true,
  canFinance = true,
  canProduction = true,
  canSiraj = true,
  canNewOrder = true,
  canAlerts = true,
  canPrintClient = true,
  canPrintProd = true,
}) => {
  const sortBy: OrderSortOption = filters.sortBy || 'newest';
  const [contextMenu, setContextMenu] = useState<{
    x: number;
    y: number;
    order: DoorOrder;
  } | null>(null);

  useEffect(() => {
    if (!contextMenu) return;
    const close = () => setContextMenu(null);
    window.addEventListener('click', close);
    window.addEventListener('scroll', close, true);
    return () => {
      window.removeEventListener('click', close);
      window.removeEventListener('scroll', close, true);
    };
  }, [contextMenu]);

  const sortedOrders = useMemo(() => {
    const copy = [...orders];
    copy.sort((a, b) => {
      switch (sortBy) {
        case 'oldest':
          return -compareOrderNumberDesc(a, b);
        case 'order_date_desc': {
          const cmp = (b.orderDate || '').localeCompare(a.orderDate || '');
          return cmp !== 0 ? cmp : compareOrderNumberDesc(a, b);
        }
        case 'updated_desc': {
          const cmp = (b.updatedAt || b.orderDate || '').localeCompare(
            a.updatedAt || a.orderDate || ''
          );
          return cmp !== 0 ? cmp : compareOrderNumberDesc(a, b);
        }
        case 'delivery_date_asc': {
          const cmp = (a.deliveryDate || '9999-99-99').localeCompare(
            b.deliveryDate || '9999-99-99'
          );
          return cmp !== 0 ? cmp : compareOrderNumberDesc(a, b);
        }
        case 'newest':
        default:
          return compareOrderNumberDesc(a, b);
      }
    });
    return copy;
  }, [orders, sortBy]);

  const computedFinishedCount = useMemo(() => {
    if (typeof finishedProdCount === 'number') return finishedProdCount;
    return orders.filter((o) => {
      const p = getOrderProducedTotals(o);
      return p.doors > 0 || p.jarjooba > 0 || p.covers > 0;
    }).length;
  }, [finishedProdCount, orders]);

  const footerSummary = useMemo(() => {
    let prodDoors = 0;
    let prodJar = 0;
    let prodCov = 0;
    let remUsd = 0;
    for (const o of sortedOrders) {
      const p = getOrderProducedTotals(o);
      prodDoors += p.doors;
      prodJar += p.jarjooba;
      prodCov += p.covers;
      if (canFinance) remUsd += calculateOrder(o).remainingUsd;
    }
    return { prodDoors, prodJar, prodCov, remUsd };
  }, [sortedOrders, canFinance]);

  const statusCounts = useMemo(() => {
    const src = allOrders || orders;
    const c = {
      all: src.length,
      not_started: 0,
      in_progress: 0,
      finished_prod: 0,
      partial_deliv: 0,
      completed: 0,
      overdue: 0,
      upcoming: 0,
      siraj_pending: 0,
    };
    for (const o of src) {
      const p = getOrderProducedTotals(o);
      const hasP = p.doors > 0 || p.jarjooba > 0 || p.covers > 0;
      const hasReq = (o.doorsCount || 0) + (o.jarjoobaCount || 0) + (o.coversCount || 0) > 0;
      const allP =
        hasReq &&
        p.doors >= (o.doorsCount || 0) &&
        p.jarjooba >= (o.jarjoobaCount || 0) &&
        p.covers >= (o.coversCount || 0);
      const fDel = isOrderFullyDelivered(o);
      const hasD = (o.deliveredDoors || 0) + (o.deliveredJarjooba || 0) + (o.deliveredCovers || 0) > 0;
      if (!hasP && !fDel) c.not_started += 1;
      if (hasP && !allP && !fDel) c.in_progress += 1;
      if (allP && !fDel) c.finished_prod += 1;
      if (hasD && !fDel) c.partial_deliv += 1;
      if (fDel) {
        c.completed += 1;
        if (isOrderPendingSiraj(o)) c.siraj_pending += 1;
      } else {
        const calc = calculateOrder(o);
        if (calc.alertState === 'overdue') c.overdue += 1;
        else if (calc.alertState === 'upcoming') c.upcoming += 1;
      }
    }
    return c;
  }, [allOrders, orders]);

  const statusOptions: { id: FilterState['statusFilter']; label: string }[] = [
    { id: 'all', label: `الكل (${statusCounts.all})` },
    { id: 'not_started', label: `جديد / لم يبدأ (${statusCounts.not_started})` },
    { id: 'in_progress', label: `قيد التصنيع (${statusCounts.in_progress})` },
    { id: 'finished_prod', label: `الإنتاج التام — مخزن مؤقت (${statusCounts.finished_prod})` },
    { id: 'partial_deliv', label: `تسليم جزئي (${statusCounts.partial_deliv})` },
    { id: 'completed', label: `مستلم بالكامل (${statusCounts.completed})` },
    { id: 'overdue', label: `متأخرة (${statusCounts.overdue})` },
    { id: 'upcoming', label: `قريبة التسليم (${statusCounts.upcoming})` },
    { id: 'siraj_pending', label: `بانتظار السراج (${statusCounts.siraj_pending})` },
  ];

  const openActionMenuAt = (x: number, y: number, item: DoorOrder) => {
    onSelectOrder(item);
    setContextMenu({
      x: Math.max(12, Math.min(x, window.innerWidth - 252)),
      y: Math.max(12, Math.min(y, window.innerHeight - 280)),
      order: item,
    });
  };

  const handleContextMenu = (e: React.MouseEvent, item: DoorOrder) => {
    e.preventDefault();
    openActionMenuAt(e.clientX, e.clientY, item);
  };

  return (
    <section
      aria-label="جدول الطلبات"
      className="bg-white border border-slate-200 rounded-xl flex flex-col overflow-hidden relative"
    >
      {/* Compact Status Dropdown + Icon Sort Header Bar */}
      <div className="px-3 sm:px-3.5 py-2.5 border-b border-slate-200 bg-slate-50/70">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-1.5 flex-1 min-w-[200px]">
            <select
              aria-label="الحالة"
              value={filters.statusFilter}
              onChange={(e) =>
                onStatusFilterChange(e.target.value as FilterState['statusFilter'])
              }
              className="h-9 sm:h-8 px-2.5 text-xs font-bold bg-white border border-teal-200 rounded-lg text-teal-900 focus:outline-none focus:border-teal-600 cursor-pointer max-w-[235px]"
            >
              {statusOptions.map((opt) => (
                <option key={opt.id} value={opt.id}>
                  الحالة: {opt.label}
                </option>
              ))}
            </select>

            <div className="inline-flex items-center gap-1 h-9 sm:h-8 px-2 bg-white border border-slate-200 rounded-lg text-slate-700" title="ترتيب الطلبات">
              <ArrowUpDown className="w-3.5 h-3.5 text-slate-500 shrink-0" />
              <select
                id="orders-sort-select"
                aria-label="ترتيب الطلبات"
                value={sortBy}
                onChange={(e) => onSortChange(e.target.value as OrderSortOption)}
                className="h-full text-xs font-semibold bg-transparent text-slate-800 focus:outline-none cursor-pointer max-w-[140px]"
              >
                <option value="newest">الأحدث ↓</option>
                <option value="oldest">الأقدم ↑</option>
                <option value="order_date_desc">تاريخ الطلب</option>
                <option value="updated_desc">آخر تعديل</option>
                <option value="delivery_date_asc">أقرب تسليم</option>
              </select>
            </div>
          </div>

          {canAlerts ? (
            <button
              type="button"
              onClick={onOpenAlerts}
              className={`inline-flex items-center gap-1.5 px-2.5 h-9 sm:h-8 rounded-lg border text-[11px] font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                overdueCount > 0 || sirajPendingCount > 0
                  ? 'bg-rose-50 border-rose-200 text-rose-800 hover:bg-rose-100'
                  : 'bg-emerald-50 border-emerald-200 text-emerald-800 hover:bg-emerald-100'
              }`}
            >
              <AlertTriangle className="w-3 h-3 shrink-0" />
              <span className="font-mono-tabular">
                {overdueCount} متأخر · {upcomingCount} قريب
                {sirajPendingCount > 0 ? ` · ${sirajPendingCount} للسراج` : ''}
              </span>
            </button>
          ) : (
            <div className="inline-flex items-center gap-1.5 px-2 py-1 text-[11px] font-semibold text-slate-600 whitespace-nowrap shrink-0">
              <span className="font-mono-tabular">
                {overdueCount} متأخر · {upcomingCount} قريب
              </span>
            </div>
          )}
        </div>
      </div>

      {/* Content: Touch Cards on Mobile (< md) + Compact Table on Desktop (>= md) */}
      <div className="overflow-auto lg:max-h-[calc(100vh-240px)] flex-1">
        {sortedOrders.length === 0 ? (
          <div className="flex flex-col items-center justify-center py-14 px-4 text-center">
            <div className="w-11 h-11 rounded-xl bg-slate-100 text-slate-400 flex items-center justify-center mb-3">
              <SearchX className="w-5 h-5" />
            </div>
            <h3 className="text-sm font-bold text-slate-900 mb-1">لا توجد طلبات مطابقة</h3>
            <p className="text-xs text-slate-500 max-w-xs mb-4">
              جرّب تغيير شروط البحث أو مسح الفلاتر الحالية.
            </p>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={onResetFilters}
                className="min-h-11 px-4 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 transition-colors cursor-pointer"
              >
                عرض الكل
              </button>
              {canNewOrder && (
                <button
                  type="button"
                  onClick={onNewOrder}
                  className="min-h-11 inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-teal-700 rounded-lg hover:bg-teal-800 transition-colors cursor-pointer"
                >
                  <Plus className="w-3.5 h-3.5" />
                  <span>إضافة طلب</span>
                </button>
              )}
            </div>
          </div>
        ) : (
          <>
            {/* Mobile Touch Cards (< md) */}
            <div className="md:hidden divide-y divide-slate-200">
              {sortedOrders.map((item) => {
                const calc = calculateOrder(item);
                const prodTotals = getOrderProducedTotals(item);
                const fullyDelivered = isOrderFullyDelivered(item);
                const pendingSiraj = isOrderPendingSiraj(item);
                const isSelected = item.id === selectedOrderId;

                let cardAccent = 'bg-white border-r-4 border-r-slate-200';
                if (isSelected) {
                  cardAccent = 'bg-teal-50/60 border-r-4 border-r-teal-700';
                } else if (calc.alertState === 'overdue') {
                  cardAccent = 'bg-rose-50/35 border-r-4 border-r-rose-500';
                } else if (pendingSiraj) {
                  cardAccent = 'bg-indigo-50/35 border-r-4 border-r-indigo-600';
                } else if (calc.alertState === 'completed') {
                  cardAccent = 'bg-emerald-50/30 border-r-4 border-r-emerald-600';
                }

                const progressItems = [
                  {
                    label: 'أبواب',
                    req: item.doorsCount || 0,
                    prod: prodTotals.doors,
                    deliv: item.deliveredDoors || 0,
                  },
                  {
                    label: 'جراجيب',
                    req: item.jarjoobaCount || 0,
                    prod: prodTotals.jarjooba,
                    deliv: item.deliveredJarjooba || 0,
                  },
                  {
                    label: 'كفرات',
                    req: item.coversCount || 0,
                    prod: prodTotals.covers,
                    deliv: item.deliveredCovers || 0,
                  },
                ];

                return (
                  <div
                    key={item.id}
                    onClick={() => {
                      onSelectOrder(item);
                      onOpenDetails(item);
                    }}
                    className={`${cardAccent} p-3.5 space-y-2.5 active:bg-slate-100/70 transition-colors cursor-pointer`}
                  >
                    {/* Header Row: # + Name + Status */}
                    <div className="flex items-start justify-between gap-2.5">
                      <div className="min-w-0 flex-1 space-y-0.5">
                        <div className="flex items-center gap-2">
                          <span className="font-mono-tabular text-sm font-extrabold text-teal-800 shrink-0">
                            #{item.orderNumber}
                          </span>
                          <span className="text-sm font-bold text-slate-900 truncate">
                            {item.customerName}
                          </span>
                        </div>
                        <div className="text-xs text-slate-600 truncate">
                          {item.size || '—'} · {item.model || '—'} · {item.color || '—'}
                        </div>
                        {(item.phone || item.governorate) && (
                          <div className="flex items-center gap-2 text-[11px] text-slate-500 font-mono-tabular truncate">
                            {item.phone && (
                              <span className="inline-flex items-center gap-1">
                                <Phone className="w-3 h-3 text-slate-400" />
                                <span>{item.phone}</span>
                              </span>
                            )}
                            {item.governorate && <span className="font-sans">· {item.governorate}</span>}
                          </div>
                        )}
                      </div>
                      <div className="text-left shrink-0 space-y-0.5">
                        <div
                          className={`text-[11px] font-bold ${
                            fullyDelivered
                              ? 'text-emerald-700'
                              : item.deliveryStatus === 'مستلم جزئياً'
                              ? 'text-amber-700'
                              : calc.alertState === 'overdue'
                              ? 'text-rose-700'
                              : 'text-slate-700'
                          }`}
                        >
                          {item.deliveryStatus}
                        </div>
                        {item.deliveryDate && (
                          <div className="font-mono-tabular text-[11px] text-slate-500">
                            تسليم: {item.deliveryDate}
                          </div>
                        )}
                      </div>
                    </div>

                    {/* 3-Column Production & Delivery Progress Grid */}
                    <div className="grid grid-cols-3 gap-2">
                      {progressItems.map((metric) => {
                        const prodPct =
                          metric.req > 0 ? Math.min(100, Math.round((metric.prod / metric.req) * 100)) : 0;
                        const delivPct =
                          metric.req > 0 ? Math.min(100, Math.round((metric.deliv / metric.req) * 100)) : 0;
                        return (
                          <div
                            key={metric.label}
                            className="bg-slate-50 border border-slate-200/80 rounded-lg px-2 py-1.5 space-y-1"
                          >
                            <div className="flex items-center justify-between text-[11px]">
                              <span className="font-bold text-slate-700">{metric.label}</span>
                              <span className="font-mono-tabular font-extrabold text-slate-900">
                                {metric.req}
                              </span>
                            </div>
                            <div className="h-1.5 w-full bg-slate-200 rounded-sm overflow-hidden relative">
                              <div
                                className="absolute inset-y-0 right-0 bg-amber-400 transition-all"
                                style={{ width: `${prodPct}%` }}
                              />
                              <div
                                className="absolute inset-y-0 right-0 bg-emerald-600 transition-all"
                                style={{ width: `${delivPct}%` }}
                              />
                            </div>
                            <div className="flex items-center justify-between font-mono-tabular text-[10px]">
                              <span className="text-amber-800 font-semibold">إ:{metric.prod}</span>
                              <span className="text-emerald-700 font-semibold">س:{metric.deliv}</span>
                            </div>
                          </div>
                        );
                      })}
                    </div>

                    {(item.sirajSold || pendingSiraj) && (
                      <div
                        className={`text-[11px] font-bold ${
                          item.sirajSold ? 'text-emerald-700' : 'text-rose-700'
                        }`}
                      >
                        {item.sirajSold
                          ? `✅ مباع بالسراج${item.sirajInvoiceNo ? ` (#${item.sirajInvoiceNo})` : ''}`
                          : '⚠️ مستلم بالكامل — بانتظار البيع بالسراج'}
                      </div>
                    )}

                    {/* Touch Action Grid (>=44px touch height, strictly permission-filtered) */}
                    <div
                      onClick={(e) => e.stopPropagation()}
                      className="grid grid-cols-3 gap-1.5 pt-0.5"
                    >
                      {canProduction && (
                        <button
                          type="button"
                          onClick={() => onOpenProduction(item)}
                          className="min-h-11 px-2 inline-flex items-center justify-center gap-1 rounded-lg text-xs font-bold bg-amber-50 text-amber-900 border border-amber-300 active:bg-amber-100 cursor-pointer"
                        >
                          <Factory className="w-3.5 h-3.5 text-amber-700 shrink-0" />
                          <span>إنتاج</span>
                        </button>
                      )}
                      {canDelivery && (
                        <button
                          type="button"
                          onClick={() => onOpenDelivery(item)}
                          className="min-h-11 px-2 inline-flex items-center justify-center gap-1 rounded-lg text-xs font-bold bg-teal-700 text-white active:bg-teal-800 cursor-pointer"
                        >
                          <PackageCheck className="w-3.5 h-3.5 shrink-0" />
                          <span>تسليم</span>
                        </button>
                      )}
                      {(canPrintProd || (canPrintClient && canFinance)) && (
                        <button
                          type="button"
                          onClick={() => {
                            if (canPrintClient && canFinance && onPrintCustomer) {
                              onPrintCustomer(item);
                            } else if (canPrintProd && onPrintProduction) {
                              onPrintProduction(item);
                            } else {
                              onOpenDetails(item);
                            }
                          }}
                          className="min-h-11 px-2 inline-flex items-center justify-center gap-1 rounded-lg text-xs font-bold bg-white text-slate-800 border border-slate-300 active:bg-slate-100 cursor-pointer"
                        >
                          <Printer className="w-3.5 h-3.5 text-teal-700 shrink-0" />
                          <span>PDF / طباعة</span>
                        </button>
                      )}
                      {canSiraj && (pendingSiraj || item.sirajSold) && (
                        <button
                          type="button"
                          onClick={() => onOpenSiraj(item)}
                          className={`min-h-11 px-2 inline-flex items-center justify-center gap-1 rounded-lg text-xs font-bold border cursor-pointer ${
                            item.sirajSold
                              ? 'bg-emerald-50 text-emerald-800 border-emerald-200'
                              : 'bg-indigo-700 text-white border-indigo-700'
                          }`}
                        >
                          <Receipt className="w-3.5 h-3.5 shrink-0" />
                          <span>{item.sirajSold ? 'السراج' : 'بيع السراج'}</span>
                        </button>
                      )}
                      {canPayments && canFinance && (
                        <button
                          type="button"
                          onClick={() => onOpenPayments(item)}
                          className="min-h-11 px-2 inline-flex items-center justify-center gap-1 rounded-lg text-xs font-bold bg-emerald-50 text-emerald-800 border border-emerald-200 active:bg-emerald-100 cursor-pointer"
                        >
                          <Banknote className="w-3.5 h-3.5 shrink-0" />
                          <span>دفعات</span>
                        </button>
                      )}
                      {canProduction && onPrintLabels && (
                        <button
                          type="button"
                          onClick={() => {
                            onSelectOrder(item);
                            onPrintLabels(item);
                          }}
                          className="min-h-11 px-2 inline-flex items-center justify-center gap-1 rounded-lg text-xs font-bold bg-white text-slate-800 border border-slate-300 active:bg-slate-100 cursor-pointer"
                        >
                          <Tag className="w-3.5 h-3.5 text-teal-700 shrink-0" />
                          <span>ليبل</span>
                        </button>
                      )}
                      <button
                        type="button"
                        onClick={() => {
                          onSelectOrder(item);
                          onOpenDetails(item);
                        }}
                        className="min-h-11 px-2 inline-flex items-center justify-center gap-1 rounded-lg text-xs font-semibold bg-slate-100 text-slate-800 border border-slate-200 active:bg-slate-200 cursor-pointer"
                      >
                        <Eye className="w-3.5 h-3.5 shrink-0" />
                        <span>التفاصيل</span>
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>

            {/* Desktop & Tablet Table (>= md) */}
            <table className="hidden md:table w-full text-right border-collapse">
              <thead className="sticky top-0 z-10 bg-slate-50 border-b border-slate-200 text-[11px] font-bold text-slate-700 shadow-[0_1px_0_0_rgba(226,232,240,1)]">
                <tr>
                  <th rowSpan={2} className="py-2 px-1.5 sm:px-2 text-center whitespace-nowrap bg-slate-50 border-b border-slate-200">
                    <button
                      type="button"
                      onClick={() => onSortChange(sortBy === 'newest' ? 'oldest' : 'newest')}
                      className="inline-flex items-center gap-0.5 hover:text-slate-900 cursor-pointer"
                    >
                      <span>الطلب</span>
                      <ArrowUpDown className="w-3 h-3 text-slate-400" />
                    </button>
                  </th>
                  <th rowSpan={2} className="py-2 px-1.5 sm:px-2 whitespace-nowrap bg-slate-50 border-b border-slate-200">
                    اسم العميل
                  </th>
                  <th
                    colSpan={3}
                    className="py-1 px-1 text-center whitespace-nowrap bg-blue-50 text-blue-800 border-b border-blue-200 border-r-2 border-r-blue-300"
                  >
                    الطلب
                  </th>
                  <th
                    colSpan={3}
                    className="py-1 px-1 text-center whitespace-nowrap bg-amber-50 text-amber-800 border-b border-amber-200 border-r-2 border-r-amber-300"
                  >
                    التصنيع
                  </th>
                  <th
                    colSpan={3}
                    className="py-1 px-1 text-center whitespace-nowrap bg-emerald-50 text-emerald-800 border-b border-emerald-200 border-r-2 border-r-emerald-300"
                  >
                    التسليم
                  </th>
                  <th rowSpan={2} className="py-2 px-1 text-center whitespace-nowrap w-9 bg-slate-50 border-b border-slate-200 border-r border-slate-200">
                    إجراء
                  </th>
                </tr>
                <tr className="text-[10px]">
                  <th className="py-1 px-1 text-center whitespace-nowrap bg-blue-50/70 text-blue-800 border-r-2 border-r-blue-300">أبواب</th>
                  <th className="py-1 px-1 text-center whitespace-nowrap bg-blue-50/70 text-blue-800">جراجيب</th>
                  <th className="py-1 px-1 text-center whitespace-nowrap bg-blue-50/70 text-blue-800">كفرات</th>
                  <th className="py-1 px-1 text-center whitespace-nowrap bg-amber-50/70 text-amber-800 border-r-2 border-r-amber-300">أبواب</th>
                  <th className="py-1 px-1 text-center whitespace-nowrap bg-amber-50/70 text-amber-800">جراجيب</th>
                  <th className="py-1 px-1 text-center whitespace-nowrap bg-amber-50/70 text-amber-800">كفرات</th>
                  <th className="py-1 px-1 text-center whitespace-nowrap bg-emerald-50/70 text-emerald-800 border-r-2 border-r-emerald-300">أبواب</th>
                  <th className="py-1 px-1 text-center whitespace-nowrap bg-emerald-50/70 text-emerald-800">جراجيب</th>
                  <th className="py-1 px-1 text-center whitespace-nowrap bg-emerald-50/70 text-emerald-800">كفرات</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-xs">
                {sortedOrders.map((item) => {
                  const calc = calculateOrder(item);
                  const prodTotals = getOrderProducedTotals(item);
                  const isSelected = item.id === selectedOrderId;
                  const pendingSiraj = isOrderPendingSiraj(item);
                  const isNormalRow = !isSelected && calc.alertState !== 'overdue' && !pendingSiraj && calc.alertState !== 'completed';
                  const isFinishedView = filters.statusFilter === 'finished_prod';

                  let rowBg = 'bg-white hover:bg-slate-50 border-r-4 border-r-amber-500';
                  if (isSelected) {
                    rowBg = 'bg-teal-50/85 hover:bg-teal-50 border-r-4 border-r-teal-700';
                  } else if (calc.alertState === 'overdue') {
                    rowBg = 'bg-rose-50/45 hover:bg-rose-50/80 border-r-4 border-r-rose-600';
                  } else if (pendingSiraj) {
                    rowBg = 'bg-amber-50/45 hover:bg-amber-50/80 border-r-4 border-r-amber-600';
                  } else if (calc.alertState === 'completed') {
                    rowBg = 'bg-emerald-50/45 hover:bg-emerald-50/80 border-r-4 border-r-emerald-600';
                  }

                  const fmtNum = (n: number) => (n > 0 ? String(n) : '—');
                  const reqBg = isNormalRow ? 'bg-blue-50/35' : '';
                  const prodBg = isNormalRow ? 'bg-amber-50/35' : '';
                  const delivBg = isNormalRow ? 'bg-emerald-50/35' : '';

                  return (
                    <tr
                      key={item.id}
                      onClick={() => onSelectOrder(item)}
                      onDoubleClick={() => onOpenDetails(item)}
                      onContextMenu={(e) => handleContextMenu(e, item)}
                      className={`${rowBg} transition-colors cursor-pointer select-none`}
                    >
                      <td className="py-2 px-1.5 sm:px-2 text-center font-mono-tabular font-bold text-slate-900 whitespace-nowrap">
                        {item.orderNumber}
                      </td>
                      <td className="py-2 px-1.5 sm:px-2 font-semibold text-slate-900 max-w-[130px] sm:max-w-[165px]">
                        <div className="truncate">{item.customerName}</div>
                        <div className="text-[10px] text-slate-500 truncate">
                          {item.deliveryStatus}
                          {item.deliveryDate ? ` · ${item.deliveryDate}` : ''}
                        </div>
                        {item.sirajSold ? (
                          <div className="text-[10px] font-semibold text-emerald-700 truncate">
                            ✅ مباع بالسراج{item.sirajInvoiceNo ? ` (#${item.sirajInvoiceNo})` : ''}
                          </div>
                        ) : pendingSiraj ? (
                          <div className="text-[10px] font-semibold text-rose-700 truncate">
                            ⚠️ يجب البيع بالسراج
                          </div>
                        ) : null}
                      </td>
                      <td className={`py-2 px-1 text-center font-mono-tabular font-bold ${item.doorsCount > 0 ? 'text-blue-900' : 'text-slate-300'} border-r-2 border-r-blue-200 ${reqBg}`}>
                        {fmtNum(item.doorsCount)}
                      </td>
                      <td className={`py-2 px-1 text-center font-mono-tabular font-bold ${item.jarjoobaCount > 0 ? 'text-blue-900' : 'text-slate-300'} ${reqBg}`}>
                        {fmtNum(item.jarjoobaCount)}
                      </td>
                      <td className={`py-2 px-1 text-center font-mono-tabular font-bold ${item.coversCount > 0 ? 'text-blue-900' : 'text-slate-300'} ${reqBg}`}>
                        {fmtNum(item.coversCount)}
                      </td>
                      <td className={`py-2 px-1 text-center font-mono-tabular font-bold ${prodTotals.doors > 0 ? (isFinishedView ? 'text-emerald-700 font-extrabold' : 'text-amber-800') : 'text-slate-300'} border-r-2 border-r-amber-200 ${prodBg}`}>
                        {fmtNum(prodTotals.doors)}
                      </td>
                      <td className={`py-2 px-1 text-center font-mono-tabular font-bold ${prodTotals.jarjooba > 0 ? (isFinishedView ? 'text-emerald-700 font-extrabold' : 'text-amber-800') : 'text-slate-300'} ${prodBg}`}>
                        {fmtNum(prodTotals.jarjooba)}
                      </td>
                      <td className={`py-2 px-1 text-center font-mono-tabular font-bold ${prodTotals.covers > 0 ? (isFinishedView ? 'text-emerald-700 font-extrabold' : 'text-amber-800') : 'text-slate-300'} ${prodBg}`}>
                        {fmtNum(prodTotals.covers)}
                      </td>
                      <td className={`py-2 px-1 text-center font-mono-tabular font-bold ${item.deliveredDoors > 0 ? 'text-emerald-800' : 'text-slate-300'} border-r-2 border-r-emerald-200 ${delivBg}`}>
                        {fmtNum(item.deliveredDoors)}
                      </td>
                      <td className={`py-2 px-1 text-center font-mono-tabular font-bold ${item.deliveredJarjooba > 0 ? 'text-emerald-800' : 'text-slate-300'} ${delivBg}`}>
                        {fmtNum(item.deliveredJarjooba)}
                      </td>
                      <td className={`py-2 px-1 text-center font-mono-tabular font-bold ${item.deliveredCovers > 0 ? 'text-emerald-800' : 'text-slate-300'} ${delivBg}`}>
                        {fmtNum(item.deliveredCovers)}
                      </td>
                      <td
                        className="py-1 px-0.5 text-center border-r border-slate-200"
                        onClick={(e) => {
                          e.stopPropagation();
                          const rect = e.currentTarget.getBoundingClientRect();
                          openActionMenuAt(rect.left, rect.bottom + 4, item);
                        }}
                      >
                        <button
                          type="button"
                          aria-label={`خيارات الطلب ${item.orderNumber}`}
                          className="w-8 h-8 inline-flex items-center justify-center rounded-lg text-slate-600 hover:bg-slate-200/70 cursor-pointer"
                        >
                          <MoreVertical className="w-4 h-4" />
                        </button>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </>
        )}
      </div>

      {/* Footer Hint & Live Production/USD Totals */}
      <div className="px-3.5 py-2 border-t border-slate-200 bg-slate-50/60 flex flex-wrap items-center justify-between text-[11px] text-slate-600 gap-2">
        <span className="shrink-0 font-mono-tabular">
          المعروض: <strong className="text-slate-900">{sortedOrders.length}</strong>
          {' · '}
          المصنّع: <strong className="text-emerald-700">{footerSummary.prodDoors} باب</strong>
          {' / '}
          <strong className="text-emerald-700">{footerSummary.prodJar} ج</strong>
          {' / '}
          <strong className="text-emerald-700">{footerSummary.prodCov} ك</strong>
        </span>
        {canFinance && (
          <span className="font-mono-tabular font-bold text-rose-700 shrink-0">
            المتبقي الكلي: ${formatUsd(footerSummary.remUsd)}
          </span>
        )}
        <span className="hidden xl:inline truncate text-slate-400">الأزرق: الطلب · الكهرماني: التصنيع · الأخضر: التسليم</span>
      </div>

      {/* Right-Click Context Menu */}
      {contextMenu && (
        <div
          style={{ top: contextMenu.y, left: contextMenu.x }}
          onClick={(e) => e.stopPropagation()}
          className="fixed z-50 w-60 bg-white border border-slate-200 rounded-xl shadow-xl py-1.5 text-xs"
        >
          <div className="px-3 py-1.5 text-[11px] font-bold text-slate-500 border-b border-slate-100 truncate">
            طلب #{contextMenu.order.orderNumber} · {contextMenu.order.customerName}
          </div>
          {canDelivery && (
            <button
              type="button"
              onClick={() => {
                const target = contextMenu.order;
                setContextMenu(null);
                onOpenDelivery(target);
              }}
              className="w-full px-3 py-2 text-right flex items-center gap-2 text-slate-800 hover:bg-teal-50 hover:text-teal-800 transition-colors cursor-pointer"
            >
              <PackageCheck className="w-4 h-4 text-teal-700" />
              <span className="font-semibold">قائمة الاستلام</span>
            </button>
          )}
          {canPayments && canFinance && (
            <button
              type="button"
              onClick={() => {
                const target = contextMenu.order;
                setContextMenu(null);
                onOpenPayments(target);
              }}
              className="w-full px-3 py-2 text-right flex items-center gap-2 text-slate-800 hover:bg-emerald-50 hover:text-emerald-800 transition-colors cursor-pointer"
            >
              <Banknote className="w-4 h-4 text-emerald-700" />
              <span className="font-semibold">تسليم دفعات (سجل الدفعات)</span>
            </button>
          )}
          {canProduction && (
            <button
              type="button"
              onClick={() => {
                const target = contextMenu.order;
                setContextMenu(null);
                onOpenProduction(target);
              }}
              className="w-full px-3 py-2 text-right flex items-center gap-2 text-slate-800 hover:bg-amber-50 hover:text-amber-800 transition-colors cursor-pointer"
            >
              <Factory className="w-4 h-4 text-amber-700" />
              <span className="font-semibold">كمية الإنتاج من هذا الطلب</span>
            </button>
          )}
          {canSiraj && (
            <button
              type="button"
              onClick={() => {
                const target = contextMenu.order;
                setContextMenu(null);
                onOpenSiraj(target);
              }}
              className="w-full px-3 py-2 text-right flex items-center gap-2 text-slate-800 hover:bg-indigo-50 hover:text-indigo-800 transition-colors cursor-pointer"
            >
              <Receipt className="w-4 h-4 text-indigo-700" />
              <span className="font-semibold">
                {contextMenu.order.sirajSold ? '✅ مباع في السراج (تعديل)' : 'تأكيد البيع في برنامج السراج'}
              </span>
            </button>
          )}
          {canPrintProd && onPrintProduction && (
            <button
              type="button"
              onClick={() => {
                const target = contextMenu.order;
                setContextMenu(null);
                onPrintProduction(target);
              }}
              className="w-full px-3 py-2 text-right flex items-center gap-2 text-slate-800 hover:bg-amber-50 transition-colors cursor-pointer"
            >
              <Printer className="w-4 h-4 text-amber-700" />
              <span className="font-semibold">طباعة / PDF ورقة الإنتاج</span>
            </button>
          )}
          {canPrintClient && canFinance && onPrintCustomer && (
            <button
              type="button"
              onClick={() => {
                const target = contextMenu.order;
                setContextMenu(null);
                onPrintCustomer(target);
              }}
              className="w-full px-3 py-2 text-right flex items-center gap-2 text-slate-800 hover:bg-sky-50 transition-colors cursor-pointer"
            >
              <Printer className="w-4 h-4 text-sky-700" />
              <span className="font-semibold">طباعة / PDF للعميل</span>
            </button>
          )}
          <div className="my-1 border-t border-slate-100" />
          {canProduction && onPrintLabels && (
            <button
              type="button"
              onClick={() => {
                const target = contextMenu.order;
                setContextMenu(null);
                onPrintLabels(target);
              }}
              className="w-full px-3 py-2 text-right flex items-center gap-2 text-slate-800 hover:bg-teal-50 hover:text-teal-800 transition-colors cursor-pointer"
            >
              <Tag className="w-4 h-4 text-teal-700" />
              <span className="font-semibold">طباعة ليبل الطلب (A4)</span>
            </button>
          )}
          <button
            type="button"
            onClick={() => {
              const target = contextMenu.order;
              setContextMenu(null);
              onOpenDetails(target);
            }}
            className="w-full px-3 py-2 text-right flex items-center gap-2 text-slate-700 hover:bg-slate-50 transition-colors cursor-pointer"
          >
            <Eye className="w-4 h-4 text-slate-500" />
            <span>عرض الطلب كامل مع التفاصيل</span>
          </button>
        </div>
      )}
    </section>
  );
};

