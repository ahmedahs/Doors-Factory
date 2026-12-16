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
} from 'lucide-react';
import { DoorOrder, FilterState, OrderSortOption } from '../types';
import {
  calculateOrder,
  getOrderProducedTotals,
  isOrderFullyDelivered,
  isOrderPendingSiraj,
} from '../utils/calculations';

interface OrdersTableProps {
  orders: DoorOrder[];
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
  onStatusFilterChange: (status: FilterState['statusFilter']) => void;
  onSortChange: (sortBy: OrderSortOption) => void;
  onResetFilters: () => void;
  onNewOrder: () => void;
  overdueCount: number;
  upcomingCount: number;
  sirajPendingCount: number;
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
  onStatusFilterChange,
  onSortChange,
  onResetFilters,
  onNewOrder,
  overdueCount,
  upcomingCount,
  sirajPendingCount,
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

  const filterTabs: { id: FilterState['statusFilter']; label: string }[] = [
    { id: 'all', label: 'الكل' },
    { id: 'active', label: 'قيد التصنيع' },
    { id: 'overdue', label: `متأخر (${overdueCount})` },
    { id: 'upcoming', label: `قريب (${upcomingCount})` },
    { id: 'completed', label: 'تم الاستلام' },
    { id: 'siraj_pending', label: `السراج (${sirajPendingCount})` },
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
      {/* Compact Filter + Sort Header Bar */}
      <div className="px-3 sm:px-3.5 py-2.5 border-b border-slate-200 space-y-2 bg-slate-50/70">
        <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg overflow-x-auto max-w-full">
          {filterTabs.map((tab) => {
            const active = filters.statusFilter === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                onClick={() => onStatusFilterChange(tab.id)}
                className={`px-2.5 py-1.5 sm:py-1 text-[11px] font-medium rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  active
                    ? 'bg-white text-slate-900 shadow-xs font-bold'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {tab.label}
              </button>
            );
          })}
        </div>

        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-1.5 flex-1 min-w-[180px]">
            <ArrowUpDown className="w-3.5 h-3.5 text-slate-500 shrink-0" />
            <label htmlFor="orders-sort-select" className="text-[11px] font-bold text-slate-600 shrink-0">
              الترتيب:
            </label>
            <select
              id="orders-sort-select"
              value={sortBy}
              onChange={(e) => onSortChange(e.target.value as OrderSortOption)}
              className="h-9 sm:h-8 flex-1 max-w-[230px] px-2 text-xs font-semibold bg-white border border-slate-200 rounded-lg text-slate-800 focus:outline-none focus:border-teal-600 cursor-pointer"
            >
              <option value="newest">الأحدث أولاً (رقم الطلب ↓)</option>
              <option value="oldest">الأقدم أولاً (رقم الطلب ↑)</option>
              <option value="order_date_desc">تاريخ الطلب (الأحدث)</option>
              <option value="updated_desc">آخر تعديل وتحديث</option>
              <option value="delivery_date_asc">موعد التسليم (الأقرب)</option>
            </select>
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
              <thead className="sticky top-0 z-10 bg-slate-50 border-b border-slate-200 text-xs sm:text-sm font-bold text-slate-700">
                <tr>
                  <th className="py-2.5 px-2 sm:px-3 text-center whitespace-nowrap">
                    <button
                      type="button"
                      onClick={() => onSortChange(sortBy === 'newest' ? 'oldest' : 'newest')}
                      className="inline-flex items-center gap-1 hover:text-slate-900 cursor-pointer"
                    >
                      <span>الطلب</span>
                      <ArrowUpDown className="w-3.5 h-3.5 text-slate-400" />
                    </button>
                  </th>
                  <th className="py-2.5 px-2 sm:px-3 whitespace-nowrap">اسم العميل</th>
                  <th className="py-2.5 px-1.5 sm:px-2.5 text-center whitespace-nowrap">أبواب</th>
                  <th className="py-2.5 px-1.5 sm:px-2.5 text-center whitespace-nowrap">جراجيب</th>
                  <th className="py-2.5 px-1.5 sm:px-2.5 text-center whitespace-nowrap">كفرات</th>
                  <th className="py-2.5 px-1.5 text-center whitespace-nowrap w-10">إجراء</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-xs sm:text-sm">
                {sortedOrders.map((item) => {
                  const calc = calculateOrder(item);
                  const prodTotals = getOrderProducedTotals(item);
                  const isSelected = item.id === selectedOrderId;
                  const pendingSiraj = isOrderPendingSiraj(item);

                  let rowBg = 'bg-white hover:bg-slate-50';
                  if (isSelected) {
                    rowBg = 'bg-teal-50/75 hover:bg-teal-50';
                  } else if (calc.alertState === 'overdue') {
                    rowBg = 'bg-rose-50/45 hover:bg-rose-50/80';
                  } else if (pendingSiraj) {
                    rowBg = 'bg-indigo-50/50 hover:bg-indigo-50/85';
                  } else if (calc.alertState === 'completed') {
                    rowBg = 'bg-emerald-50/45 hover:bg-emerald-50/80';
                  }

                  return (
                    <tr
                      key={item.id}
                      onClick={() => onSelectOrder(item)}
                      onDoubleClick={() => onOpenDetails(item)}
                      onContextMenu={(e) => handleContextMenu(e, item)}
                      className={`${rowBg} transition-colors cursor-pointer select-none`}
                    >
                      <td className="py-2.5 px-2 sm:px-3 text-center font-mono-tabular font-bold text-slate-900 whitespace-nowrap">
                        {item.orderNumber}
                      </td>
                      <td className="py-2.5 px-2 sm:px-3 font-semibold text-slate-900 max-w-[150px] sm:max-w-[200px]">
                        <div className="truncate">{item.customerName}</div>
                        <div className="text-[10px] text-slate-500 truncate">
                          {item.deliveryStatus}
                          {item.deliveryDate ? ` · ${item.deliveryDate}` : ''}
                        </div>
                        {item.sirajSold ? (
                          <div className="text-[10px] sm:text-[11px] font-semibold text-emerald-700 truncate">
                            ✅ مباع بالسراج{item.sirajInvoiceNo ? ` (#${item.sirajInvoiceNo})` : ''}
                          </div>
                        ) : pendingSiraj ? (
                          <div className="text-[10px] sm:text-[11px] font-semibold text-rose-700 truncate">
                            ⚠️ يجب البيع بالسراج
                          </div>
                        ) : null}
                      </td>
                      <td className="py-2.5 px-1.5 sm:px-2.5 text-center font-mono-tabular">
                        <div className="font-bold text-slate-900">{item.doorsCount}</div>
                        <div className="text-[10px] text-slate-500">
                          إ:{prodTotals.doors} / س:{item.deliveredDoors}
                        </div>
                      </td>
                      <td className="py-2.5 px-1.5 sm:px-2.5 text-center font-mono-tabular">
                        <div className="font-bold text-slate-900">{item.jarjoobaCount}</div>
                        <div className="text-[10px] text-slate-500">
                          إ:{prodTotals.jarjooba} / س:{item.deliveredJarjooba}
                        </div>
                      </td>
                      <td className="py-2.5 px-1.5 sm:px-2.5 text-center font-mono-tabular">
                        <div className="font-bold text-slate-900">{item.coversCount}</div>
                        <div className="text-[10px] text-slate-500">
                          إ:{prodTotals.covers} / س:{item.deliveredCovers}
                        </div>
                      </td>
                      <td
                        className="py-1.5 px-1 text-center"
                        onClick={(e) => {
                          e.stopPropagation();
                          const rect = e.currentTarget.getBoundingClientRect();
                          openActionMenuAt(rect.left, rect.bottom + 4, item);
                        }}
                      >
                        <button
                          type="button"
                          aria-label={`خيارات الطلب ${item.orderNumber}`}
                          className="w-9 h-9 inline-flex items-center justify-center rounded-lg text-slate-600 hover:bg-slate-200/70 cursor-pointer"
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

      {/* Footer Hint */}
      <div className="px-3.5 py-2 border-t border-slate-200 bg-slate-50/60 flex items-center justify-between text-[11px] text-slate-500 gap-2">
        <span className="shrink-0">
          المعروض: <strong className="font-mono-tabular text-slate-800">{sortedOrders.length}</strong>
        </span>
        <span className="hidden md:inline truncate">اضغط ⋮ للاستلام والإنتاج وطباعة PDF والتفاصيل الكاملة</span>
        <span className="md:hidden truncate">إ = منتج · س = مستلم · اضغط على البطاقة للتفاصيل</span>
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

