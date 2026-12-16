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
} from 'lucide-react';
import { DoorOrder, FilterState } from '../types';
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
  const [sortAsc, setSortAsc] = useState(true);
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
      const na = Number(a.orderNumber);
      const nb = Number(b.orderNumber);
      const cmp =
        !Number.isNaN(na) && !Number.isNaN(nb)
          ? na - nb
          : a.orderNumber.localeCompare(b.orderNumber);
      return sortAsc ? cmp : -cmp;
    });
    return copy;
  }, [orders, sortAsc]);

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
      {/* Compact Header Bar */}
      <div className="px-3 sm:px-3.5 py-2.5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/60">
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

        {canAlerts ? (
          <button
            type="button"
            onClick={onOpenAlerts}
            className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 sm:py-1 rounded-lg border text-[11px] font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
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
          <div className="inline-flex items-center gap-1.5 px-2.5 py-1 text-[11px] font-semibold text-slate-600 whitespace-nowrap shrink-0">
            <span className="font-mono-tabular">
              {overdueCount} متأخر · {upcomingCount} قريب
            </span>
          </div>
        )}
      </div>

      {/* Content: Touch Cards on Mobile (< md) + Compact Table on Desktop (>= md) */}
      <div className="overflow-auto lg:max-h-[calc(100vh-225px)] flex-1">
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

                let cardBg = 'bg-white';
                if (isSelected) {
                  cardBg = 'bg-teal-50/70';
                } else if (calc.alertState === 'overdue') {
                  cardBg = 'bg-rose-50/45';
                } else if (pendingSiraj) {
                  cardBg = 'bg-indigo-50/45';
                } else if (calc.alertState === 'completed') {
                  cardBg = 'bg-emerald-50/40';
                }

                return (
                  <div
                    key={item.id}
                    onClick={() => {
                      onSelectOrder(item);
                      onOpenDetails(item);
                    }}
                    className={`${cardBg} p-3.5 space-y-2.5 active:bg-slate-100/70 transition-colors cursor-pointer`}
                  >
                    {/* Header Row: # + Name + Status */}
                    <div className="flex items-start justify-between gap-2">
                      <div className="min-w-0 flex-1">
                        <div className="flex items-center gap-2 flex-wrap">
                          <span className="font-mono-tabular text-sm font-bold text-teal-800">
                            #{item.orderNumber}
                          </span>
                          <span className="text-sm font-bold text-slate-900 truncate">
                            {item.customerName}
                          </span>
                        </div>
                        <div className="text-[11px] text-slate-500 mt-0.5 truncate">
                          {item.size || '—'} · {item.model || '—'} · {item.color || '—'}
                          {item.governorate ? ` · ${item.governorate}` : ''}
                        </div>
                      </div>
                      <div className="text-left shrink-0">
                        <div
                          className={`text-[11px] font-bold ${
                            fullyDelivered
                              ? 'text-emerald-700'
                              : item.deliveryStatus === 'مستلم جزئياً'
                              ? 'text-amber-700'
                              : calc.alertState === 'overdue'
                              ? 'text-rose-700'
                              : 'text-slate-600'
                          }`}
                        >
                          {item.deliveryStatus}
                        </div>
                        {item.deliveryDate && (
                          <div className="font-mono-tabular text-[10px] text-slate-500">
                            {item.deliveryDate}
                          </div>
                        )}
                      </div>
                    </div>

                    {/* Plain Metrics Line (zero pricing data) */}
                    <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-[11px] font-mono-tabular text-slate-700">
                      <span>
                        أبواب: <strong className="text-slate-900">{item.doorsCount}</strong>{' '}
                        <span className="text-amber-700">(منتج {prodTotals.doors}</span> ·{' '}
                        <span className="text-emerald-700">مستلم {item.deliveredDoors})</span>
                      </span>
                      {(item.jarjoobaCount > 0 || prodTotals.jarjooba > 0) && (
                        <span>
                          جراجيب: <strong>{item.jarjoobaCount}</strong>
                        </span>
                      )}
                      {(item.coversCount > 0 || prodTotals.covers > 0) && (
                        <span>
                          كفرات: <strong>{item.coversCount}</strong>
                        </span>
                      )}
                    </div>

                    {(item.sirajSold || pendingSiraj) && (
                      <div
                        className={`text-[11px] font-semibold ${
                          item.sirajSold ? 'text-emerald-700' : 'text-rose-700'
                        }`}
                      >
                        {item.sirajSold
                          ? `✅ مباع بالسراج${item.sirajInvoiceNo ? ` (#${item.sirajInvoiceNo})` : ''}`
                          : '⚠️ مستلم بالكامل — بانتظار البيع بالسراج'}
                      </div>
                    )}

                    {/* Direct 1-Tap Action Strip (>=44px touch height, strictly filtered by permissions) */}
                    <div
                      onClick={(e) => e.stopPropagation()}
                      className="flex flex-wrap items-center gap-1.5 pt-0.5"
                    >
                      {canProduction && (
                        <button
                          type="button"
                          onClick={() => onOpenProduction(item)}
                          className="min-h-11 px-3 inline-flex items-center justify-center gap-1.5 rounded-lg text-xs font-bold bg-amber-50 text-amber-900 border border-amber-300 active:bg-amber-100 cursor-pointer"
                        >
                          <Factory className="w-3.5 h-3.5 text-amber-700 shrink-0" />
                          <span>إنتاج</span>
                        </button>
                      )}
                      {canDelivery && (
                        <button
                          type="button"
                          onClick={() => onOpenDelivery(item)}
                          className="min-h-11 px-3 inline-flex items-center justify-center gap-1.5 rounded-lg text-xs font-bold bg-teal-700 text-white active:bg-teal-800 cursor-pointer"
                        >
                          <PackageCheck className="w-3.5 h-3.5 shrink-0" />
                          <span>تسليم</span>
                        </button>
                      )}
                      {(canPrintProd || (canPrintClient && canFinance)) && (
                        <button
                          type="button"
                          onClick={() => {
                            if (canPrintProd && onPrintProduction) {
                              onPrintProduction(item);
                            } else if (canPrintClient && canFinance && onPrintCustomer) {
                              onPrintCustomer(item);
                            } else {
                              onOpenDetails(item);
                            }
                          }}
                          className="min-h-11 px-3 inline-flex items-center justify-center gap-1.5 rounded-lg text-xs font-semibold bg-white text-slate-800 border border-slate-300 active:bg-slate-100 cursor-pointer"
                        >
                          <Printer className="w-3.5 h-3.5 text-slate-600 shrink-0" />
                          <span>{canPrintProd ? 'ورقة إنتاج' : 'طباعة'}</span>
                        </button>
                      )}
                      {canSiraj && (pendingSiraj || item.sirajSold) && (
                        <button
                          type="button"
                          onClick={() => onOpenSiraj(item)}
                          className={`min-h-11 px-3 inline-flex items-center justify-center gap-1.5 rounded-lg text-xs font-bold border cursor-pointer ${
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
                          className="min-h-11 px-3 inline-flex items-center justify-center gap-1.5 rounded-lg text-xs font-bold bg-emerald-50 text-emerald-800 border border-emerald-200 active:bg-emerald-100 cursor-pointer"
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
                        className="min-h-11 px-3 inline-flex items-center justify-center gap-1 rounded-lg text-xs font-semibold bg-slate-100 text-slate-700 active:bg-slate-200 cursor-pointer mr-auto"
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
                      onClick={() => setSortAsc((prev) => !prev)}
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
                      <td className="py-2.5 px-2 sm:px-3 font-semibold text-slate-900 max-w-[130px] sm:max-w-[190px]">
                        <div className="truncate">{item.customerName}</div>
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
                      <td className="py-2.5 px-1.5 sm:px-2.5 text-center font-mono-tabular font-semibold text-slate-800">
                        {item.doorsCount}
                      </td>
                      <td className="py-2.5 px-1.5 sm:px-2.5 text-center font-mono-tabular font-semibold text-slate-800">
                        {item.jarjoobaCount}
                      </td>
                      <td className="py-2.5 px-1.5 sm:px-2.5 text-center font-mono-tabular font-semibold text-slate-800">
                        {item.coversCount}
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
        <span className="hidden md:inline truncate">اضغط ⋮ للاستلام والدفعات والإنتاج والتفاصيل الكاملة</span>
        <span className="md:hidden truncate">اضغط على أي بطاقة لعرض التفاصيل الكاملة</span>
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
              <span className="font-semibold">طباعة فاتورة الإنتاج</span>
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
              <span className="font-semibold">طباعة للعميل</span>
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
