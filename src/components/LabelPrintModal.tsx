import React, { useMemo, useState } from 'react';
import {
  Download,
  Loader2,
  Minus,
  Plus,
  Printer,
  Share2,
  Tag,
  X,
} from 'lucide-react';
import { DoorOrder } from '../types';
import {
  buildLabelPages,
  downloadOrShareOrderLabelsPdf,
  LABEL_BOX_H_MM,
  LABEL_BOX_W_MM,
  LABEL_PAGE_H_MM,
  LABEL_PAGE_W_MM,
  LABELS_PER_PAGE,
} from '../utils/pdfExport';

interface LabelPrintModalProps {
  order: DoorOrder;
  onClose: () => void;
}

export const LabelPrintModal: React.FC<LabelPrintModalProps> = ({ order, onClose }) => {
  const defaultCount = Math.max(1, Math.floor(Number(order.doorsCount) || 1));
  const [count, setCount] = useState<number>(defaultCount);
  const [startSlot, setStartSlot] = useState<number>(1);
  const [showBorder, setShowBorder] = useState<boolean>(true);
  const [pdfBusy, setPdfBusy] = useState<'download' | 'share' | null>(null);
  const [notice, setNotice] = useState<string | null>(null);

  const safeCount = Math.max(1, Math.min(500, Math.floor(count || 1)));
  const pages = useMemo(() => buildLabelPages(safeCount, startSlot), [safeCount, startSlot]);
  const firstPageSlots = pages[0] || [];

  const handleExportPdf = async (preferShare: boolean) => {
    setPdfBusy(preferShare ? 'share' : 'download');
    setNotice(null);
    try {
      const result = await downloadOrShareOrderLabelsPdf(
        order,
        { count: safeCount, startSlot, showBorder },
        preferShare
      );
      setNotice(
        result === 'shared'
          ? 'تم فتح قائمة المشاركة بصيغة PDF جاهز للطباعة على ورق A4 لاصق.'
          : `تم حفظ ملف PDF (${pages.length} صفحة A4) بمقاس الليبل المطابق للورق.`
      );
    } catch (err) {
      setNotice(err instanceof Error ? err.message : 'تعذّر إنشاء ملف PDF لليبل حالياً.');
    } finally {
      setPdfBusy(null);
    }
  };

  const handleCountChange = (val: string) => {
    const parsed = parseInt(val, 10);
    if (Number.isNaN(parsed)) {
      setCount(1);
    } else {
      setCount(Math.max(1, Math.min(500, parsed)));
    }
  };

  const orderNoText = String(order.orderNumber || '—').trim();
  const companyText = String(order.customerName || '—').trim();
  const modelText = String(order.model || '—').trim();
  const colorText = String(order.color || '—').trim();
  const sizeText = String(order.size || '—').trim();

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/55 backdrop-blur-[2px] flex items-center justify-center p-2 sm:p-4 print:static print:bg-white print:p-0 print:block">
      <div className="bg-white border border-slate-200 rounded-2xl w-full max-w-2xl max-h-[92vh] flex flex-col overflow-hidden shadow-2xl print:border-none print:shadow-none print:max-h-none print:max-w-none print:rounded-none">
        {/* Header (hidden when printing) */}
        <div className="px-4 py-3 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-2 no-print">
          <div className="flex items-center gap-2 min-w-0">
            <span className="w-8 h-8 rounded-lg bg-teal-700 text-white flex items-center justify-center shrink-0">
              <Tag className="w-4 h-4" />
            </span>
            <div className="min-w-0">
              <h2 className="text-sm font-bold text-slate-900 truncate">
                طباعة ليبل الطلب #{orderNoText}
              </h2>
              <p className="text-[11px] text-slate-500 truncate">
                {companyText} · ورق A4 لاصق (12 ليبل في الصفحة)
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="إغلاق"
            className="p-2 text-slate-500 hover:text-slate-900 rounded-lg hover:bg-slate-200/70 transition-colors cursor-pointer min-h-10 min-w-10 flex items-center justify-center"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Controls (hidden when printing) */}
        <div className="p-3 sm:p-4 border-b border-slate-200 bg-white space-y-3 no-print">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            {/* Label Count */}
            <div className="p-2.5 rounded-xl bg-slate-50 border border-slate-200">
              <div className="flex items-center justify-between mb-1.5">
                <label htmlFor="label-count-input" className="text-xs font-bold text-slate-700">
                  عدد الليبلات
                </label>
                <span className="text-[11px] text-slate-500">
                  الأبواب: <strong className="text-slate-800">{defaultCount}</strong>
                </span>
              </div>
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => setCount((c) => Math.max(1, c - 1))}
                  aria-label="إنقاص العدد"
                  className="w-10 h-10 rounded-lg border border-slate-300 bg-white text-slate-700 hover:bg-slate-100 inline-flex items-center justify-center cursor-pointer"
                >
                  <Minus className="w-4 h-4" />
                </button>
                <input
                  id="label-count-input"
                  type="number"
                  min={1}
                  max={500}
                  value={count}
                  onChange={(e) => handleCountChange(e.target.value)}
                  className="flex-1 h-10 text-center font-mono-tabular text-sm font-bold bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-500/30 focus:border-teal-600"
                />
                <button
                  type="button"
                  onClick={() => setCount((c) => Math.min(500, c + 1))}
                  aria-label="زيادة العدد"
                  className="w-10 h-10 rounded-lg border border-slate-300 bg-white text-slate-700 hover:bg-slate-100 inline-flex items-center justify-center cursor-pointer"
                >
                  <Plus className="w-4 h-4" />
                </button>
              </div>
            </div>

            {/* Start Slot */}
            <div className="p-2.5 rounded-xl bg-slate-50 border border-slate-200">
              <div className="flex items-center justify-between mb-1.5">
                <label htmlFor="label-start-slot" className="text-xs font-bold text-slate-700">
                  ابدأ من الخانة رقم
                </label>
                <span className="text-[11px] text-teal-800 font-semibold">
                  {pages.length} {pages.length === 1 ? 'صفحة' : pages.length === 2 ? 'صفحتان' : 'صفحات'} A4
                </span>
              </div>
              <select
                id="label-start-slot"
                value={startSlot}
                onChange={(e) => setStartSlot(Number(e.target.value))}
                className="w-full h-10 px-3 text-sm font-bold bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-500/30 focus:border-teal-600 cursor-pointer"
              >
                {Array.from({ length: LABELS_PER_PAGE }, (_, idx) => {
                  const s = idx + 1;
                  const row = Math.floor(idx / 2) + 1;
                  const side = idx % 2 === 0 ? 'يمين' : 'يسار';
                  return (
                    <option key={s} value={s}>
                      خانة {s} (صف {row} - {side})
                    </option>
                  );
                })}
              </select>
            </div>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-2">
            <label className="inline-flex items-center gap-2 text-xs font-semibold text-slate-700 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={showBorder}
                onChange={(e) => setShowBorder(e.target.checked)}
                className="w-4 h-4 accent-teal-700 rounded cursor-pointer"
              />
              <span>إظهار الإطار الأسود حول كل ليبل</span>
            </label>
            <span className="text-[11px] text-slate-500">
              اضغط على أي خانة في المعاينة أدناه لتحديد نقطة البداية
            </span>
          </div>
        </div>

        {/* Notice */}
        {notice && (
          <div className="px-4 py-2 text-xs font-semibold bg-teal-50 text-teal-900 border-b border-teal-200 no-print">
            {notice}
          </div>
        )}

        {/* Interactive A4 Preview (hidden when printing) */}
        <div className="flex-1 overflow-y-auto p-3 sm:p-4 bg-slate-100/80 no-print">
          <div className="mx-auto max-w-[420px] bg-white border border-slate-300 rounded-lg shadow-sm p-3">
            <div className="flex items-center justify-between text-[10px] font-semibold text-slate-500 mb-2">
              <span>معاينة الصفحة الأولى (A4 — 210×297 ملم)</span>
              <span>
                {startSlot > 1 ? `تخطي أول ${startSlot - 1} خانة` : 'من بداية الورقة'}
              </span>
            </div>
            <div className="grid grid-cols-2 gap-x-4 gap-y-2" dir="rtl">
              {firstPageSlots.map((slot) => {
                const isSkipped = slot.slotNumber < startSlot;
                const isFilled = slot.labelIndex !== null;
                return (
                  <button
                    key={slot.slotNumber}
                    type="button"
                    onClick={() => setStartSlot(slot.slotNumber)}
                    title={`ابدأ الطباعة من الخانة ${slot.slotNumber}`}
                    className={`relative rounded border px-2 py-1.5 text-right transition-all cursor-pointer min-h-[68px] flex flex-col justify-between ${
                      isFilled
                        ? showBorder
                          ? 'bg-white border-slate-900 ring-1 ring-teal-500/20 hover:ring-teal-600'
                          : 'bg-teal-50/40 border-dashed border-teal-400 hover:border-teal-600'
                        : isSkipped
                        ? 'bg-slate-100 border-dashed border-slate-300 text-slate-400 hover:border-teal-500'
                        : 'bg-slate-50 border-dashed border-slate-200 text-slate-400 hover:border-teal-500'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-1 w-full">
                      <span
                        className={`text-[9px] font-mono-tabular font-bold ${
                          isFilled ? 'text-teal-700' : 'text-slate-400'
                        }`}
                      >
                        #{slot.slotNumber}
                      </span>
                      {isFilled ? (
                        <span className="text-[10px] font-mono-tabular font-bold text-slate-900" dir="ltr">
                          {orderNoText}
                        </span>
                      ) : (
                        <span className="text-[9px]">
                          {isSkipped ? 'مُتخطاة' : 'فارغة'}
                        </span>
                      )}
                    </div>
                    {isFilled && (
                      <div className="text-[8.5px] leading-[1.35] text-slate-900 space-y-0.5 overflow-hidden">
                        <div className="truncate font-semibold">اسم الشركة : {companyText}</div>
                        <div className="truncate">موديل : {modelText}</div>
                        <div className="truncate">اللون: {colorText}</div>
                        <div className="truncate font-semibold">القياس {sizeText}</div>
                      </div>
                    )}
                  </button>
                );
              })}
            </div>
            {pages.length > 1 && (
              <p className="mt-2.5 text-center text-[11px] font-semibold text-teal-800 bg-teal-50 border border-teal-200 rounded-md py-1">
                + {pages.length - 1} {pages.length - 1 === 1 ? 'صفحة إضافية' : 'صفحات إضافية'} تلقائياً لإكمال {safeCount} ليبل
              </p>
            )}
          </div>
        </div>

        {/* Footer Actions (hidden when printing) */}
        <div className="px-3 sm:px-4 py-3 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2 no-print">
          <div className="flex flex-wrap items-center gap-1.5 sm:gap-2">
            <button
              type="button"
              disabled={pdfBusy !== null}
              onClick={() => void handleExportPdf(false)}
              className="min-h-10 px-3.5 inline-flex items-center gap-1.5 text-xs font-bold text-white bg-teal-700 hover:bg-teal-800 disabled:opacity-60 rounded-lg transition-colors cursor-pointer"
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
              className="min-h-10 px-3 inline-flex items-center gap-1.5 text-xs font-bold text-teal-800 bg-teal-50 border border-teal-200 hover:bg-teal-100 disabled:opacity-60 rounded-lg transition-colors cursor-pointer"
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
              className="min-h-10 px-3 inline-flex items-center gap-1.5 text-xs font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-lg transition-colors cursor-pointer"
            >
              <Printer className="w-3.5 h-3.5" />
              <span>طباعة مباشرة</span>
            </button>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="min-h-10 px-3 text-xs font-semibold text-slate-600 hover:text-slate-900 rounded-lg hover:bg-slate-200/70 transition-colors cursor-pointer"
          >
            إغلاق
          </button>
        </div>

        {/* Print-only exact A4 millimeter layout */}
        <div className="hidden print:block label-print-root">
          {pages.map((pageSlots, pIdx) => (
            <div
              key={pIdx}
              className="label-print-page relative bg-white"
              style={{
                width: `${LABEL_PAGE_W_MM}mm`,
                height: `${LABEL_PAGE_H_MM}mm`,
                pageBreakAfter: pIdx < pages.length - 1 ? 'always' : 'auto',
              }}
            >
              {pageSlots.map((slot) => {
                if (slot.labelIndex === null) return null;
                return (
                  <div
                    key={slot.slotNumber}
                    className={`absolute bg-white box-border flex flex-col justify-between ${
                      showBorder ? 'border-[0.65mm] border-black' : ''
                    }`}
                    style={{
                      left: `${slot.leftMm}mm`,
                      top: `${slot.topMm}mm`,
                      width: `${LABEL_BOX_W_MM}mm`,
                      height: `${LABEL_BOX_H_MM}mm`,
                      padding: '2.6mm 3.6mm',
                    }}
                    dir="rtl"
                  >
                    <div className="flex items-start justify-between gap-2 text-[11pt] leading-[1.25] font-semibold text-black">
                      <span className="truncate">اسم الشركة : {companyText}</span>
                      <span className="font-mono-tabular font-bold shrink-0" dir="ltr">
                        {orderNoText}
                      </span>
                    </div>
                    <div className="text-[11pt] leading-[1.28] text-black truncate">
                      موديل : {modelText}
                    </div>
                    <div className="text-[11pt] leading-[1.28] text-black truncate">
                      اللون: {colorText}
                    </div>
                    <div className="text-[11pt] leading-[1.28] font-semibold text-black truncate">
                      القياس {sizeText}
                    </div>
                  </div>
                );
              })}
            </div>
          ))}
        </div>
      </div>
    </div>
  );
};
