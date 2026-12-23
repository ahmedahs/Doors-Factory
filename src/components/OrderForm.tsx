import React, { useEffect, useRef, useState } from 'react';
import {
  Save,
  RefreshCw,
  Trash2,
  Plus,
  Upload,
  X,
  Image as ImageIcon,
  Check,
  Banknote,
  Receipt,
} from 'lucide-react';
import {
  BomRule,
  CurrencyType,
  DeliveryStatus,
  DoorOrder,
  DropdownLists,
  LockTypeItem,
  WarehouseItem,
} from '../types';
import {
  calculateOrder,
  formatUsd,
  getOrderProducedTotals,
  isOrderPendingSiraj,
  validateOrderDelivery,
} from '../utils/calculations';
import {
  computeOrderMaterialPlan,
  doorSizeBracket,
  extractFaceModelName,
  extractVeneerColorName,
  findReadyFaceItem,
  isCncModel,
  resolveAutoDoorImage,
  resolveItemKind,
} from '../utils/warehouseBom';
import { compressImageToDataUrl } from '../utils/offlineSync';

interface OrderFormProps {
  order: DoorOrder;
  isEditing: boolean;
  lists: DropdownLists;
  warehouseItems?: WarehouseItem[];
  bomRules?: BomRule[];
  lockTypeItems?: LockTypeItem[];
  canEdit?: boolean;
  canDelete?: boolean;
  canFinance?: boolean;
  canPayments?: boolean;
  canSiraj?: boolean;
  onChange: (updated: DoorOrder) => void;
  onSaveNew: () => void;
  onUpdate: () => void;
  onDelete: () => void;
  onResetNew: () => void;
  onOpenPayments?: () => void;
  onOpenSiraj?: () => void;
  validationError: string | null;
}

const inputCls =
  'w-full h-11 px-3 text-base font-semibold bg-white border border-slate-300 rounded-lg text-slate-900 placeholder:text-slate-400 focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15 transition-colors';

const selectCls =
  'w-full h-11 px-3 text-base font-semibold bg-white border border-slate-300 rounded-lg text-slate-900 focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15 transition-colors';

const labelCls = 'block text-sm font-bold text-slate-700 mb-1.5 whitespace-nowrap';

export const OrderForm: React.FC<OrderFormProps> = ({
  order,
  isEditing,
  lists,
  warehouseItems = [],
  bomRules = [],
  lockTypeItems = [],
  canEdit = true,
  canDelete = true,
  canFinance = true,
  canPayments = true,
  canSiraj = true,
  onChange,
  onSaveNew,
  onUpdate,
  onDelete,
  onResetNew,
  onOpenPayments,
  onOpenSiraj,
  validationError,
}) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const lastAutoImageRef = useRef<string>('');
  const [confirmDelete, setConfirmDelete] = useState(false);

  useEffect(() => {
    lastAutoImageRef.current = '';
  }, [order.id]);

  const calc = calculateOrder(order);
  const sizeBracket = doorSizeBracket(order.size);
  const cnc = isCncModel(order.model);
  const materialPlan = computeOrderMaterialPlan(order, warehouseItems, bomRules);
  const availableWarehouseImg = resolveAutoDoorImage(
    warehouseItems,
    order.model,
    order.size,
    order.color
  );

  const veneerColorOptions = Array.from(
    new Set([
      ...warehouseItems
        .filter((it) => resolveItemKind(it) === 'veneer')
        .map((it) => extractVeneerColorName(it.name)),
      ...lists.colors,
    ])
  ).filter(Boolean);

  const bracketFaceKind = sizeBracket === 'large' ? 'face_large' : 'face_small';
  const modelOptions = Array.from(
    new Set([
      ...lists.models,
      ...warehouseItems
        .filter((it) => resolveItemKind(it) === bracketFaceKind)
        .map((it) => extractFaceModelName(it.name)),
    ])
  ).filter(Boolean);

  const resolveNextDoorImage = (nextModel: string, nextSize: string, nextColor: string): string => {
    const canAuto = !order.doorImage || order.doorImage === lastAutoImageRef.current;
    if (!canAuto) return order.doorImage;
    const match = resolveAutoDoorImage(warehouseItems, nextModel, nextSize, nextColor);
    if (match) {
      lastAutoImageRef.current = match.imageData;
      return match.imageData;
    }
    if (order.doorImage === lastAutoImageRef.current) {
      lastAutoImageRef.current = '';
      return '';
    }
    return order.doorImage;
  };

  const updateField = <K extends keyof DoorOrder>(key: K, value: DoorOrder[K]) => {
    setConfirmDelete(false);
    if (key === 'color') {
      const nextColor = String(value || '');
      const nextImg = resolveNextDoorImage(order.model, order.size, nextColor);
      onChange({ ...order, color: nextColor, doorImage: nextImg });
      return;
    }
    onChange({ ...order, [key]: value });
  };

  const handleModelChange = (nextModel: string) => {
    setConfirmDelete(false);
    const nextCnc = isCncModel(nextModel);
    let nextColor = order.color;
    if (!nextCnc) {
      const matchedFace = findReadyFaceItem(warehouseItems, nextModel, sizeBracket);
      if (matchedFace?.defaultVeneer) {
        nextColor = matchedFace.defaultVeneer;
      }
    }
    const nextImg = resolveNextDoorImage(nextModel, order.size, nextColor);
    onChange({ ...order, model: nextModel, color: nextColor, doorImage: nextImg });
  };

  const handleSizeChange = (nextSize: string) => {
    setConfirmDelete(false);
    const nextBracket = doorSizeBracket(nextSize);
    let nextColor = order.color;
    if (!isCncModel(order.model)) {
      const matchedFace = findReadyFaceItem(warehouseItems, order.model, nextBracket);
      if (matchedFace?.defaultVeneer && !order.color.trim()) {
        nextColor = matchedFace.defaultVeneer;
      }
    }
    const nextImg = resolveNextDoorImage(order.model, nextSize, nextColor);
    onChange({ ...order, size: nextSize, color: nextColor, doorImage: nextImg });
  };

  const handleNumberChange = (key: keyof DoorOrder, raw: string) => {
    const val = raw === '' ? 0 : Number(raw);
    if (!Number.isNaN(val)) {
      updateField(key, val as DoorOrder[typeof key]);
    }
  };

  const handleImageUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const compressed = await compressImageToDataUrl(file, 800, 80 * 1024);
      if (compressed) {
        lastAutoImageRef.current = '';
        updateField('doorImage', compressed);
      }
    } catch {
      // ignore invalid image
    }
  };

  const renderSelectOptions = (options: string[], currentValue: string) => {
    const hasCustom = currentValue && !options.includes(currentValue);
    return (
      <>
        <option value="">— اختر —</option>
        {hasCustom && <option value={currentValue}>{currentValue}</option>}
        {options.map((item) => (
          <option key={item} value={item}>
            {item}
          </option>
        ))}
      </>
    );
  };

  return (
    <section
      aria-label="نموذج إدخال وتعديل الطلب"
      className="bg-white border border-slate-200 rounded-xl flex flex-col overflow-hidden"
    >
      {/* Form Header */}
      <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between gap-3 bg-slate-50/60">
        <div className="flex items-center gap-2 min-w-0">
          <h2 className="text-base font-bold text-slate-900 truncate">
            {isEditing ? `تعديل الطلب #${order.orderNumber}` : 'تسجيل طلب جديد'}
          </h2>
          <span className="text-sm text-slate-600 whitespace-nowrap">
            · {isEditing ? order.customerName || 'بدون اسم' : 'إدخال مباشر'}
          </span>
        </div>
        {canEdit && (
          <button
            type="button"
            onClick={() => {
              setConfirmDelete(false);
              onResetNew();
            }}
            className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Plus className="w-3.5 h-3.5" />
            <span>طلب جديد</span>
          </button>
        )}
      </div>

      {validationError && (
        <div
          role="alert"
          className="mx-4 mt-3 px-3 py-2 text-xs font-medium text-rose-700 bg-rose-50 border border-rose-200 rounded-lg"
        >
          {validationError}
        </div>
      )}

      {/* Scrollable Organized Sections */}
      <div className="p-4 space-y-5 overflow-y-auto max-h-[calc(100vh-225px)]">
        {/* Section 1: بيانات العميل والطلب */}
        <div>
          <h3 className="text-base font-bold text-slate-900 mb-3">01. بيانات العميل والطلب</h3>
          <div className="grid grid-cols-2 sm:grid-cols-6 gap-2.5">
            <div className="sm:col-span-2">
              <label className={labelCls}>
                رقم الطلب <span className="text-rose-600">*</span>
              </label>
              <input
                type="text"
                readOnly={isEditing || !canEdit}
                value={order.orderNumber}
                onChange={(e) => {
                  if (!isEditing && canEdit) updateField('orderNumber', e.target.value);
                }}
                placeholder="مثال: 428"
                title={isEditing ? 'رقم الطلب ثابت عند التعديل ولا يتغير' : undefined}
                className={`${inputCls} font-mono-tabular font-semibold ${
                  isEditing || !canEdit ? 'bg-slate-100 text-slate-600 cursor-not-allowed' : ''
                }`}
              />
            </div>
            <div className="sm:col-span-2">
              <label className={labelCls}>تاريخ الطلب</label>
              <input
                type="date"
                readOnly={!canEdit}
                value={order.orderDate}
                onChange={(e) => updateField('orderDate', e.target.value)}
                className={`${inputCls} font-mono-tabular`}
              />
            </div>
            <div className="col-span-2 sm:col-span-2">
              <label className={labelCls}>المحافظة</label>
              <select
                disabled={!canEdit}
                value={order.governorate}
                onChange={(e) => updateField('governorate', e.target.value)}
                className={selectCls}
              >
                {renderSelectOptions(lists.governorates, order.governorate)}
              </select>
            </div>
            <div className="col-span-2 sm:col-span-4">
              <label className={labelCls}>
                اسم العميل <span className="text-rose-600">*</span>
              </label>
              <input
                type="text"
                readOnly={!canEdit}
                value={order.customerName}
                onChange={(e) => updateField('customerName', e.target.value)}
                placeholder="الاسم الكامل للعميل أو المعرض"
                className={inputCls}
              />
            </div>
            <div className="col-span-2 sm:col-span-2">
              <label className={labelCls}>رقم الهاتف</label>
              <input
                type="tel"
                dir="ltr"
                readOnly={!canEdit}
                value={order.phone}
                onChange={(e) => updateField('phone', e.target.value)}
                placeholder="0770..."
                className={`${inputCls} font-mono-tabular text-right`}
              />
            </div>
          </div>
        </div>

        <hr className="border-slate-200" />

        {/* Section 2: المواصفات والقطع والتسعير */}
        <div>
          <div className="flex flex-wrap items-center justify-between gap-2 mb-3">
            <h3 className="text-base font-bold text-slate-900">
              {canFinance ? '02. المواصفات والكميات والتسعير ($)' : '02. المواصفات والكميات'}
            </h3>
            <span
              className={`px-2.5 py-0.5 rounded-md text-[11px] font-semibold border ${
                order.doorsCount <= 0 && (order.jarjoobaCount > 0 || order.coversCount > 0)
                  ? 'bg-teal-50 border-teal-200 text-teal-800'
                  : cnc
                  ? 'bg-sky-50 border-sky-200 text-sky-800'
                  : 'bg-amber-50 border-amber-200 text-amber-800'
              }`}
            >
              {order.doorsCount <= 0 && (order.jarjoobaCount > 0 || order.coversCount > 0)
                ? 'طلب جرجوب / كفرات فقط (قشرة فقط)'
                : cnc
                ? `CNC · ${sizeBracket === 'small' ? 'فئة ناصية ≤215' : 'فئة عالية 216–233'}`
                : `أوجه جاهزة · ${sizeBracket === 'small' ? 'فئة ناصية 91×215' : 'فئة عالية 91×235'}`}
            </span>
          </div>

          {/* Spec inputs with datalist (supports both dropdown pick and custom entry) */}
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5 mb-3">
            <div>
              <label className={labelCls}>القياس (أو اكتب القياس)</label>
              <input
                type="text"
                list="order-sizes-list"
                readOnly={!canEdit}
                value={order.size}
                onChange={(e) => handleSizeChange(e.target.value)}
                placeholder="مثال: 90×215 أو 90×233"
                className={`${inputCls} font-mono-tabular`}
              />
              <datalist id="order-sizes-list">
                {lists.sizes.map((s) => (
                  <option key={s} value={s} />
                ))}
              </datalist>
            </div>
            <div>
              <label className={labelCls}>الموديل (CNC- للـ CNC)</label>
              <input
                type="text"
                list="order-models-list"
                readOnly={!canEdit}
                value={order.model}
                onChange={(e) => handleModelChange(e.target.value)}
                placeholder="CNC-01 أو XING-01..."
                className={inputCls}
              />
              <datalist id="order-models-list">
                {modelOptions.map((m) => (
                  <option key={m} value={m} />
                ))}
              </datalist>
            </div>
            <div>
              <label className={labelCls}>اللون (اسم القشرة في المخزن)</label>
              <input
                type="text"
                list="order-colors-list"
                readOnly={!canEdit}
                value={order.color}
                onChange={(e) => updateField('color', e.target.value)}
                placeholder="اختر أو اكتب لون القشرة..."
                className={inputCls}
              />
              <datalist id="order-colors-list">
                {veneerColorOptions.map((c) => (
                  <option key={c} value={c} />
                ))}
              </datalist>
            </div>
          </div>

          {/* Clean aligned Pricing & Quantities Grid */}
          <div className="border border-slate-200 rounded-lg overflow-hidden mb-3">
            <div className="grid grid-cols-12 gap-2 px-2.5 py-2 bg-slate-50 border-b border-slate-200 text-[11px] font-semibold text-slate-600">
              <div className={canFinance ? 'col-span-4' : 'col-span-7'}>الصنف</div>
              <div className={canFinance ? 'col-span-3' : 'col-span-5'}>العدد</div>
              {canFinance && (
                <>
                  <div className="col-span-3">السعر ($)</div>
                  <div className="col-span-2 text-left">الإجمالي ($)</div>
                </>
              )}
            </div>

            {/* Row: Doors */}
            <div className="grid grid-cols-12 gap-2 px-2.5 py-2 items-center border-b border-slate-100">
              <div className={`${canFinance ? 'col-span-4' : 'col-span-7'} text-xs font-medium text-slate-800`}>
                الأبواب <span className="text-rose-600">*</span>
              </div>
              <div className={canFinance ? 'col-span-3' : 'col-span-5'}>
                <input
                  type="number"
                  min={0}
                  readOnly={!canEdit}
                  value={order.doorsCount}
                  onChange={(e) => handleNumberChange('doorsCount', e.target.value)}
                  className={`${inputCls} h-10 font-mono-tabular`}
                  aria-label="عدد الابواب"
                />
              </div>
              {canFinance && (
                <>
                  <div className="col-span-3">
                    <input
                      type="number"
                      min={0}
                      step="0.5"
                      readOnly={!canEdit}
                      value={order.doorPriceUsd}
                      onChange={(e) => handleNumberChange('doorPriceUsd', e.target.value)}
                      className={`${inputCls} h-10 font-mono-tabular`}
                      aria-label="سعر الباب بالدولار"
                    />
                  </div>
                  <div className="col-span-2 text-left font-mono-tabular text-xs font-semibold text-slate-900">
                    ${formatUsd(calc.doorsSubtotalUsd)}
                  </div>
                </>
              )}
            </div>

            {/* Row: Jarjooba */}
            <div className="grid grid-cols-12 gap-2 px-2.5 py-2 items-center border-b border-slate-100">
              <div className={`${canFinance ? 'col-span-4' : 'col-span-7'} text-xs font-medium text-slate-800 flex flex-wrap items-center gap-1.5`}>
                <span>الجراجيب</span>
                {order.doorsCount > 0 && (
                  <label className="inline-flex items-center gap-1 text-[11px] font-normal text-teal-800 bg-teal-50 border border-teal-200 rounded px-1.5 py-0.5 cursor-pointer select-none">
                    <input
                      type="checkbox"
                      disabled={!canEdit}
                      checked={Boolean(order.includeJarjooba) || order.jarjoobaCount > 0}
                      onChange={(e) => {
                        const checked = e.target.checked;
                        onChange({
                          ...order,
                          includeJarjooba: checked,
                          jarjoobaCount: checked ? order.jarjoobaCount : 0,
                        });
                      }}
                      className="accent-teal-700 cursor-pointer"
                    />
                    <span>مع الأبواب</span>
                  </label>
                )}
              </div>
              <div className={canFinance ? 'col-span-3' : 'col-span-5'}>
                <input
                  type="number"
                  min={0}
                  readOnly={!canEdit}
                  value={order.jarjoobaCount}
                  onChange={(e) => handleNumberChange('jarjoobaCount', e.target.value)}
                  placeholder={
                    order.doorsCount > 0 && order.includeJarjooba
                      ? `تلقائي ${order.doorsCount}`
                      : '0'
                  }
                  className={`${inputCls} h-10 font-mono-tabular`}
                  aria-label="عدد الجراجيب"
                />
              </div>
              {canFinance && (
                <>
                  <div className="col-span-3">
                    <input
                      type="number"
                      min={0}
                      step="0.5"
                      readOnly={!canEdit}
                      value={order.jarjoobaPriceUsd}
                      onChange={(e) => handleNumberChange('jarjoobaPriceUsd', e.target.value)}
                      className={`${inputCls} h-10 font-mono-tabular`}
                      aria-label="سعر الجرجوبة بالدولار"
                    />
                  </div>
                  <div className="col-span-2 text-left font-mono-tabular text-xs font-semibold text-slate-900">
                    ${formatUsd(calc.jarjoobaSubtotalUsd)}
                  </div>
                </>
              )}
            </div>

            {/* Row: Covers */}
            <div className="grid grid-cols-12 gap-2 px-2.5 py-2 items-center border-b border-slate-100">
              <div className={`${canFinance ? 'col-span-4' : 'col-span-7'} text-xs font-medium text-slate-800 flex flex-wrap items-center gap-1.5`}>
                <span>الكفرات</span>
                {order.doorsCount > 0 && (
                  <label className="inline-flex items-center gap-1 text-[11px] font-normal text-teal-800 bg-teal-50 border border-teal-200 rounded px-1.5 py-0.5 cursor-pointer select-none">
                    <input
                      type="checkbox"
                      disabled={!canEdit}
                      checked={Boolean(order.includeCovers) || order.coversCount > 0}
                      onChange={(e) => {
                        const checked = e.target.checked;
                        onChange({
                          ...order,
                          includeCovers: checked,
                          coversCount: checked ? order.coversCount : 0,
                        });
                      }}
                      className="accent-teal-700 cursor-pointer"
                    />
                    <span>مع الأبواب</span>
                  </label>
                )}
              </div>
              <div className={canFinance ? 'col-span-3' : 'col-span-5'}>
                <input
                  type="number"
                  min={0}
                  readOnly={!canEdit}
                  value={order.coversCount}
                  onChange={(e) => handleNumberChange('coversCount', e.target.value)}
                  placeholder={
                    order.doorsCount > 0 && order.includeCovers
                      ? `تلقائي ${order.doorsCount}`
                      : '0'
                  }
                  className={`${inputCls} h-10 font-mono-tabular`}
                  aria-label="عدد الكفرات"
                />
              </div>
              {canFinance && (
                <>
                  <div className="col-span-3">
                    <input
                      type="number"
                      min={0}
                      step="0.5"
                      readOnly={!canEdit}
                      value={order.coversPriceUsd}
                      onChange={(e) => handleNumberChange('coversPriceUsd', e.target.value)}
                      className={`${inputCls} h-10 font-mono-tabular`}
                      aria-label="سعر الكفرات بالدولار"
                    />
                  </div>
                  <div className="col-span-2 text-left font-mono-tabular text-xs font-semibold text-slate-900">
                    ${formatUsd(calc.coversSubtotalUsd)}
                  </div>
                </>
              )}
            </div>

            {/* Row: Lock */}
            <div className="grid grid-cols-12 gap-2 px-2.5 py-2 items-center">
              <div className={`${canFinance ? 'col-span-4' : 'col-span-7'} text-xs font-medium text-slate-800`}>
                الكيلون
              </div>
              <div className={canFinance ? 'col-span-3' : 'col-span-5'}>
                <input
                  type="number"
                  min={0}
                  readOnly={!canEdit}
                  value={order.lockCount}
                  onChange={(e) => handleNumberChange('lockCount', e.target.value)}
                  className={`${inputCls} h-10 font-mono-tabular`}
                  aria-label="عدد الكيلون"
                />
              </div>
              {canFinance && (
                <>
                  <div className="col-span-3">
                    <input
                      type="number"
                      min={0}
                      step="0.5"
                      readOnly={!canEdit}
                      value={order.lockPriceUsd}
                      onChange={(e) => handleNumberChange('lockPriceUsd', e.target.value)}
                      className={`${inputCls} h-10 font-mono-tabular`}
                      aria-label="سعر الكيلون بالدولار"
                    />
                  </div>
                  <div className="col-span-2 text-left font-mono-tabular text-xs font-semibold text-slate-900">
                    ${formatUsd(calc.lockSubtotalUsd)}
                  </div>
                </>
              )}
            </div>
          </div>

          {/* Dimensions & Lock Type */}
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5">
            <div>
              <label className={labelCls}>طول الجرجوبة</label>
              <input
                type="text"
                list="jar-lengths-list"
                readOnly={!canEdit}
                value={order.jarjoobaLength}
                onChange={(e) => updateField('jarjoobaLength', e.target.value)}
                placeholder="210 / 240 / 270 / 300"
                className={`${inputCls} font-mono-tabular`}
              />
              <datalist id="jar-lengths-list">
                <option value="210" />
                <option value="240" />
                <option value="270" />
                <option value="300" />
              </datalist>
            </div>
            <div>
              <label className={labelCls}>طول الكفرات</label>
              <input
                type="text"
                list="cov-lengths-list"
                readOnly={!canEdit}
                value={order.coversLength}
                onChange={(e) => updateField('coversLength', e.target.value)}
                placeholder="230 / 250 / 300 / 315"
                className={`${inputCls} font-mono-tabular`}
              />
              <datalist id="cov-lengths-list">
                <option value="230" />
                <option value="250" />
                <option value="300" />
                <option value="315" />
              </datalist>
            </div>
            <div>
              <label className={labelCls}>عرض الجرجوبة</label>
              <input
                type="text"
                readOnly={!canEdit}
                value={order.jarjoobaWidth}
                onChange={(e) => updateField('jarjoobaWidth', e.target.value)}
                placeholder="مثال: 14"
                className={`${inputCls} font-mono-tabular`}
              />
            </div>
            <div>
              <label className={labelCls}>نوع الكيلون</label>
              {(() => {
                const lockOptions = Array.from(
                  new Set([
                    ...lockTypeItems.map((l) => l.name),
                    ...lists.lockTypes,
                  ].filter(Boolean))
                );
                const selectedLock = lockTypeItems.find(
                  (l) => l.name.trim().toLowerCase() === (order.lockType || '').trim().toLowerCase()
                );
                return (
                  <>
                    <select
                      disabled={!canEdit}
                      value={order.lockType}
                      onChange={(e) => updateField('lockType', e.target.value)}
                      className={selectCls}
                    >
                      {renderSelectOptions(lockOptions, order.lockType)}
                    </select>
                    {selectedLock && (
                      <div className="mt-1.5 flex items-center gap-2 px-2 py-1 rounded-lg bg-slate-50 border border-slate-200 text-[11px]">
                        {selectedLock.imageData ? (
                          <img
                            src={selectedLock.imageData}
                            alt={selectedLock.name}
                            className="w-7 h-7 rounded object-cover border border-slate-200 shrink-0"
                          />
                        ) : null}
                        <span className="text-slate-600 truncate">
                          المتوفر:{' '}
                          <strong
                            className={`font-mono-tabular ${
                              selectedLock.name !== 'بدون' && selectedLock.qty <= selectedLock.minAlert
                                ? 'text-rose-700'
                                : 'text-emerald-700'
                            }`}
                          >
                            {selectedLock.name === 'بدون' ? '—' : selectedLock.qty}
                          </strong>
                        </span>
                      </div>
                    )}
                  </>
                );
              })()}
            </div>
          </div>

          {/* Live Warehouse Material Deduction Preview */}
          {materialPlan.lines.length > 0 && (
            <div className="mt-3 p-2.5 rounded-lg bg-slate-50 border border-slate-200 text-xs">
              <div className="font-bold text-slate-700 mb-1">
                الخصم التلقائي المتوقع من المخزن عند الحفظ:
              </div>
              <div className="flex flex-wrap gap-x-3 gap-y-1 text-slate-600 font-mono-tabular">
                {materialPlan.lines.map((line) => (
                  <span key={line.itemName} className="inline-flex items-center gap-1">
                    <strong className="text-slate-900">{line.itemName}:</strong>
                    <span className="text-teal-700 font-bold">
                      {line.qty} {line.unit}
                    </span>
                    <span className="text-[11px] text-slate-400">({line.detail})</span>
                  </span>
                ))}
              </div>
            </div>
          )}
        </div>

        {/* Section 3: المالية والحسابات */}
        {canFinance && (
          <>
            <hr className="border-slate-200" />
            <div>
              <div className="flex flex-wrap items-center justify-between gap-2 mb-3">
                <h3 className="text-base font-bold text-slate-900">03. المالية والدفعات</h3>
                {isEditing && canPayments && onOpenPayments && (
                  <button
                    type="button"
                    onClick={onOpenPayments}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-emerald-800 bg-emerald-50 border border-emerald-200 rounded-lg hover:bg-emerald-100 transition-colors cursor-pointer"
                  >
                    <Banknote className="w-3.5 h-3.5" />
                    <span>
                      تسليم دفعات ({order.paymentLogs?.length ?? (order.depositInput > 0 ? 1 : 0)})
                    </span>
                  </button>
                )}
              </div>
              <div className="grid grid-cols-3 gap-2.5 mb-3">
                <div>
                  <label className={labelCls}>العملة</label>
                  <select
                    disabled={!canEdit}
                    value={order.currency}
                    onChange={(e) => updateField('currency', e.target.value as CurrencyType)}
                    className={selectCls}
                  >
                    <option value="IQD">د.ع (دينار)</option>
                    <option value="USD">$ (دولار)</option>
                  </select>
                </div>
                <div>
                  <label className={labelCls}>سعر الصرف (عند الدفع بالدينار فقط)</label>
                  <input
                    type="number"
                    min={1}
                    step="10"
                    disabled={order.currency === 'USD'}
                    readOnly={!canEdit || order.currency === 'USD'}
                    value={order.currency === 'USD' ? '' : order.exchangeRate}
                    placeholder={order.currency === 'USD' ? 'غير مطلوب للدولار' : '1500'}
                    onChange={(e) => handleNumberChange('exchangeRate', e.target.value)}
                    className={`${inputCls} font-mono-tabular disabled:bg-slate-100 disabled:text-slate-400`}
                  />
                </div>
                <div>
                  <label className={labelCls}>
                    العربون ({order.currency === 'IQD' ? 'د.ع' : '$'})
                  </label>
                  <input
                    type="number"
                    min={0}
                    readOnly={!canEdit || (order.paymentLogs?.length ?? 0) > 0}
                    value={order.depositInput}
                    onChange={(e) => handleNumberChange('depositInput', e.target.value)}
                    className={`${inputCls} font-mono-tabular ${!canEdit || (order.paymentLogs?.length ?? 0) > 0 ? 'bg-slate-50 text-slate-700' : ''}`}
                  />
                  {(order.paymentLogs?.length ?? 0) > 0 && (
                    <div className="text-[11px] text-emerald-700 font-semibold mt-1">
                      محتسب من {order.paymentLogs!.length} دفعة مسجلة
                    </div>
                  )}
                </div>
              </div>

              {/* 3 USD-only Financial Output Readouts */}
              <div className="grid grid-cols-3 border border-slate-200 rounded-lg bg-slate-50/70 divide-x divide-x-reverse divide-slate-200">
                <div className="p-2.5">
                  <div className="text-[11px] text-slate-500 mb-0.5">المبلغ الكلي ($)</div>
                  <div className="font-mono-tabular text-sm font-bold text-slate-900">
                    ${formatUsd(calc.totalUsd)}
                  </div>
                </div>
                <div className="p-2.5">
                  <div className="text-[11px] text-slate-500 mb-0.5">العربون / المدفوع ($)</div>
                  <div className="font-mono-tabular text-sm font-bold text-emerald-700">
                    ${formatUsd(calc.depositUsd)}
                  </div>
                </div>
                <div className="p-2.5">
                  <div className="text-[11px] text-slate-500 mb-0.5">المتبقي ($)</div>
                  <div className="font-mono-tabular text-sm font-bold text-rose-700">
                    ${formatUsd(calc.remainingUsd)}
                  </div>
                </div>
              </div>
            </div>
          </>
        )}

        <hr className="border-slate-200" />

        {/* Section 4: التصنيع والاستلام وصورة الباب */}
        <div>
          <h3 className="text-base font-bold text-slate-900 mb-3">04. التصنيع والاستلام والمرفقات</h3>

          <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5 mb-3">
            <div>
              <label className={labelCls}>ت. التصنيع</label>
              <input
                type="date"
                readOnly={!canEdit}
                value={order.manufacturingDate}
                onChange={(e) => updateField('manufacturingDate', e.target.value)}
                className={`${inputCls} font-mono-tabular`}
              />
            </div>
            <div>
              <label className={labelCls}>ت. التسليم</label>
              <input
                type="date"
                readOnly={!canEdit}
                value={order.deliveryDate}
                onChange={(e) => updateField('deliveryDate', e.target.value)}
                className={`${inputCls} font-mono-tabular`}
              />
            </div>
            <div>
              <label className={labelCls}>اسم المستلم</label>
              <input
                type="text"
                readOnly={!canEdit}
                value={order.receiverName}
                onChange={(e) => updateField('receiverName', e.target.value)}
                placeholder="اسم المستلم"
                className={inputCls}
              />
            </div>
            <div>
              <label className={labelCls}>حالة الاستلام</label>
              <select
                disabled={!canEdit}
                value={order.deliveryStatus}
                onChange={(e) => updateField('deliveryStatus', e.target.value as DeliveryStatus)}
                className={selectCls}
              >
                <option value="قيد التصنيع">قيد التصنيع</option>
                <option value="مستلم جزئياً">مستلم جزئياً</option>
                <option value="تم الاستلام">تم الاستلام</option>
              </select>
            </div>
          </div>

          {isEditing && (() => {
            const produced = getOrderProducedTotals(order);
            const delErr = validateOrderDelivery(order);
            return (
              <div
                className={`mb-3 px-3 py-2 rounded-lg border text-xs flex flex-wrap items-center justify-between gap-2 ${
                  delErr
                    ? 'bg-rose-50 border-rose-200 text-rose-800 font-bold'
                    : 'bg-slate-50 border-slate-200 text-slate-700'
                }`}
              >
                <span className="font-mono-tabular">
                  أبواب: مطلوب {order.doorsCount} · مصنّع {produced.doors} · مسلّم {order.deliveredDoors} | جراجيب: مطلوب {order.jarjoobaCount} · مصنّع {produced.jarjooba} · مسلّم {order.deliveredJarjooba} | كفرات: مطلوب {order.coversCount} · مصنّع {produced.covers} · مسلّم {order.deliveredCovers}
                </span>
                {delErr && <span className="text-rose-700">{delErr}</span>}
              </div>
            );
          })()}

          {isEditing && (order.sirajSold || isOrderPendingSiraj(order)) && (
            <div
              className={`mb-3 px-3 py-2 rounded-lg border flex flex-wrap items-center justify-between gap-2 text-xs ${
                order.sirajSold
                  ? 'bg-emerald-50 border-emerald-200 text-emerald-900'
                  : 'bg-rose-50 border-rose-200 text-rose-900'
              }`}
            >
              <div className="flex items-center gap-1.5 font-bold">
                <Receipt className="w-4 h-4 shrink-0" />
                <span>
                  {order.sirajSold
                    ? `تم البيع في برنامج السراج ✅${order.sirajInvoiceNo ? ` (فاتورة #${order.sirajInvoiceNo})` : ''}`
                    : '⚠️ تم استلام الطلب بالكامل — يجب بيع الفاتورة في برنامج السراج'}
                </span>
              </div>
              {canSiraj && onOpenSiraj && (
                <button
                  type="button"
                  onClick={onOpenSiraj}
                  className={`px-2.5 py-1 text-xs font-bold rounded-md cursor-pointer ${
                    order.sirajSold
                      ? 'text-emerald-800 bg-white border border-emerald-200 hover:bg-emerald-100'
                      : 'text-white bg-indigo-700 hover:bg-indigo-800'
                  }`}
                >
                  {order.sirajSold ? 'تعديل حالة السراج' : 'تأكيد البيع في السراج'}
                </button>
              )}
            </div>
          )}

          <div className="mb-3">
            <label className={labelCls}>تفاصيل أخرى</label>
            <textarea
              rows={2}
              readOnly={!canEdit}
              value={order.notes}
              onChange={(e) => updateField('notes', e.target.value)}
              placeholder="ملاحظات التصنيع أو التوصيل..."
              className="w-full px-2.5 py-2 text-sm bg-white border border-slate-200 rounded-lg text-slate-900 placeholder:text-slate-400 focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15 transition-colors resize-none"
            />
          </div>

          {/* Door Image Upload & Preview */}
          <div>
            <label className={labelCls}>صورة الباب</label>
            <input
              ref={fileInputRef}
              type="file"
              accept="image/*"
              onChange={handleImageUpload}
              className="hidden"
            />
            <div className="flex items-center gap-3 p-2.5 border border-slate-200 rounded-lg bg-slate-50/50">
              {order.doorImage ? (
                <div className="relative w-16 h-16 rounded-md overflow-hidden border border-slate-200 shrink-0 bg-white">
                  <img
                    src={order.doorImage}
                    alt="صورة الباب المختار"
                    referrerPolicy="no-referrer"
                    className="w-full h-full object-cover"
                  />
                </div>
              ) : (
                <div className="w-16 h-16 rounded-md border border-dashed border-slate-300 bg-white flex flex-col items-center justify-center text-slate-400 shrink-0">
                  <ImageIcon className="w-5 h-5" />
                </div>
              )}
              <div className="flex-1 min-w-0">
                <p className="text-xs font-medium text-slate-700 truncate">
                  {order.doorImage
                    ? availableWarehouseImg && order.doorImage === availableWarehouseImg.imageData
                      ? `صورة تلقائية من المخزن (${availableWarehouseImg.sourceName})`
                      : 'تم إرفاق صورة الباب بنجاح'
                    : 'لا توجد صورة مرفقة'}
                </p>
                <p className="text-[11px] text-slate-500 mt-0.5">
                  تظهر الصورة في الفاتورة وورقة طباعة الإنتاج
                </p>
                {canEdit && (
                  <div className="flex flex-wrap items-center gap-2 mt-2">
                    <button
                      type="button"
                      onClick={() => fileInputRef.current?.click()}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-teal-800 bg-teal-50 border border-teal-200 rounded-md hover:bg-teal-100 transition-colors whitespace-nowrap cursor-pointer"
                    >
                      <Upload className="w-3.5 h-3.5" />
                      <span>اختر صورة الباب</span>
                    </button>
                    {availableWarehouseImg && order.doorImage !== availableWarehouseImg.imageData && (
                      <button
                        type="button"
                        onClick={() => {
                          lastAutoImageRef.current = availableWarehouseImg.imageData;
                          updateField('doorImage', availableWarehouseImg.imageData);
                        }}
                        className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-sky-800 bg-sky-50 border border-sky-200 rounded-md hover:bg-sky-100 transition-colors whitespace-nowrap cursor-pointer"
                      >
                        <ImageIcon className="w-3.5 h-3.5" />
                        <span>صورة المخزن ({availableWarehouseImg.sourceName})</span>
                      </button>
                    )}
                    {order.doorImage && (
                      <button
                        type="button"
                        onClick={() => {
                          lastAutoImageRef.current = '';
                          updateField('doorImage', '');
                        }}
                        className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-rose-700 bg-white border border-slate-200 rounded-md hover:bg-rose-50 transition-colors whitespace-nowrap cursor-pointer"
                      >
                        <X className="w-3.5 h-3.5" />
                        <span>إزالة</span>
                      </button>
                    )}
                  </div>
                )}
              </div>
            </div>
          </div>
        </div>
      </div>

      {/* Action Buttons Footer */}
      <div className="px-4 py-3 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2">
        {canEdit ? (
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onSaveNew}
              className="inline-flex items-center gap-1.5 px-5 py-2.5 text-base font-bold text-white bg-teal-700 rounded-lg hover:bg-teal-800 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Save className="w-4 h-4" />
              <span>حفظ</span>
            </button>

            <button
              type="button"
              onClick={onUpdate}
              disabled={!isEditing}
              className={`inline-flex items-center gap-1.5 px-5 py-2.5 text-base font-bold rounded-lg border transition-colors whitespace-nowrap shrink-0 ${
                isEditing
                  ? 'text-amber-900 bg-amber-100 border-amber-300 hover:bg-amber-200 cursor-pointer'
                  : 'text-slate-400 bg-slate-100 border-slate-200 cursor-not-allowed'
              }`}
            >
              <RefreshCw className="w-4 h-4" />
              <span>تحديث</span>
            </button>

            <button
              type="button"
              onClick={() => {
                setConfirmDelete(false);
                onResetNew();
              }}
              className="inline-flex items-center gap-1.5 px-4 py-2.5 text-base font-semibold text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-100 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Plus className="w-4 h-4" />
              <span>إضافة</span>
            </button>
          </div>
        ) : (
          <div className="text-xs font-semibold text-slate-500">
            وضع القراءة فقط — استخدم قائمة كليك يمين أو تفاصيل الطلب لتنفيذ مهامك
          </div>
        )}

        {/* Inline Safe Delete Flow */}
        {isEditing && canDelete && (
          <div>
            {!confirmDelete ? (
              <button
                type="button"
                onClick={() => setConfirmDelete(true)}
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-rose-700 bg-white border border-rose-200 rounded-lg hover:bg-rose-50 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Trash2 className="w-3.5 h-3.5" />
                <span>حذف</span>
              </button>
            ) : (
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => {
                    setConfirmDelete(false);
                    onDelete();
                  }}
                  className="inline-flex items-center gap-1 px-2.5 py-2 text-xs font-semibold text-white bg-rose-600 rounded-lg hover:bg-rose-700 transition-colors whitespace-nowrap cursor-pointer"
                >
                  <Check className="w-3.5 h-3.5" />
                  <span>تأكيد الحذف</span>
                </button>
                <button
                  type="button"
                  onClick={() => setConfirmDelete(false)}
                  className="px-2.5 py-2 text-xs font-medium text-slate-600 bg-white border border-slate-200 rounded-lg hover:bg-slate-100 transition-colors whitespace-nowrap cursor-pointer"
                >
                  إلغاء
                </button>
              </div>
            )}
          </div>
        )}
      </div>
    </section>
  );
};
