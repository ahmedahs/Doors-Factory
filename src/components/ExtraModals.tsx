import React, { useEffect, useState } from 'react';
import {
  Check,
  Edit3,
  Eye,
  EyeOff,
  History,
  KeyRound,
  Lock,
  PackagePlus,
  Plus,
  RefreshCw,
  ShieldCheck,
  Trash2,
  UserCheck,
  UserPlus,
  Users,
  Wifi,
  WifiOff,
  X,
} from 'lucide-react';
import {
  ProductionStockItem,
  ProductionStockMovement,
  PublicUserAccount,
  UserPermissions,
  UserRole,
} from '../types';
import { api, UsersListResponse } from '../api/client';
import { PERMISSION_LABELS, ROLE_LABELS, ROLE_PRESETS } from '../utils/permissions';
import { PWAInstallButton } from './PWAInstallButton';

/* -------------------------------------------------------------------------- */
/* 1. AuthGate (First-Run Admin Setup & Login Screen — Mobile & Desktop RTL)  */
/* -------------------------------------------------------------------------- */

interface AuthGateProps {
  mode: 'bootstrap' | 'login';
  isOnline?: boolean;
  onAuthenticated: (token: string, user: PublicUserAccount) => void;
}

export const AuthGate: React.FC<AuthGateProps> = ({
  mode,
  isOnline = true,
  onAuthenticated,
}) => {
  const [username, setUsername] = useState('');
  const [fullName, setFullName] = useState('');
  const [password, setPassword] = useState('');
  const [showPass, setShowPass] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setError(null);
    const cleanUser = username.trim();
    if (!cleanUser || !password) {
      setError('يرجى إدخال اسم المستخدم وكلمة المرور.');
      return;
    }
    if (mode === 'bootstrap' && (cleanUser.length < 2 || password.length < 4)) {
      setError('اسم المستخدم (حرفان على الأقل) وكلمة المرور (4 أحرف على الأقل) مطلوبان.');
      return;
    }
    if (!isOnline) {
      setError('يجب الاتصال بالإنترنت لتسجيل الدخول لأول مرة والتحقق من صلاحيات الحساب.');
      return;
    }
    setLoading(true);
    try {
      const res =
        mode === 'bootstrap'
          ? await api.bootstrapAdmin({
              username: cleanUser,
              password,
              fullName: fullName.trim() || 'المدير العام',
            })
          : await api.login({ username: cleanUser, password });
      onAuthenticated(res.token, res.user);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'تعذّر تسجيل الدخول.');
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="min-h-screen bg-slate-100 flex flex-col items-center justify-center p-4 gap-3" dir="rtl">
      <div className="w-full max-w-md bg-white border border-slate-200 rounded-2xl shadow-lg overflow-hidden">
        <div className="bg-slate-900 text-white px-5 py-4 flex items-center justify-between gap-2">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="w-9 h-9 rounded-xl bg-teal-600 flex items-center justify-center shrink-0">
              {mode === 'bootstrap' ? (
                <ShieldCheck className="w-5 h-5 text-white" />
              ) : (
                <Lock className="w-5 h-5 text-white" />
              )}
            </div>
            <div className="min-w-0">
              <h1 className="text-base font-bold leading-tight truncate">عطاء الوارث · إدارة الأبواب</h1>
              <p className="text-xs text-slate-300 mt-0.5 truncate">
                {mode === 'bootstrap'
                  ? 'إعداد حساب المدير العام لأول مرة'
                  : 'تسجيل الدخول للموبايل والويب'}
              </p>
            </div>
          </div>
          <span
            className={`inline-flex items-center gap-1 px-2 py-1 rounded-lg text-[11px] font-bold shrink-0 ${
              isOnline
                ? 'bg-emerald-500/20 text-emerald-300 border border-emerald-500/30'
                : 'bg-amber-500/20 text-amber-200 border border-amber-500/30'
            }`}
          >
            {isOnline ? <Wifi className="w-3 h-3" /> : <WifiOff className="w-3 h-3" />}
            <span>{isOnline ? 'متصل' : 'أوفلاين'}</span>
          </span>
        </div>

        <form onSubmit={handleSubmit} className="p-6 space-y-4">
          {mode === 'bootstrap' && (
            <div className="p-3 rounded-xl bg-teal-50 border border-teal-200 text-xs text-teal-900 leading-relaxed">
              هذا هو التشغيل الأول للنظام على الخادم. قم بإنشاء حساب <strong>المدير العام</strong> الآن،
              ومن داخله يمكنك لاحقاً إنشاء حسابات أمين المخزن ومسؤول التسليم والإنتاج وتحديد صلاحياتهم.
            </div>
          )}

          {error && (
            <div
              role="alert"
              className="p-3 rounded-xl bg-rose-50 border border-rose-200 text-xs font-semibold text-rose-800"
            >
              {error}
            </div>
          )}

          {mode === 'bootstrap' && (
            <div>
              <label className="block text-xs font-bold text-slate-700 mb-1.5">الاسم الكامل</label>
              <input
                type="text"
                value={fullName}
                onChange={(e) => setFullName(e.target.value)}
                placeholder="مثال: المدير العام"
                className="w-full h-11 px-3 text-sm font-semibold bg-slate-50 border border-slate-300 rounded-xl focus:bg-white focus:outline-none focus:border-teal-600"
              />
            </div>
          )}

          <div>
            <label className="block text-xs font-bold text-slate-700 mb-1.5">اسم المستخدم</label>
            <input
              type="text"
              autoComplete="username"
              dir="ltr"
              value={username}
              onChange={(e) => setUsername(e.target.value)}
              placeholder="username"
              className="w-full h-11 px-3 text-sm font-mono-tabular font-semibold text-right bg-slate-50 border border-slate-300 rounded-xl focus:bg-white focus:outline-none focus:border-teal-600"
            />
          </div>

          <div>
            <label className="block text-xs font-bold text-slate-700 mb-1.5">كلمة المرور</label>
            <div className="relative">
              <input
                type={showPass ? 'text' : 'password'}
                autoComplete={mode === 'bootstrap' ? 'new-password' : 'current-password'}
                dir="ltr"
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                placeholder="••••••"
                className="w-full h-11 pl-10 pr-3 text-sm font-mono-tabular font-semibold text-right bg-slate-50 border border-slate-300 rounded-xl focus:bg-white focus:outline-none focus:border-teal-600"
              />
              <button
                type="button"
                onClick={() => setShowPass((v) => !v)}
                className="absolute left-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700 p-1 cursor-pointer"
                aria-label="إظهار أو إخفاء كلمة المرور"
              >
                {showPass ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
              </button>
            </div>
          </div>

          <button
            type="submit"
            disabled={loading}
            className="w-full h-11 rounded-xl bg-teal-700 hover:bg-teal-800 disabled:opacity-60 text-white text-sm font-bold flex items-center justify-center gap-2 transition-colors cursor-pointer"
          >
            {loading ? (
              <span>جاري التحقق...</span>
            ) : mode === 'bootstrap' ? (
              <>
                <ShieldCheck className="w-4 h-4" />
                <span>إنشاء حساب المدير والدخول</span>
              </>
            ) : (
              <>
                <KeyRound className="w-4 h-4" />
                <span>تسجيل الدخول</span>
              </>
            )}
          </button>

          <div className="pt-1 flex items-center justify-center">
            <PWAInstallButton />
          </div>
        </form>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 2. Production Stock Modal (الإنتاج المخزني — الفائض وحركاته)              */
/* -------------------------------------------------------------------------- */

interface ProductionStockModalProps {
  items: ProductionStockItem[];
  movements: ProductionStockMovement[];
  onAddStock?: (payload: {
    itemType: 'باب' | 'جرجوبة' | 'كفرات';
    measure: string;
    color: string;
    model: string;
    qty: number;
    sourceOrderNo: string;
    createdDate: string;
    notes?: string;
  }) => Promise<void>;
  onUseStock: (stockId: string, qty: number, targetOrderNo: string, notes: string) => Promise<void>;
  onAdjustStock: (stockId: string, qty: number, reason: string) => Promise<void>;
  onDeleteStock: (stockId: string, reason: string) => Promise<void>;
  onClose: () => void;
}

export const ProductionStockModal: React.FC<ProductionStockModalProps> = ({
  items,
  movements,
  onAddStock,
  onUseStock,
  onAdjustStock,
  onDeleteStock,
  onClose,
}) => {
  const [tab, setTab] = useState<'stock' | 'add' | 'history'>('stock');
  const [mType, setMType] = useState<'باب' | 'جرجوبة' | 'كفرات'>('باب');
  const [mMeasure, setMMeasure] = useState('');
  const [mColor, setMColor] = useState('');
  const [mModel, setMModel] = useState('');
  const [mQty, setMQty] = useState('1');
  const [mSource, setMSource] = useState('رصيد أول المدة');
  const [mDate, setMDate] = useState(new Date().toISOString().slice(0, 10));
  const [mNotes, setMNotes] = useState('');
  const [activeAction, setActiveAction] = useState<{
    id: string;
    mode: 'use' | 'adjust' | 'delete';
  } | null>(null);
  const [qtyInput, setQtyInput] = useState('1');
  const [targetOrderInput, setTargetOrderInput] = useState('');
  const [reasonInput, setReasonInput] = useState('');
  const [busy, setBusy] = useState(false);
  const [errMsg, setErrMsg] = useState<string | null>(null);

  const availableItems = items.filter((s) => s.qty > 0);
  const totalQty = availableItems.reduce((sum, s) => sum + (s.qty || 0), 0);

  const openAction = (item: ProductionStockItem, mode: 'use' | 'adjust' | 'delete') => {
    setErrMsg(null);
    setActiveAction({ id: item.id, mode });
    setQtyInput(mode === 'use' ? '1' : String(item.qty));
    setTargetOrderInput('');
    setReasonInput(mode === 'adjust' ? 'جرد فعلي' : mode === 'delete' ? 'إتلاف / تسوية' : '');
  };

  const handleConfirm = async (item: ProductionStockItem) => {
    if (!activeAction) return;
    setErrMsg(null);
    setBusy(true);
    try {
      if (activeAction.mode === 'use') {
        const q = Number(qtyInput);
        if (!targetOrderInput.trim() || !Number.isFinite(q) || q <= 0 || q > item.qty) {
          setErrMsg('يرجى إدخال رقم الطلب المستفيد وكمية متاحة صحيحة.');
          setBusy(false);
          return;
        }
        await onUseStock(item.id, Math.floor(q), targetOrderInput.trim(), reasonInput.trim());
      } else if (activeAction.mode === 'adjust') {
        const q = Number(qtyInput);
        if (!Number.isFinite(q) || q < 0) {
          setErrMsg('يرجى إدخال كمية جرد صحيحة.');
          setBusy(false);
          return;
        }
        await onAdjustStock(item.id, Math.floor(q), reasonInput.trim() || 'تعديل جرد');
      } else {
        await onDeleteStock(item.id, reasonInput.trim() || 'مسح من مخزون الفائض');
      }
      setActiveAction(null);
    } catch (err) {
      setErrMsg(err instanceof Error ? err.message : 'حدث خطأ أثناء تنفيذ العملية.');
    } finally {
      setBusy(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-3 sm:p-4"
      onClick={onClose}
    >
      <div
        className="bg-white border border-slate-200 rounded-2xl shadow-2xl w-full max-w-4xl max-h-[90vh] flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between bg-slate-50">
          <div>
            <h2 className="text-base font-bold text-slate-900">
              الإنتاج المخزني (الفائض بعد التسليم)
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              إجمالي القطع الفائضة المتوفرة:{' '}
              <strong className="font-mono-tabular text-teal-700">{totalQty}</strong> قطعة
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-400 hover:text-slate-700 rounded-lg hover:bg-slate-200/60 cursor-pointer"
            aria-label="إغلاق"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="px-5 pt-3 border-b border-slate-200 flex items-center gap-2 bg-white">
          <button
            type="button"
            onClick={() => setTab('stock')}
            className={`px-3 py-2 text-xs font-bold border-b-2 transition-colors cursor-pointer ${
              tab === 'stock'
                ? 'border-teal-700 text-teal-800'
                : 'border-transparent text-slate-500 hover:text-slate-800'
            }`}
          >
            المتوفر بالمخزون ({availableItems.length})
          </button>
          {onAddStock && (
            <button
              type="button"
              onClick={() => {
                setErrMsg(null);
                setTab('add');
              }}
              className={`inline-flex items-center gap-1 px-3 py-2 text-xs font-bold border-b-2 transition-colors cursor-pointer ${
                tab === 'add'
                  ? 'border-teal-700 text-teal-800'
                  : 'border-transparent text-slate-500 hover:text-slate-800'
              }`}
            >
              <Plus className="w-3.5 h-3.5" />
              <span>إدخال جديد</span>
            </button>
          )}
          <button
            type="button"
            onClick={() => setTab('history')}
            className={`inline-flex items-center gap-1.5 px-3 py-2 text-xs font-bold border-b-2 transition-colors cursor-pointer ${
              tab === 'history'
                ? 'border-teal-700 text-teal-800'
                : 'border-transparent text-slate-500 hover:text-slate-800'
            }`}
          >
            <History className="w-3.5 h-3.5" />
            <span>سجل الحركات ({movements.length})</span>
          </button>
        </div>

        <div className="p-5 overflow-y-auto flex-1 space-y-4">
          {errMsg && (
            <div className="p-3 rounded-lg bg-rose-50 border border-rose-200 text-xs font-semibold text-rose-800">
              {errMsg}
            </div>
          )}

          {tab === 'add' && onAddStock ? (
            <form
              onSubmit={async (e) => {
                e.preventDefault();
                setErrMsg(null);
                const q = Math.floor(Number(mQty));
                if (!Number.isFinite(q) || q <= 0) {
                  setErrMsg('يرجى إدخال عدد أكبر من صفر.');
                  return;
                }
                setBusy(true);
                try {
                  await onAddStock({
                    itemType: mType,
                    measure: mMeasure.trim(),
                    color: mColor.trim(),
                    model: mModel.trim(),
                    qty: q,
                    sourceOrderNo: mSource.trim() || 'إدخال يدوي',
                    createdDate: mDate || new Date().toISOString().slice(0, 10),
                    notes: mNotes.trim(),
                  });
                  setMMeasure('');
                  setMColor('');
                  setMModel('');
                  setMQty('1');
                  setMNotes('');
                  setTab('stock');
                } catch (err) {
                  setErrMsg(err instanceof Error ? err.message : 'تعذّر حفظ المخزون اليدوي.');
                } finally {
                  setBusy(false);
                }
              }}
              className="grid grid-cols-1 sm:grid-cols-2 gap-3 bg-slate-50 border border-slate-200 rounded-xl p-4"
            >
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">النوع</label>
                <select
                  value={mType}
                  onChange={(e) => setMType(e.target.value as 'باب' | 'جرجوبة' | 'كفرات')}
                  className="w-full h-10 px-2.5 text-xs bg-white border border-slate-200 rounded-lg font-semibold"
                >
                  <option value="باب">باب</option>
                  <option value="جرجوبة">جرجوبة</option>
                  <option value="كفرات">كفرات</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">العدد</label>
                <input
                  type="number"
                  min={1}
                  value={mQty}
                  onChange={(e) => setMQty(e.target.value)}
                  className="w-full h-10 px-2.5 text-xs font-mono-tabular bg-white border border-slate-200 rounded-lg font-bold"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">القياس</label>
                <input
                  type="text"
                  value={mMeasure}
                  onChange={(e) => setMMeasure(e.target.value)}
                  placeholder="مثال: 215×90"
                  className="w-full h-10 px-2.5 text-xs bg-white border border-slate-200 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">اللون</label>
                <input
                  type="text"
                  value={mColor}
                  onChange={(e) => setMColor(e.target.value)}
                  placeholder="مثال: جوزي / أبيض"
                  className="w-full h-10 px-2.5 text-xs bg-white border border-slate-200 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">الموديل (للأبواب)</label>
                <input
                  type="text"
                  value={mModel}
                  onChange={(e) => setMModel(e.target.value)}
                  placeholder="مثال: CNC-01"
                  className="w-full h-10 px-2.5 text-xs bg-white border border-slate-200 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">المصدر</label>
                <select
                  value={mSource}
                  onChange={(e) => setMSource(e.target.value)}
                  className="w-full h-10 px-2.5 text-xs bg-white border border-slate-200 rounded-lg font-semibold"
                >
                  <option value="رصيد أول المدة">رصيد أول المدة</option>
                  <option value="إنتاج مباشر للمخزن">إنتاج مباشر للمخزن</option>
                  <option value="إدخال يدوي">إدخال يدوي</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">تاريخ الدخول</label>
                <input
                  type="date"
                  value={mDate}
                  onChange={(e) => setMDate(e.target.value)}
                  className="w-full h-10 px-2.5 text-xs font-mono-tabular bg-white border border-slate-200 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">ملاحظات</label>
                <input
                  type="text"
                  value={mNotes}
                  onChange={(e) => setMNotes(e.target.value)}
                  placeholder="اختياري..."
                  className="w-full h-10 px-2.5 text-xs bg-white border border-slate-200 rounded-lg"
                />
              </div>
              <div className="sm:col-span-2 flex justify-end gap-2 pt-1">
                <button
                  type="button"
                  onClick={() => setTab('stock')}
                  className="px-4 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-200 rounded-lg cursor-pointer"
                >
                  إلغاء
                </button>
                <button
                  type="submit"
                  disabled={busy}
                  className="px-5 py-2 text-xs font-bold text-white bg-teal-700 rounded-lg hover:bg-teal-800 cursor-pointer disabled:opacity-60"
                >
                  {busy ? 'جاري الحفظ...' : 'حفظ للمخزون'}
                </button>
              </div>
            </form>
          ) : tab === 'stock' ? (
            availableItems.length === 0 ? (
              <div className="py-12 text-center text-xs text-slate-500">
                لا يوجد فائض إنتاج متاح في المخزون حالياً.
              </div>
            ) : (
              <div className="space-y-3">
                {availableItems.map((item) => {
                  const isEditingThis = activeAction?.id === item.id;
                  return (
                    <div
                      key={item.id}
                      className="border border-slate-200 rounded-xl p-3.5 bg-slate-50/40"
                    >
                      <div className="flex flex-wrap items-center justify-between gap-3">
                        <div className="space-y-1">
                          <div className="flex flex-wrap items-center gap-2">
                            <span className="px-2 py-0.5 text-xs font-bold rounded-md bg-teal-50 border border-teal-200 text-teal-800">
                              {item.itemType}
                            </span>
                            <span className="font-mono-tabular text-sm font-bold text-slate-900">
                              {item.qty} قطعة
                            </span>
                            {item.measure && (
                              <span className="text-xs font-mono-tabular text-slate-700 bg-white border border-slate-200 px-2 py-0.5 rounded">
                                القياس: {item.measure}
                              </span>
                            )}
                            {item.color && (
                              <span className="text-xs text-slate-700">اللون: {item.color}</span>
                            )}
                            {item.model && (
                              <span className="text-xs text-slate-700">الموديل: {item.model}</span>
                            )}
                          </div>
                          <div className="text-[11px] text-slate-500">
                            المصدر: طلب <strong className="font-mono-tabular">#{item.sourceOrderNo}</strong> ·{' '}
                            {item.createdDate} {item.notes ? `· ${item.notes}` : ''}
                          </div>
                        </div>

                        <div className="flex flex-wrap items-center gap-1.5">
                          <button
                            type="button"
                            onClick={() => openAction(item, 'use')}
                            className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-bold text-white bg-teal-700 rounded-lg hover:bg-teal-800 cursor-pointer"
                          >
                            <PackagePlus className="w-3.5 h-3.5" />
                            <span>استخدام لطلب</span>
                          </button>
                          <button
                            type="button"
                            onClick={() => openAction(item, 'adjust')}
                            className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-amber-900 bg-amber-50 border border-amber-200 rounded-lg hover:bg-amber-100 cursor-pointer"
                          >
                            <Edit3 className="w-3.5 h-3.5" />
                            <span>تعديل جرد</span>
                          </button>
                          <button
                            type="button"
                            onClick={() => openAction(item, 'delete')}
                            className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-rose-700 bg-white border border-rose-200 rounded-lg hover:bg-rose-50 cursor-pointer"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                            <span>مسح</span>
                          </button>
                        </div>
                      </div>

                      {isEditingThis && activeAction && (
                        <div className="mt-3 pt-3 border-t border-slate-200 grid grid-cols-1 sm:grid-cols-4 gap-2 items-end bg-white p-3 rounded-lg">
                          {activeAction.mode === 'use' && (
                            <>
                              <div>
                                <label className="block text-[11px] font-bold text-slate-600 mb-1">
                                  رقم الطلب المستفيد *
                                </label>
                                <input
                                  type="text"
                                  value={targetOrderInput}
                                  onChange={(e) => setTargetOrderInput(e.target.value)}
                                  placeholder="مثال: 432"
                                  className="w-full h-9 px-2.5 text-xs font-mono-tabular border border-slate-300 rounded-lg"
                                />
                              </div>
                              <div>
                                <label className="block text-[11px] font-bold text-slate-600 mb-1">
                                  الكمية المستخدمة (أقصاه {item.qty})
                                </label>
                                <input
                                  type="number"
                                  min={1}
                                  max={item.qty}
                                  value={qtyInput}
                                  onChange={(e) => setQtyInput(e.target.value)}
                                  className="w-full h-9 px-2.5 text-xs font-mono-tabular border border-slate-300 rounded-lg"
                                />
                              </div>
                            </>
                          )}
                          {activeAction.mode === 'adjust' && (
                            <div>
                              <label className="block text-[11px] font-bold text-slate-600 mb-1">
                                الكمية الجديدة بعد الجرد
                              </label>
                              <input
                                type="number"
                                min={0}
                                value={qtyInput}
                                onChange={(e) => setQtyInput(e.target.value)}
                                className="w-full h-9 px-2.5 text-xs font-mono-tabular border border-slate-300 rounded-lg"
                              />
                            </div>
                          )}
                          <div className={activeAction.mode === 'delete' ? 'sm:col-span-3' : ''}>
                            <label className="block text-[11px] font-bold text-slate-600 mb-1">
                              {activeAction.mode === 'delete' ? 'سبب المسح' : 'السبب / ملاحظة'}
                            </label>
                            <input
                              type="text"
                              value={reasonInput}
                              onChange={(e) => setReasonInput(e.target.value)}
                              className="w-full h-9 px-2.5 text-xs border border-slate-300 rounded-lg"
                            />
                          </div>
                          <div className="flex items-center gap-1.5">
                            <button
                              type="button"
                              disabled={busy}
                              onClick={() => handleConfirm(item)}
                              className={`flex-1 h-9 px-3 text-xs font-bold text-white rounded-lg cursor-pointer ${
                                activeAction.mode === 'delete'
                                  ? 'bg-rose-600 hover:bg-rose-700'
                                  : 'bg-teal-700 hover:bg-teal-800'
                              }`}
                            >
                              {busy ? '...' : activeAction.mode === 'delete' ? 'تأكيد المسح' : 'تنفيذ'}
                            </button>
                            <button
                              type="button"
                              onClick={() => setActiveAction(null)}
                              className="h-9 px-2.5 text-xs font-semibold text-slate-600 bg-slate-100 rounded-lg hover:bg-slate-200 cursor-pointer"
                            >
                              إلغاء
                            </button>
                          </div>
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
            )
          ) : movements.length === 0 ? (
            <div className="py-12 text-center text-xs text-slate-500">
              لا توجد حركات مسجلة في الإنتاج المخزني بعد.
            </div>
          ) : (
            <div className="border border-slate-200 rounded-xl overflow-hidden">
              <table className="w-full text-right text-xs border-collapse">
                <thead className="bg-slate-50 border-b border-slate-200 text-slate-700 font-bold">
                  <tr>
                    <th className="py-2.5 px-3">التاريخ</th>
                    <th className="py-2.5 px-3">الحركة</th>
                    <th className="py-2.5 px-3 text-center">الكمية</th>
                    <th className="py-2.5 px-3">رقم الطلب</th>
                    <th className="py-2.5 px-3">ملاحظات</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {movements.map((m) => (
                    <tr key={m.id} className="hover:bg-slate-50">
                      <td className="py-2 px-3 font-mono-tabular">{m.moveDate}</td>
                      <td className="py-2 px-3 font-semibold">{m.moveType}</td>
                      <td className="py-2 px-3 text-center font-mono-tabular font-bold">{m.qty}</td>
                      <td className="py-2 px-3 font-mono-tabular">
                        {m.refOrderNo ? `#${m.refOrderNo}` : '—'}
                      </td>
                      <td className="py-2 px-3 text-slate-600">{m.notes}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 3. Users & Permissions Admin Modal (إدارة الحسابات والصلاحيات)           */
/* -------------------------------------------------------------------------- */

interface UsersAdminModalProps {
  currentUserId: number;
  onClose: () => void;
  onNotify: (msg: string) => void;
  onSessionRefreshed?: (token: string, user: PublicUserAccount) => void;
}

export const UsersAdminModal: React.FC<UsersAdminModalProps> = ({
  currentUserId,
  onClose,
  onNotify,
  onSessionRefreshed,
}) => {
  const [data, setData] = useState<UsersListResponse>({ maxUsersLimit: 0, users: [] });
  const [limitInput, setLimitInput] = useState('0');
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);

  const [editingUserId, setEditingUserId] = useState<number | null>(null);
  const [showForm, setShowForm] = useState(false);
  const [confirmDeleteId, setConfirmDeleteId] = useState<number | null>(null);

  const [username, setUsername] = useState('');
  const [fullName, setFullName] = useState('');
  const [password, setPassword] = useState('');
  const [showPass, setShowPass] = useState(false);
  const [role, setRole] = useState<UserRole>('custom');
  const [permissions, setPermissions] = useState<UserPermissions>({ ...ROLE_PRESETS.delivery_prod });
  const [maxUsage, setMaxUsage] = useState('0');
  const [isActive, setIsActive] = useState(true);
  const [saving, setSaving] = useState(false);

  const loadUsers = async () => {
    setLoading(true);
    setError(null);
    try {
      const res = await api.getUsers();
      setData(res);
      setLimitInput(String(res.maxUsersLimit));
    } catch (err) {
      setError(err instanceof Error ? err.message : 'تعذّر جلب قائمة الحسابات.');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    void loadUsers();
  }, []);

  const startCreate = () => {
    setError(null);
    setEditingUserId(null);
    setUsername('');
    setFullName('');
    setPassword('');
    setShowPass(false);
    setRole('custom');
    setPermissions({ ...ROLE_PRESETS.custom });
    setMaxUsage('0');
    setIsActive(true);
    setShowForm(true);
  };

  const startEdit = (u: PublicUserAccount) => {
    setError(null);
    setEditingUserId(u.id);
    setUsername(u.username);
    setFullName(u.fullName);
    setPassword('');
    setShowPass(false);
    const normalizedRole: UserRole = u.role === 'admin' ? 'admin' : 'custom';
    setRole(normalizedRole);
    setPermissions(
      normalizedRole === 'admin' ? { ...ROLE_PRESETS.admin } : { ...u.permissions }
    );
    setMaxUsage(String(u.maxUsage));
    setIsActive(u.isActive);
    setShowForm(true);
  };

  const handleRoleChange = (nextRole: UserRole) => {
    const normalized: UserRole = nextRole === 'admin' ? 'admin' : 'custom';
    setRole(normalized);
    if (normalized === 'admin') {
      setPermissions({ ...ROLE_PRESETS.admin });
    }
  };

  const applyTemplatePreset = (presetKey: 'warehouse' | 'delivery_prod') => {
    setRole('custom');
    setPermissions({ ...ROLE_PRESETS[presetKey] });
  };

  const handleSaveLimit = async () => {
    const val = Math.max(0, Math.floor(Number(limitInput) || 0));
    try {
      const res = await api.setMaxUsersLimit(val);
      setData((prev) => ({ ...prev, maxUsersLimit: res.maxUsersLimit }));
      onNotify(
        res.maxUsersLimit === 0
          ? 'تم ضبط الحد الأقصى للحسابات: غير محدود'
          : `تم تحديث الحد الأقصى للحسابات إلى ${res.maxUsersLimit}`
      );
    } catch (err) {
      setError(err instanceof Error ? err.message : 'تعذّر حفظ الحد الأقصى.');
    }
  };

  const handleSaveUser = async (e: React.FormEvent) => {
    e.preventDefault();
    setError(null);
    const cleanUsername = username.trim();
    if (cleanUsername.length < 2) {
      setError('اسم المستخدم يجب أن يتكون من حرفين على الأقل.');
      return;
    }
    if (editingUserId === null && password.length < 4) {
      setError('كلمة المرور مطلوبة (4 أحرف على الأقل) للحساب الجديد.');
      return;
    }
    if (editingUserId !== null && password.trim().length > 0 && password.trim().length < 4) {
      setError('كلمة المرور الجديدة يجب أن تكون 4 أحرف على الأقل.');
      return;
    }

    const maxUseNum = Math.max(0, Math.floor(Number(maxUsage) || 0));
    setSaving(true);
    try {
      if (editingUserId === null) {
        await api.createUser({
          username: cleanUsername,
          password,
          fullName: fullName.trim() || cleanUsername,
          role,
          permissions,
          maxUsage: maxUseNum,
          isActive,
        });
        onNotify(`تم إنشاء حساب «${cleanUsername}» بنجاح`);
      } else {
        const res = await api.updateUser(editingUserId, {
          username: cleanUsername,
          fullName: fullName.trim() || cleanUsername,
          role,
          permissions,
          maxUsage: maxUseNum,
          isActive,
          password: password.trim() ? password : undefined,
        });
        if (res.token && onSessionRefreshed) {
          onSessionRefreshed(res.token, res.user);
        }
        onNotify(`تم حفظ تعديلات حساب «${res.user.username}»`);
      }
      setShowForm(false);
      await loadUsers();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'تعذّر حفظ الحساب.');
    } finally {
      setSaving(false);
    }
  };

  const handleResetUsage = async (u: PublicUserAccount) => {
    try {
      await api.resetUserUsage(u.id);
      onNotify(`تم تصفير عداد الاستخدام لحساب «${u.username}»`);
      await loadUsers();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'تعذّر تصفير العداد.');
    }
  };

  const handleDeleteUser = async (id: number) => {
    try {
      await api.deleteUser(id);
      setConfirmDeleteId(null);
      if (editingUserId === id) setShowForm(false);
      onNotify('تم حذف الحساب بنجاح');
      await loadUsers();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'تعذّر حذف الحساب.');
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-2.5 sm:p-4"
      onClick={onClose}
    >
      <div
        className="bg-white border border-slate-200 rounded-2xl shadow-2xl w-full max-w-5xl max-h-[92vh] flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="px-4 sm:px-5 py-3.5 border-b border-slate-200 flex items-center justify-between bg-slate-50">
          <div className="flex items-center gap-2.5">
            <Users className="w-5 h-5 text-teal-700 shrink-0" />
            <div>
              <h2 className="text-sm sm:text-base font-bold text-slate-900">إدارة حسابات المستخدمين</h2>
              <p className="text-[11px] text-slate-500">
                إنشاء حساب جديد أو تعديل الاسم ورمز الدخول والصلاحيات وحد الاستخدام
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-2 text-slate-400 hover:text-slate-700 rounded-lg hover:bg-slate-200/60 cursor-pointer"
            aria-label="إغلاق"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="p-3.5 sm:p-5 overflow-y-auto flex-1 space-y-4">
          {error && (
            <div className="p-3 rounded-xl bg-rose-50 border border-rose-200 text-xs font-semibold text-rose-800">
              {error}
            </div>
          )}

          {/* Single Unified Top Toolbar */}
          <div className="flex flex-wrap items-center justify-between gap-2.5 p-3 rounded-xl bg-slate-50 border border-slate-200">
            <div className="flex flex-wrap items-center gap-2 text-xs">
              <span className="font-bold text-slate-700">العدد الأقصى:</span>
              <input
                type="number"
                min={0}
                value={limitInput}
                onChange={(e) => setLimitInput(e.target.value)}
                aria-label="الحد الأقصى للحسابات"
                className="w-16 h-9 px-2 font-mono-tabular font-bold text-center bg-white border border-slate-300 rounded-lg"
              />
              <button
                type="button"
                onClick={handleSaveLimit}
                className="h-9 px-3 font-bold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-100 cursor-pointer"
              >
                حفظ الحد
              </button>
              <span className="text-[11px] text-slate-500 font-mono-tabular">
                ({data.users.length}
                {data.maxUsersLimit > 0 ? ` / ${data.maxUsersLimit}` : ' / مفتوح'})
              </span>
            </div>

            {!showForm && (
              <button
                type="button"
                onClick={startCreate}
                className="inline-flex items-center gap-1.5 h-10 px-4 text-xs font-bold text-white bg-teal-700 rounded-lg hover:bg-teal-800 cursor-pointer"
              >
                <UserPlus className="w-4 h-4" />
                <span>إنشاء حساب جديد</span>
              </button>
            )}
          </div>

          {/* Single Unified Create / Edit Form (no duplicate close buttons) */}
          {showForm && (
            <form
              onSubmit={handleSaveUser}
              className="border border-teal-200 bg-teal-50/30 rounded-xl p-4 space-y-3.5"
            >
              <div className="flex items-center justify-between border-b border-teal-100 pb-2">
                <h3 className="text-sm font-bold text-slate-900 flex items-center gap-2">
                  {editingUserId === null ? (
                    <>
                      <UserPlus className="w-4 h-4 text-teal-700" />
                      <span>إنشاء حساب جديد</span>
                    </>
                  ) : (
                    <>
                      <Edit3 className="w-4 h-4 text-teal-700" />
                      <span>تعديل بيانات الحساب</span>
                    </>
                  )}
                </h3>
                <span className="text-[11px] text-slate-500">
                  {editingUserId !== null
                    ? 'يمكنك تعديل اسم الدخول ورمز المرور والصلاحيات بحرية'
                    : 'املأ الحقول لإنشاء الحساب'}
                </span>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3">
                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">اسم الدخول *</label>
                  <input
                    type="text"
                    dir="ltr"
                    value={username}
                    onChange={(e) => setUsername(e.target.value)}
                    placeholder="warehouse1"
                    className="w-full h-11 px-3 text-xs font-mono-tabular text-right bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-teal-600"
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">الاسم الظاهر</label>
                  <input
                    type="text"
                    value={fullName}
                    onChange={(e) => setFullName(e.target.value)}
                    placeholder="أمين المخزن"
                    className="w-full h-11 px-3 text-xs bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-teal-600"
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">
                    {editingUserId === null ? 'رمز الدخول *' : 'رمز دخول جديد (اختياري)'}
                  </label>
                  <div className="relative">
                    <input
                      type={showPass ? 'text' : 'password'}
                      dir="ltr"
                      value={password}
                      onChange={(e) => setPassword(e.target.value)}
                      placeholder={editingUserId === null ? '4 أحرف فأكثر' : 'اتركه فارغاً للإبقاء'}
                      className="w-full h-11 pl-9 pr-3 text-xs font-mono-tabular text-right bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-teal-600"
                    />
                    <button
                      type="button"
                      onClick={() => setShowPass((v) => !v)}
                      className="absolute left-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700 p-1 cursor-pointer"
                      aria-label="إظهار الرمز"
                    >
                      {showPass ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                    </button>
                  </div>
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">نوع الحساب</label>
                  <select
                    value={role === 'admin' ? 'admin' : 'custom'}
                    onChange={(e) => handleRoleChange(e.target.value as UserRole)}
                    className="w-full h-11 px-2.5 text-xs bg-white border border-slate-300 rounded-lg font-semibold focus:outline-none focus:border-teal-600"
                  >
                    <option value="custom">{ROLE_LABELS.custom}</option>
                    <option value="admin">{ROLE_LABELS.admin}</option>
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">
                    حد الاستخدام (0 = مفتوح)
                  </label>
                  <input
                    type="number"
                    min={0}
                    value={maxUsage}
                    onChange={(e) => setMaxUsage(e.target.value)}
                    className="w-full h-11 px-3 text-xs font-mono-tabular bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-teal-600"
                  />
                </div>
              </div>

              <div>
                <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
                  <div className="text-xs font-bold text-slate-700">
                    الصلاحيات {role === 'admin' ? '(حساب المدير يملك كافة الصلاحيات تلقائياً)' : '(يحددها المدير بحرية)'}:
                  </div>
                  {role !== 'admin' && (
                    <div className="flex flex-wrap items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() => applyTemplatePreset('delivery_prod')}
                        className="px-2.5 py-1 text-[11px] font-semibold bg-white border border-slate-300 text-slate-700 rounded-lg hover:bg-slate-100 cursor-pointer"
                      >
                        تعبئة سريعة: تسليم وإنتاج
                      </button>
                      <button
                        type="button"
                        onClick={() => applyTemplatePreset('warehouse')}
                        className="px-2.5 py-1 text-[11px] font-semibold bg-white border border-slate-300 text-slate-700 rounded-lg hover:bg-slate-100 cursor-pointer"
                      >
                        تعبئة سريعة: أمين مخزن
                      </button>
                    </div>
                  )}
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2">
                  {PERMISSION_LABELS.map((p) => (
                    <label
                      key={p.key}
                      className="flex items-center gap-2.5 px-3 py-2.5 bg-white border border-slate-200 rounded-lg text-xs cursor-pointer select-none min-h-11"
                    >
                      <input
                        type="checkbox"
                        disabled={role === 'admin'}
                        checked={role === 'admin' ? true : Boolean(permissions[p.key])}
                        onChange={(e) =>
                          setPermissions((prev) => ({ ...prev, [p.key]: e.target.checked }))
                        }
                        className="w-4 h-4 accent-teal-700"
                      />
                      <span className="text-slate-800">{p.label}</span>
                    </label>
                  ))}
                </div>
              </div>

              <div className="flex flex-wrap items-center justify-between gap-3 pt-2 border-t border-teal-100">
                <label className="inline-flex items-center gap-2 text-xs font-bold text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={isActive}
                    onChange={(e) => setIsActive(e.target.checked)}
                    className="w-4 h-4 accent-teal-700"
                  />
                  <span>الحساب فعّال ومسموح له بالدخول</span>
                </label>

                <div className="flex items-center gap-2">
                  <button
                    type="submit"
                    disabled={saving}
                    className="inline-flex items-center gap-1.5 h-10 px-5 text-xs font-bold text-white bg-teal-700 rounded-lg hover:bg-teal-800 cursor-pointer"
                  >
                    {editingUserId === null ? <Plus className="w-4 h-4" /> : <Check className="w-4 h-4" />}
                    <span>
                      {saving
                        ? 'جاري الحفظ...'
                        : editingUserId === null
                        ? 'إنشاء الحساب'
                        : 'حفظ التعديلات'}
                    </span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setShowForm(false)}
                    className="h-10 px-4 text-xs font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-100 cursor-pointer"
                  >
                    إلغاء
                  </button>
                </div>
              </div>
            </form>
          )}

          {loading ? (
            <div className="py-10 text-center text-xs text-slate-500">جاري تحميل الحسابات...</div>
          ) : (
            <>
              {/* Mobile Cards (< md) */}
              <div className="space-y-2.5 md:hidden">
                {data.users.map((u) => (
                  <div
                    key={u.id}
                    className="border border-slate-200 rounded-xl p-3 bg-white space-y-2.5"
                  >
                    <div className="flex items-start justify-between gap-2">
                      <div>
                        <div className="font-mono-tabular font-bold text-sm text-slate-900">
                          {u.username}
                          {u.id === currentUserId && (
                            <span className="mr-1.5 px-1.5 py-0.5 text-[10px] rounded bg-teal-100 text-teal-800">
                              أنت
                            </span>
                          )}
                        </div>
                        <div className="text-xs text-slate-600 mt-0.5">
                          {u.fullName} · {ROLE_LABELS[u.role]}
                        </div>
                      </div>
                      <span
                        className={`inline-flex items-center gap-1 px-2 py-0.5 rounded text-[11px] font-bold shrink-0 ${
                          u.isActive
                            ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                            : 'bg-rose-50 text-rose-700 border border-rose-200'
                        }`}
                      >
                        <UserCheck className="w-3 h-3" />
                        <span>{u.isActive ? 'فعال' : 'معطل'}</span>
                      </span>
                    </div>

                    <div className="flex items-center justify-between text-[11px] text-slate-500 font-mono-tabular">
                      <span>
                        الاستخدام: {u.usageCount} / {u.maxUsage > 0 ? u.maxUsage : '∞'}
                      </span>
                      <span>{u.lastLogin || 'لم يدخل بعد'}</span>
                    </div>

                    <div className="flex items-center gap-2 pt-1 border-t border-slate-100">
                      <button
                        type="button"
                        onClick={() => startEdit(u)}
                        className="flex-1 h-10 inline-flex items-center justify-center gap-1.5 text-xs font-bold text-teal-800 bg-teal-50 border border-teal-200 rounded-lg cursor-pointer"
                      >
                        <Edit3 className="w-3.5 h-3.5" />
                        <span>تعديل</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => handleResetUsage(u)}
                        className="h-10 px-3 inline-flex items-center justify-center gap-1 text-xs font-semibold text-slate-700 bg-slate-50 border border-slate-200 rounded-lg cursor-pointer"
                      >
                        <RefreshCw className="w-3.5 h-3.5" />
                        <span>تصفير</span>
                      </button>
                      {u.id !== currentUserId &&
                        (confirmDeleteId === u.id ? (
                          <button
                            type="button"
                            onClick={() => handleDeleteUser(u.id)}
                            className="h-10 px-3 inline-flex items-center gap-1 text-xs font-bold text-white bg-rose-600 rounded-lg cursor-pointer"
                          >
                            <Check className="w-3.5 h-3.5" />
                            <span>تأكيد</span>
                          </button>
                        ) : (
                          <button
                            type="button"
                            onClick={() => setConfirmDeleteId(u.id)}
                            className="h-10 px-3 inline-flex items-center justify-center text-rose-600 bg-white border border-rose-200 rounded-lg cursor-pointer"
                            aria-label="حذف"
                          >
                            <Trash2 className="w-4 h-4" />
                          </button>
                        ))}
                    </div>
                  </div>
                ))}
              </div>

              {/* Desktop Table (>= md) */}
              <div className="hidden md:block border border-slate-200 rounded-xl overflow-x-auto">
                <table className="w-full text-right text-xs border-collapse">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-700 font-bold">
                    <tr>
                      <th className="py-3 px-3">اسم الدخول</th>
                      <th className="py-3 px-3">الاسم الظاهر</th>
                      <th className="py-3 px-3">الدور</th>
                      <th className="py-3 px-3 text-center">الاستخدام</th>
                      <th className="py-3 px-3 text-center">الحالة</th>
                      <th className="py-3 px-3">آخر دخول</th>
                      <th className="py-3 px-3 text-center">إجراءات</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {data.users.map((u) => (
                      <tr key={u.id} className="hover:bg-slate-50">
                        <td className="py-2.5 px-3 font-mono-tabular font-bold text-slate-900">
                          {u.username}
                          {u.id === currentUserId && (
                            <span className="mr-1.5 px-1.5 py-0.5 text-[10px] rounded bg-teal-100 text-teal-800">
                              أنت
                            </span>
                          )}
                        </td>
                        <td className="py-2.5 px-3 font-semibold text-slate-800">{u.fullName}</td>
                        <td className="py-2.5 px-3 text-slate-700">{ROLE_LABELS[u.role]}</td>
                        <td className="py-2.5 px-3 text-center font-mono-tabular font-semibold">
                          {u.usageCount} / {u.maxUsage > 0 ? u.maxUsage : '∞'}
                        </td>
                        <td className="py-2.5 px-3 text-center">
                          <span
                            className={`inline-flex items-center gap-1 px-2 py-0.5 rounded text-[11px] font-bold ${
                              u.isActive
                                ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                                : 'bg-rose-50 text-rose-700 border border-rose-200'
                            }`}
                          >
                            <UserCheck className="w-3 h-3" />
                            <span>{u.isActive ? 'فعال' : 'معطل'}</span>
                          </span>
                        </td>
                        <td className="py-2.5 px-3 font-mono-tabular text-slate-500">
                          {u.lastLogin || 'لم يدخل بعد'}
                        </td>
                        <td className="py-2.5 px-3">
                          <div className="flex items-center justify-center gap-1.5">
                            <button
                              type="button"
                              onClick={() => startEdit(u)}
                              className="px-2.5 py-1 text-[11px] font-semibold text-slate-700 bg-white border border-slate-200 rounded hover:bg-slate-100 cursor-pointer"
                            >
                              تعديل
                            </button>
                            <button
                              type="button"
                              onClick={() => handleResetUsage(u)}
                              title="تصفير عداد مرات الاستخدام"
                              className="p-1.5 text-slate-600 bg-white border border-slate-200 rounded hover:bg-slate-100 cursor-pointer"
                            >
                              <RefreshCw className="w-3.5 h-3.5" />
                            </button>
                            {u.id !== currentUserId &&
                              (confirmDeleteId === u.id ? (
                                <button
                                  type="button"
                                  onClick={() => handleDeleteUser(u.id)}
                                  className="inline-flex items-center gap-0.5 px-2 py-1 text-[11px] font-bold text-white bg-rose-600 rounded hover:bg-rose-700 cursor-pointer"
                                >
                                  <Check className="w-3 h-3" />
                                  <span>تأكيد</span>
                                </button>
                              ) : (
                                <button
                                  type="button"
                                  onClick={() => setConfirmDeleteId(u.id)}
                                  className="p-1.5 text-rose-600 bg-white border border-rose-200 rounded hover:bg-rose-50 cursor-pointer"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                </button>
                              ))}
                          </div>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </>
          )}
        </div>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 5. Local-Only Avatar Helpers & User Profile Modal (Display Name + PW)      */
/* -------------------------------------------------------------------------- */

const LOCAL_AVATAR_PREFIX = 'door_local_avatar_';

export function getLocalUserAvatar(username?: string): string {
  if (!username) return '';
  try {
    return localStorage.getItem(`${LOCAL_AVATAR_PREFIX}${username.trim().toLowerCase()}`) || '';
  } catch {
    return '';
  }
}

export function setLocalUserAvatar(username: string, dataUrl: string): void {
  try {
    const key = `${LOCAL_AVATAR_PREFIX}${username.trim().toLowerCase()}`;
    if (dataUrl) localStorage.setItem(key, dataUrl);
    else localStorage.removeItem(key);
  } catch {
    // ignore quota errors gracefully
  }
}

async function compressAvatarToDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const img = new Image();
      img.onload = () => {
        const size = 128;
        const canvas = document.createElement('canvas');
        canvas.width = size;
        canvas.height = size;
        const ctx = canvas.getContext('2d');
        if (!ctx) return reject(new Error('تعذّرت معالجة الصورة'));
        const scale = Math.max(size / img.width, size / img.height);
        const w = img.width * scale;
        const h = img.height * scale;
        ctx.drawImage(img, (size - w) / 2, (size - h) / 2, w, h);
        resolve(canvas.toDataURL('image/jpeg', 0.8));
      };
      img.onerror = () => reject(new Error('ملف الصورة غير صالح'));
      img.src = String(reader.result || '');
    };
    reader.onerror = () => reject(new Error('تعذّرت قراءة الصورة'));
    reader.readAsDataURL(file);
  });
}

interface UserProfileModalProps {
  user: PublicUserAccount;
  onUpdated: (user: PublicUserAccount, token?: string) => void;
  onAvatarChanged: (dataUrl: string) => void;
  onClose: () => void;
}

export const UserProfileModal: React.FC<UserProfileModalProps> = ({
  user,
  onUpdated,
  onAvatarChanged,
  onClose,
}) => {
  const [fullName, setFullName] = useState(user.fullName || user.username);
  const [avatar, setAvatar] = useState(() => getLocalUserAvatar(user.username));
  const [currentPassword, setCurrentPassword] = useState('');
  const [newPassword, setNewPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [busy, setBusy] = useState(false);
  const [errMsg, setErrMsg] = useState<string | null>(null);

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const dataUrl = await compressAvatarToDataUrl(file);
      setLocalUserAvatar(user.username, dataUrl);
      setAvatar(dataUrl);
      onAvatarChanged(dataUrl);
    } catch (err) {
      setErrMsg(err instanceof Error ? err.message : 'تعذّر حفظ الصورة');
    }
  };

  const handleRemoveAvatar = () => {
    setLocalUserAvatar(user.username, '');
    setAvatar('');
    onAvatarChanged('');
  };

  const handleSave = async (e: React.FormEvent) => {
    e.preventDefault();
    setErrMsg(null);
    if (newPassword && newPassword !== confirmPassword) {
      setErrMsg('كلمتا المرور الجديدتان غير متطابقتين.');
      return;
    }
    if (newPassword && newPassword.length < 4) {
      setErrMsg('كلمة المرور الجديدة يجب أن تكون 4 أحرف على الأقل.');
      return;
    }
    setBusy(true);
    try {
      const res = await api.updateOwnProfile({
        fullName: fullName.trim() || user.username,
        currentPassword: newPassword ? currentPassword : '',
        newPassword: newPassword || '',
      });
      onUpdated(res.user, res.token);
      onClose();
    } catch (err) {
      setErrMsg(err instanceof Error ? err.message : 'تعذّر حفظ بيانات الحساب.');
    } finally {
      setBusy(false);
    }
  };

  const initial = (fullName || user.username || 'م').trim().slice(0, 1).toUpperCase();

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-3"
      onClick={onClose}
    >
      <div
        className="bg-white border border-slate-200 rounded-2xl shadow-2xl w-full max-w-md overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between">
          <h2 className="text-sm font-bold text-slate-900">حسابي — الاسم والصورة وكلمة المرور</h2>
          <button
            type="button"
            onClick={onClose}
            className="p-1 text-slate-400 hover:text-slate-700 rounded-lg cursor-pointer"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <form onSubmit={handleSave} className="p-5 space-y-4">
          {errMsg && (
            <div className="p-2.5 rounded-lg bg-rose-50 border border-rose-200 text-xs font-semibold text-rose-800">
              {errMsg}
            </div>
          )}

          <div className="flex items-center gap-4">
            <div className="w-16 h-16 rounded-full overflow-hidden bg-teal-700 text-white flex items-center justify-center text-xl font-bold shrink-0 border-2 border-teal-100">
              {avatar ? (
                <img src={avatar} alt={fullName} className="w-full h-full object-cover" />
              ) : (
                initial
              )}
            </div>
            <div className="space-y-1.5 flex-1">
              <label className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-teal-800 bg-teal-50 border border-teal-200 rounded-lg hover:bg-teal-100 cursor-pointer">
                <input type="file" accept="image/*" onChange={handleFileChange} className="hidden" />
                <span>اختيار صورة (محلية)</span>
              </label>
              {avatar && (
                <button
                  type="button"
                  onClick={handleRemoveAvatar}
                  className="block text-[11px] font-semibold text-rose-600 hover:underline cursor-pointer"
                >
                  إزالة الصورة
                </button>
              )}
              <p className="text-[10.5px] text-slate-400">
                تُحفظ الصورة على هذا الجهاز فقط ولا تُرفع للسيرفر.
              </p>
            </div>
          </div>

          <div className="space-y-2.5">
            <div>
              <label className="block text-[11px] font-bold text-slate-500 mb-1">
                اسم الدخول (يتغير من طرف المدير فقط)
              </label>
              <input
                type="text"
                readOnly
                value={user.username}
                className="w-full h-9 px-3 text-xs font-mono-tabular bg-slate-100 border border-slate-200 rounded-lg text-slate-500"
              />
            </div>
            <div>
              <label className="block text-[11px] font-bold text-slate-700 mb-1">الاسم الظاهر</label>
              <input
                type="text"
                value={fullName}
                onChange={(e) => setFullName(e.target.value)}
                className="w-full h-9 px-3 text-xs font-semibold bg-white border border-slate-200 rounded-lg focus:outline-none focus:border-teal-600"
              />
            </div>
            <div>
              <label className="block text-[11px] font-bold text-slate-700 mb-1">
                كلمة المرور الحالية (عند التغيير فقط)
              </label>
              <input
                type="password"
                value={currentPassword}
                onChange={(e) => setCurrentPassword(e.target.value)}
                placeholder="اختياري..."
                className="w-full h-9 px-3 text-xs bg-white border border-slate-200 rounded-lg focus:outline-none focus:border-teal-600"
              />
            </div>
            <div className="grid grid-cols-2 gap-2">
              <div>
                <label className="block text-[11px] font-bold text-slate-700 mb-1">
                  كلمة المرور الجديدة
                </label>
                <input
                  type="password"
                  value={newPassword}
                  onChange={(e) => setNewPassword(e.target.value)}
                  placeholder="4 أحرف+"
                  className="w-full h-9 px-3 text-xs bg-white border border-slate-200 rounded-lg focus:outline-none focus:border-teal-600"
                />
              </div>
              <div>
                <label className="block text-[11px] font-bold text-slate-700 mb-1">تأكيد الجديدة</label>
                <input
                  type="password"
                  value={confirmPassword}
                  onChange={(e) => setConfirmPassword(e.target.value)}
                  placeholder="أعد الكتابة"
                  className="w-full h-9 px-3 text-xs bg-white border border-slate-200 rounded-lg focus:outline-none focus:border-teal-600"
                />
              </div>
            </div>
          </div>

          <div className="flex justify-end gap-2 pt-2">
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-200 rounded-lg cursor-pointer"
            >
              إلغاء
            </button>
            <button
              type="submit"
              disabled={busy}
              className="px-5 py-2 text-xs font-bold text-white bg-teal-700 rounded-lg hover:bg-teal-800 cursor-pointer disabled:opacity-60"
            >
              {busy ? 'جاري الحفظ...' : 'حفظ التعديلات'}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};

