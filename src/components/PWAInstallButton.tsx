import React, { useState } from 'react';
import { Download, PlusSquare, Share, Smartphone, X } from 'lucide-react';
import { usePWAInstall } from '../hooks/usePWAInstall';

interface PWAInstallButtonProps {
  compact?: boolean;
}

export const PWAInstallButton: React.FC<PWAInstallButtonProps> = ({ compact = false }) => {
  const { isInstalled, isIOS, canPromptNative, installApp } = usePWAInstall();
  const [showIosGuide, setShowIosGuide] = useState(false);

  if (isInstalled) return null;
  if (!canPromptNative && !isIOS) return null;

  const handleClick = () => {
    if (canPromptNative) {
      void installApp();
    } else if (isIOS) {
      setShowIosGuide(true);
    }
  };

  return (
    <>
      <button
        type="button"
        onClick={handleClick}
        title="تثبيت التطبيق على الهاتف أو سطح المكتب"
        className={`inline-flex items-center justify-center gap-1.5 font-bold text-teal-800 bg-teal-50 border border-teal-200 hover:bg-teal-100 rounded-lg transition-colors cursor-pointer whitespace-nowrap shrink-0 ${
          compact ? 'h-9 px-2.5 text-xs' : 'h-10 px-3 text-xs'
        }`}
      >
        <Download className="w-3.5 h-3.5 shrink-0" />
        <span>{compact ? 'تثبيت' : 'تثبيت التطبيق'}</span>
      </button>

      {showIosGuide && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-xs flex items-end sm:items-center justify-center p-3"
          dir="rtl"
          onClick={() => setShowIosGuide(false)}
        >
          <div
            className="w-full max-w-sm bg-white border border-slate-200 rounded-2xl shadow-2xl overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-4 py-3 bg-slate-900 text-white flex items-center justify-between">
              <div className="flex items-center gap-2">
                <Smartphone className="w-4 h-4 text-teal-400" />
                <span className="text-sm font-bold">تثبيت على الآيفون / الآيباد</span>
              </div>
              <button
                type="button"
                onClick={() => setShowIosGuide(false)}
                className="p-1 text-slate-400 hover:text-white cursor-pointer"
                aria-label="إغلاق"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-4 space-y-3 text-xs text-slate-700 leading-relaxed">
              <p className="font-semibold text-slate-900">
                لتثبيت نظام عطاء الوارث كتطبيق يعمل بملء الشاشة وحتى عند انقطاع النت:
              </p>
              <div className="flex items-start gap-2.5 p-2.5 rounded-xl bg-slate-50 border border-slate-200">
                <Share className="w-4 h-4 text-sky-600 shrink-0 mt-0.5" />
                <span>
                  1. اضغط على زر <strong>المشاركة (Share)</strong> في أسفل أو أعلى متصفح Safari.
                </span>
              </div>
              <div className="flex items-start gap-2.5 p-2.5 rounded-xl bg-slate-50 border border-slate-200">
                <PlusSquare className="w-4 h-4 text-teal-700 shrink-0 mt-0.5" />
                <span>
                  2. اختر <strong>إضافة إلى الشاشة الرئيسية (Add to Home Screen)</strong> ثم اضغط{' '}
                  <strong>إضافة</strong>.
                </span>
              </div>
              <button
                type="button"
                onClick={() => setShowIosGuide(false)}
                className="w-full h-11 rounded-xl bg-teal-700 hover:bg-teal-800 text-white font-bold text-xs cursor-pointer"
              >
                فهمت، إغلاق
              </button>
            </div>
          </div>
        </div>
      )}
    </>
  );
};
