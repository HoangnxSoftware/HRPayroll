import React from 'react';
import { AlertTriangle, Check, X } from 'lucide-react';

interface PeriodOverlapAlertProps {
  title?: string;
  message: string;
  details?: string[];
  showConfirmPrompt?: boolean;
  onConfirmSave?: () => void;
  onCancelConfirm?: () => void;
  className?: string;
}

export const PeriodOverlapAlert: React.FC<PeriodOverlapAlertProps> = ({
  title = 'Cảnh báo trùng thời gian giữa các giai đoạn',
  message,
  details = [],
  showConfirmPrompt = false,
  onConfirmSave,
  onCancelConfirm,
  className = ''
}) => {
  return (
    <div
      className={`p-3 rounded-xl border text-xs flex flex-col gap-2 animate-in fade-in ${
        showConfirmPrompt
          ? 'bg-rose-50 border-rose-300 text-rose-950'
          : 'bg-amber-50 border-amber-300 text-amber-950'
      } ${className}`}
    >
      <div className="flex items-start gap-2.5">
        <div
          className={`p-1.5 rounded-lg shrink-0 mt-0.5 ${
            showConfirmPrompt ? 'bg-rose-600 text-white' : 'bg-amber-500 text-white'
          }`}
        >
          <AlertTriangle className="w-3.5 h-3.5" />
        </div>
        <div className="flex-1 min-w-0 space-y-1">
          <div className="font-bold leading-snug">{title}</div>
          <p className="text-[11px] leading-relaxed">{message}</p>
          {details.length > 0 && (
            <ul className="list-disc pl-4 space-y-0.5 text-[11px] font-medium">
              {details.slice(0, 5).map((d, idx) => (
                <li key={idx}>{d}</li>
              ))}
              {details.length > 5 && (
                <li>...và {details.length - 5} giai đoạn trùng khác</li>
              )}
            </ul>
          )}
        </div>
      </div>

      {showConfirmPrompt && onConfirmSave && onCancelConfirm && (
        <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-rose-200/80">
          <span className="text-[11px] font-bold text-rose-900">
            Giai đoạn đang nhập bị trùng thời gian với giai đoạn đã có. Bạn có muốn tiếp tục lưu không?
          </span>
          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={onCancelConfirm}
              className="px-3 py-1.5 bg-white hover:bg-slate-100 text-slate-700 border border-slate-300 rounded-lg font-semibold text-[11px] flex items-center gap-1 cursor-pointer"
            >
              <X className="w-3.5 h-3.5" />
              <span>Quay lại sửa</span>
            </button>
            <button
              type="button"
              onClick={onConfirmSave}
              className="px-3 py-1.5 bg-rose-600 hover:bg-rose-700 text-white rounded-lg font-bold text-[11px] flex items-center gap-1 cursor-pointer"
            >
              <Check className="w-3.5 h-3.5" />
              <span>Vẫn lưu giai đoạn này</span>
            </button>
          </div>
        </div>
      )}
    </div>
  );
};
