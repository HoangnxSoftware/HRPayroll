import React, { useState, useEffect } from 'react';
import {
  LogOut,
  X,
  CheckCircle2,
  AlertTriangle,
  ExternalLink,
  RefreshCw,
  FileSpreadsheet,
  Lock,
  ArrowUpDown
} from 'lucide-react';
import { GoogleSyncState } from '../types';
import {
  FullPayrollData,
  exportDataToGoogleSheets,
  importFullDataFromGoogleSheets,
  mergeTwoWayPayrollData,
  isSpreadsheetHydrated
} from '../services/googleSheetsService';
import { hasValidGoogleToken, ensureGoogleAccessToken } from '../services/authService';
import { saveDatabaseConnectionToStorage } from './LoginModal';

interface LogoutSyncConfirmModalProps {
  isOpen: boolean;
  onClose: () => void;
  syncState: GoogleSyncState;
  setSyncState: React.Dispatch<React.SetStateAction<GoogleSyncState>>;
  hydrationStatus?: 'idle' | 'loading' | 'ready' | 'error';
  onAbortAutoSync?: () => void;
  payrollData: FullPayrollData;
  deletedIds?: Set<string>;
  onDirectLogout: () => void;
  onOpenSyncModal: () => void;
}

export const LogoutSyncConfirmModal: React.FC<LogoutSyncConfirmModalProps> = ({
  isOpen,
  onClose,
  syncState,
  setSyncState,
  hydrationStatus,
  onAbortAutoSync,
  payrollData,
  deletedIds,
  onDirectLogout,
  onOpenSyncModal
}) => {
  const [isSyncing, setIsSyncing] = useState(false);
  const [syncStatusText, setSyncStatusText] = useState<string>('');
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [isSuccess, setIsSuccess] = useState(false);

  const isDemo = Boolean(syncState.isDemoMode) || localStorage.getItem('payroll_is_demo_mode') === 'true';
  const isHydratedReady =
    Boolean(syncState.spreadsheetId) &&
    Boolean(syncState.isDataLoaded) &&
    syncState.loadedSpreadsheetId === syncState.spreadsheetId &&
    (hydrationStatus ? hydrationStatus === 'ready' : true) &&
    isSpreadsheetHydrated(syncState.spreadsheetId);

  useEffect(() => {
    if (isOpen) {
      onAbortAutoSync?.();
    }
  }, [isOpen, onAbortAutoSync]);

  if (!isOpen) return null;

  const canPushOnLogout = !isDemo && isHydratedReady && syncState.isConnected && hasValidGoogleToken();

  const handleTwoWaySyncAndLogout = async () => {
    if (!canPushOnLogout || !syncState.spreadsheetId) {
      setErrorMessage(
        'CHẶN ĐẨY DỮ LIỆU: Dữ liệu chưa nạp xong từ Google Sheets hoặc kết nối Google Drive đã mất. Không thể đẩy dữ liệu lên trước khi đăng xuất.'
      );
      return;
    }

    setIsSyncing(true);
    setErrorMessage(null);
    setIsSuccess(false);

    try {
      setSyncStatusText('Đang kiểm tra kết nối Google Drive...');
      await ensureGoogleAccessToken();

      const sheetId = syncState.spreadsheetId;
      const sheetUrl = syncState.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${sheetId}/edit`;
      const sheetName = syncState.spreadsheetName || 'Bảng tính Google Sheets';

      saveDatabaseConnectionToStorage({ id: sheetId, name: sheetName, url: sheetUrl });

      onAbortAutoSync?.();
      setSyncStatusText('Đang kiểm tra thay đổi 2 chiều trên Google Sheets...');
      const remoteData = await importFullDataFromGoogleSheets(sheetId);
      const mergeSummary = mergeTwoWayPayrollData(payrollData, remoteData, deletedIds);

      setSyncStatusText('Đang đẩy toàn bộ dữ liệu đồng bộ 2 chiều lên Google Sheets...');
      const res = await exportDataToGoogleSheets(sheetId, mergeSummary.mergedData, {
        allowEmptyEmployeeOverwrite: Boolean(deletedIds && deletedIds.size > 0)
      });

      const nowStr = new Date().toLocaleTimeString('vi-VN') + ' ' + new Date().toLocaleDateString('vi-VN');
      localStorage.setItem('payroll_is_demo_mode', 'false');
      setSyncState(prev => ({
        ...prev,
        isDemoMode: false,
        isConnected: true,
        isDataLoaded: true,
        loadedSpreadsheetId: sheetId,
        lastRemoteModifiedTime: res.modifiedTime,
        hasUnsyncedChanges: false,
        lastSyncTime: nowStr,
        syncSuccess: true,
        syncMessage: `Đã đồng bộ 2 chiều ${res.totalUpdatedCells} ô dữ liệu vào ${nowStr}`
      }));

      setIsSuccess(true);
      setSyncStatusText(`Đồng bộ 2 chiều thành công (${res.totalUpdatedCells} ô)! Đang đăng xuất...`);

      setTimeout(() => {
        setIsSyncing(false);
        onClose();
        onDirectLogout();
      }, 900);
    } catch (err: any) {
      console.error('Lỗi đồng bộ 2 chiều trước khi đăng xuất:', err);
      setIsSyncing(false);
      setErrorMessage(
        err.message || 'Không thể đồng bộ lên Google Sheets. Vui lòng kiểm tra kết nối mạng hoặc Google Drive.'
      );
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 backdrop-blur-xs p-4 animate-in fade-in duration-150">
      <div className="bg-white rounded-3xl shadow-2xl max-w-lg w-full overflow-hidden border border-slate-200">
        {/* Header */}
        <div
          className={`p-6 text-white relative ${
            !canPushOnLogout
              ? 'bg-gradient-to-r from-rose-700 via-rose-800 to-slate-900'
              : 'bg-gradient-to-r from-emerald-700 via-emerald-800 to-teal-800'
          }`}
        >
          <button
            onClick={onClose}
            disabled={isSyncing}
            className="absolute top-4 right-4 p-2 text-white/70 hover:text-white hover:bg-white/10 rounded-full transition-colors disabled:opacity-50 cursor-pointer"
          >
            <X className="w-5 h-5" />
          </button>
          <div className="flex items-center gap-3">
            <div className="p-3 bg-white/15 backdrop-blur-md rounded-2xl border border-white/20">
              {!canPushOnLogout ? (
                <Lock className="w-7 h-7 text-rose-200" />
              ) : (
                <ArrowUpDown className="w-7 h-7 text-emerald-200" />
              )}
            </div>
            <div>
              <h3 className="text-lg font-black tracking-tight">
                {!canPushOnLogout ? 'ĐĂNG XUẤT (KHÓA ĐẨY DỮ LIỆU)' : 'ĐỒNG BỘ 2 CHIỀU & ĐĂNG XUẤT'}
              </h3>
              <p className="text-xs text-emerald-100/90 font-medium">
                {!canPushOnLogout
                  ? 'Chỉ cho phép đẩy dữ liệu khi đã nạp xong dữ liệu & kết nối Google Drive'
                  : 'Gộp thay đổi mới nhất và lưu toàn bộ lên Google Sheets'}
              </p>
            </div>
          </div>
        </div>

        {/* Body */}
        <div className="p-6 space-y-4">
          {!isHydratedReady ? (
            <div className="p-4 bg-rose-50 border-2 border-rose-300 rounded-2xl text-xs space-y-2">
              <div className="flex items-center gap-2 font-black text-rose-800 text-sm">
                <Lock className="w-5 h-5 text-rose-600 shrink-0" />
                <span>
                  {hydrationStatus === 'loading'
                    ? 'Đang Nạp Dữ Liệu — Khóa Đẩy & Đồng Bộ 2 Chiều'
                    : 'Không Cho Phép Đẩy Dữ Liệu Lên Google Sheets'}
                </span>
              </div>
              <p className="text-rose-700 leading-relaxed">
                {hydrationStatus === 'loading'
                  ? 'Quá trình nạp dữ liệu từ Google Sheets chưa hoàn tất. Hệ thống tự động hủy đồng bộ ngầm và khóa đẩy dữ liệu lên / đồng bộ 2 chiều để tránh ghi đè làm mất dữ liệu gốc.'
                  : 'Dữ liệu từ Google Sheets chưa được nạp xong trong phiên hiện tại. Để bảo vệ dữ liệu gốc, hệ thống khóa đẩy dữ liệu lên và đồng bộ 2 chiều trước khi đăng xuất.'}
              </p>
            </div>
          ) : !syncState.isConnected || !hasValidGoogleToken() ? (
            <div className="p-4 bg-amber-50 border-2 border-amber-300 rounded-2xl text-xs space-y-2">
              <div className="flex items-center gap-2 font-bold text-amber-900 text-sm">
                <AlertTriangle className="w-5 h-5 text-amber-600 shrink-0" />
                <span>Mất kết nối hoặc hết phiên Google Drive</span>
              </div>
              <p className="text-amber-800 leading-relaxed">
                Vui lòng mở hộp thoại Đồng bộ để kết nối lại tài khoản Google Drive trước khi đẩy dữ liệu lên.
              </p>
            </div>
          ) : (
            <>
              <div className="text-slate-700 text-xs sm:text-sm leading-relaxed">
                Bạn có muốn <strong>đồng bộ 2 chiều toàn bộ dữ liệu mới nhất</strong> (tháng{' '}
                {payrollData.settings.currentMonth}/{payrollData.settings.currentYear}) với{' '}
                <strong className="text-emerald-700">Google Spreadsheet</strong> trước khi đăng xuất không?
              </div>

              {syncState.spreadsheetId && (
                <div className="p-4 bg-emerald-50/80 border border-emerald-200 rounded-2xl space-y-2">
                  <div className="flex items-center justify-between text-xs">
                    <span className="font-bold text-emerald-900 flex items-center gap-1.5">
                      <FileSpreadsheet className="w-4 h-4 text-emerald-600" />
                      Bảng tính Google Sheets liên kết:
                    </span>
                    {syncState.spreadsheetUrl && (
                      <a
                        href={syncState.spreadsheetUrl}
                        target="_blank"
                        rel="noreferrer"
                        className="text-emerald-700 hover:text-emerald-900 font-bold underline flex items-center gap-1 text-[11px]"
                      >
                        <span>Mở file</span>
                        <ExternalLink className="w-3 h-3" />
                      </a>
                    )}
                  </div>
                  <div className="text-xs font-semibold text-slate-800 truncate bg-white/70 px-2.5 py-1.5 rounded-lg border border-emerald-100">
                    {syncState.spreadsheetName || `ID: ${syncState.spreadsheetId}`}
                  </div>
                  <div className="flex items-center justify-between text-[11px] text-slate-500 pt-1">
                    <span>
                      Tài khoản: <strong className="text-slate-700">{syncState.userEmail || 'Google Drive'}</strong>
                    </span>
                    <span>
                      Lần đồng bộ: <strong className="text-emerald-800">{syncState.lastSyncTime || 'Chưa đồng bộ'}</strong>
                    </span>
                  </div>
                </div>
              )}
            </>
          )}

          {isSyncing && (
            <div className="p-4 bg-blue-50 border border-blue-200 rounded-2xl flex items-center gap-3">
              <RefreshCw className="w-5 h-5 text-blue-600 animate-spin shrink-0" />
              <div className="text-xs font-bold text-blue-900">{syncStatusText}</div>
            </div>
          )}

          {isSuccess && (
            <div className="p-4 bg-emerald-100 border border-emerald-300 rounded-2xl flex items-center gap-3">
              <CheckCircle2 className="w-5 h-5 text-emerald-700 shrink-0" />
              <div className="text-xs font-bold text-emerald-900">{syncStatusText}</div>
            </div>
          )}

          {errorMessage && (
            <div className="p-4 bg-red-50 border border-red-200 rounded-2xl space-y-1.5">
              <div className="flex items-center gap-2 text-xs font-bold text-red-800">
                <AlertTriangle className="w-4 h-4 text-red-600 shrink-0" />
                <span>Không thể đồng bộ:</span>
              </div>
              <div className="text-xs text-red-700 leading-relaxed break-words">{errorMessage}</div>
            </div>
          )}
        </div>

        {/* Actions */}
        <div className="p-6 bg-slate-50 border-t border-slate-200 space-y-2.5">
          {canPushOnLogout ? (
            <button
              onClick={handleTwoWaySyncAndLogout}
              disabled={isSyncing}
              className="w-full flex items-center justify-center gap-2 px-5 py-3 bg-emerald-600 hover:bg-emerald-700 text-white font-black rounded-2xl text-xs sm:text-sm shadow-md transition-all cursor-pointer disabled:opacity-60"
            >
              {isSyncing ? (
                <>
                  <RefreshCw className="w-4 h-4 animate-spin" />
                  <span>Đang xử lý đồng bộ 2 chiều...</span>
                </>
              ) : (
                <>
                  <ArrowUpDown className="w-4 h-4" />
                  <span>Đồng bộ 2 chiều lên Google Sheets rồi Đăng Xuất</span>
                </>
              )}
            </button>
          ) : (
            <button
              type="button"
              onClick={onOpenSyncModal}
              className="w-full flex items-center justify-center gap-2 px-5 py-3 bg-slate-900 hover:bg-slate-800 text-white font-bold rounded-2xl text-xs sm:text-sm shadow-sm cursor-pointer"
            >
              <span>Mở hộp thoại Đồng bộ để kết nối &amp; nạp dữ liệu</span>
            </button>
          )}

          <div className="flex items-center gap-2.5 pt-1">
            <button
              onClick={() => {
                onAbortAutoSync?.();
                onClose();
                onDirectLogout();
              }}
              disabled={isSyncing}
              className="flex-1 flex items-center justify-center gap-1.5 px-4 py-2.5 bg-slate-200/80 hover:bg-red-50 hover:text-red-700 text-slate-700 font-bold rounded-xl text-xs transition-colors cursor-pointer disabled:opacity-50"
            >
              <LogOut className="w-3.5 h-3.5" />
              <span>{!canPushOnLogout ? 'Đăng xuất an toàn (không đẩy dữ liệu)' : 'Đăng xuất luôn'}</span>
            </button>

            <button
              onClick={onClose}
              disabled={isSyncing}
              className="px-5 py-2.5 bg-white border border-slate-300 hover:bg-slate-100 text-slate-700 font-bold rounded-xl text-xs transition-colors cursor-pointer disabled:opacity-50"
            >
              <span>Hủy bỏ</span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
