import React, { useState, useEffect } from 'react';
import {
  Cloud,
  ExternalLink,
  RefreshCw,
  CheckCircle2,
  AlertCircle,
  FileSpreadsheet,
  X,
  UploadCloud,
  DownloadCloud,
  ShieldCheck,
  FolderOpen,
  Folder,
  Lock,
  AlertTriangle,
  AlertOctagon,
  ArrowUpDown
} from 'lucide-react';
import { GoogleSyncState } from '../types';
import { googleSignIn, logout, hasValidGoogleToken } from '../services/authService';
import {
  getOrCreateSpreadsheet,
  getOrCreateHRSalaryFolder,
  GOOGLE_DRIVE_FOLDER_NAME,
  DriveFolderInfo,
  exportDataToGoogleSheets,
  importFullDataFromGoogleSheets,
  mergeTwoWayPayrollData,
  FullPayrollData,
  fetchSpreadsheetLegalInfo,
  checkLegalInfoMismatch,
  SpreadsheetLegalInfo,
  isSpreadsheetHydrated,
  markSpreadsheetHydrated
} from '../services/googleSheetsService';
import { saveDatabaseConnectionToStorage } from './LoginModal';

interface GoogleSyncModalProps {
  isOpen: boolean;
  onClose: () => void;
  syncState: GoogleSyncState;
  setSyncState: React.Dispatch<React.SetStateAction<GoogleSyncState>>;
  hydrationStatus?: 'idle' | 'loading' | 'ready' | 'error';
  onAbortAutoSync?: () => void;
  payrollData: FullPayrollData;
  deletedIds?: Set<string>;
  onDataImported: (
    importedData: Partial<FullPayrollData> & { remoteModifiedTime?: string | null },
    spreadsheetInfo?: { id: string; name?: string | null; modifiedTime?: string | null }
  ) => void;
  onLogActivity?: (module: string, action: string, summary: string, details?: string) => void;
}

export const GoogleSyncModal: React.FC<GoogleSyncModalProps> = ({
  isOpen,
  onClose,
  syncState,
  setSyncState,
  hydrationStatus,
  onAbortAutoSync,
  payrollData,
  deletedIds,
  onDataImported,
  onLogActivity
}) => {
  const [isProcessing, setIsProcessing] = useState(false);
  const [actionMessage, setActionMessage] = useState<string | null>(null);
  const [folderInfo, setFolderInfo] = useState<DriveFolderInfo | null>(null);
  const [confirmDialog, setConfirmDialog] = useState<{
    show: boolean;
    title: string;
    message: string;
    action: () => Promise<void>;
  } | null>(null);

  const [sheetLegalInfo, setSheetLegalInfo] = useState<SpreadsheetLegalInfo | null>(null);
  const [showMismatchConfirmModal, setShowMismatchConfirmModal] = useState<{
    show: boolean;
    action: () => Promise<void>;
  } | null>(null);

  const isGoogleReady = syncState.isConnected && hasValidGoogleToken();
  const isHydratedForActiveDb =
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

  useEffect(() => {
    let isMounted = true;
    if (isGoogleReady && syncState.spreadsheetId && isOpen) {
      fetchSpreadsheetLegalInfo(syncState.spreadsheetId)
        .then(info => {
          if (isMounted) setSheetLegalInfo(info);
        })
        .catch(err => {
          console.warn('Không thể đọc thông tin pháp nhân Google Sheets:', err);
        });
    } else {
      setSheetLegalInfo(null);
    }
    return () => {
      isMounted = false;
    };
  }, [isGoogleReady, syncState.spreadsheetId, isOpen]);

  const legalMismatch = checkLegalInfoMismatch(payrollData.settings, sheetLegalInfo);

  useEffect(() => {
    if (isGoogleReady && isOpen) {
      getOrCreateHRSalaryFolder()
        .then(setFolderInfo)
        .catch(err => console.warn('Không thể lấy thông tin thư mục HR-Salary:', err));
    }
  }, [isGoogleReady, isOpen]);

  if (!isOpen) return null;

  const handleSignIn = async () => {
    setIsProcessing(true);
    setActionMessage('Đang kết nối tài khoản Google...');
    try {
      const result = await googleSignIn();
      if (result) {
        localStorage.setItem('payroll_is_demo_mode', 'false');
        setSyncState(prev => ({
          ...prev,
          isConnected: true,
          isDemoMode: false,
          userEmail: result.user.email,
          userDisplayName: result.user.displayName,
          syncMessage: 'Đăng nhập Google thành công!'
        }));
        setActionMessage(`Đã kết nối Google: ${result.user.email}`);
      }
    } catch (err: any) {
      console.error('Sign in error:', err);
      setActionMessage(`Lỗi đăng nhập: ${err.message || 'Không thể xác thực'}`);
    } finally {
      setIsProcessing(false);
    }
  };

  const handleLogout = async () => {
    await logout();
    markSpreadsheetHydrated(null, false);
    setSyncState(prev => ({
      ...prev,
      isConnected: false,
      userEmail: null,
      userDisplayName: null,
      isDataLoaded: false,
      loadedSpreadsheetId: null,
      syncMessage: 'Đã ngắt kết nối tài khoản Google.'
    }));
  };

  const handleCreateOrLinkSheet = async () => {
    setIsProcessing(true);
    setActionMessage('Đang kiểm tra và khởi tạo file Bảng lương trên Google Drive...');
    try {
      const title = `Bảng Lương & Nhân Sự - ${payrollData.settings.companyName || 'Công Ty'}`;
      const sheet = await getOrCreateSpreadsheet(title);
      localStorage.setItem('payroll_is_demo_mode', 'false');
      saveDatabaseConnectionToStorage({ id: sheet.id, name: title, url: sheet.url });
      setSyncState(prev => ({
        ...prev,
        isDemoMode: false,
        spreadsheetId: sheet.id,
        spreadsheetName: title,
        spreadsheetUrl: sheet.url,
        isDataLoaded: false,
        loadedSpreadsheetId: null,
        syncMessage: `Đã liên kết Spreadsheet: ${title}. Hãy nạp dữ liệu trước khi đẩy lên.`
      }));
      setActionMessage('Đã liên kết bảng tính. Vui lòng bấm "Nạp Dữ Liệu Từ Google Sheets" để tải dữ liệu về trước!');
    } catch (err: any) {
      console.error('Create sheet error:', err);
      setActionMessage(`Lỗi tạo bảng tính: ${err.message}`);
    } finally {
      setIsProcessing(false);
    }
  };

  // Push-only (locked if not hydrated)
  const requestPushToGoogleSheets = () => {
    const isDemo = syncState.isDemoMode || localStorage.getItem('payroll_is_demo_mode') === 'true';
    if (isDemo) {
      setActionMessage('ĐÃ KHÓA ĐỒNG BỘ: Chế độ Dữ liệu mẫu nội bộ không được phép đẩy dữ liệu lên Google Sheets.');
      return;
    }

    if (!isGoogleReady) {
      setActionMessage('Phiên kết nối Google Drive chưa sẵn sàng hoặc đã hết hạn. Vui lòng đăng nhập lại Google.');
      return;
    }

    if (!syncState.spreadsheetId) {
      setActionMessage('Vui lòng chọn hoặc liên kết Google Spreadsheet trước khi đồng bộ.');
      return;
    }

    if (!isHydratedForActiveDb) {
      setActionMessage('CHẶN ĐẨY DỮ LIỆU: Dữ liệu chưa được nạp xong từ Google Sheets sau khi đăng nhập. Vui lòng nạp dữ liệu về trước!');
      return;
    }

    const performExport = async () => {
      onAbortAutoSync?.();
      setIsProcessing(true);
      setActionMessage('Đang đẩy toàn bộ phân hệ dữ liệu lên Google Sheets...');
      try {
        const res = await exportDataToGoogleSheets(syncState.spreadsheetId!, payrollData, {
          allowEmptyEmployeeOverwrite: Boolean(deletedIds && deletedIds.size > 0)
        });
        const nowStr = new Date().toLocaleTimeString('vi-VN') + ' ' + new Date().toLocaleDateString('vi-VN');
        localStorage.setItem('payroll_is_demo_mode', 'false');
        saveDatabaseConnectionToStorage({
          id: syncState.spreadsheetId!,
          name: syncState.spreadsheetName || `Bảng Lương & Nhân Sự - ${payrollData.settings.companyName || 'Công Ty'}`,
          url: syncState.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${syncState.spreadsheetId}/edit`
        });
        setSyncState(prev => ({
          ...prev,
          isDemoMode: false,
          isDataLoaded: true,
          loadedSpreadsheetId: syncState.spreadsheetId,
          lastRemoteModifiedTime: res.modifiedTime,
          hasUnsyncedChanges: false,
          lastSyncTime: nowStr,
          syncSuccess: true,
          syncMessage: `Đã đồng bộ ${res.totalUpdatedCells} ô dữ liệu vào ${nowStr}`
        }));
        onLogActivity?.(
          'Google Sheets / Drive',
          'Đồng bộ đẩy lên',
          `Đẩy thủ công toàn bộ dữ liệu lên Google Sheets (${res.totalUpdatedCells} ô)`,
          syncState.spreadsheetName || syncState.spreadsheetId || undefined
        );
        setActionMessage(`Đẩy dữ liệu lên Google Sheets thành công! (${res.totalUpdatedCells} ô dữ liệu đã cập nhật)`);
      } catch (err: any) {
        console.error('Export error:', err);
        setActionMessage(`Lỗi đồng bộ: ${err.message}`);
      } finally {
        setIsProcessing(false);
        setConfirmDialog(null);
        setShowMismatchConfirmModal(null);
      }
    };

    if (legalMismatch.isMismatch) {
      setShowMismatchConfirmModal({ show: true, action: performExport });
      return;
    }

    setConfirmDialog({
      show: true,
      title: 'Xác nhận đẩy dữ liệu lên Google Sheets',
      message: `Bạn có chắc chắn muốn đẩy toàn bộ dữ liệu tháng ${payrollData.settings.currentMonth}/${payrollData.settings.currentYear} lên Google Spreadsheet?`,
      action: performExport
    });
  };

  // True Two-Way Sync: Pull latest from Sheets -> Merge non-conflicting remote additions -> Explicit Confirmation -> Push unified dataset
  const requestTwoWaySync = async () => {
    const isDemo = syncState.isDemoMode || localStorage.getItem('payroll_is_demo_mode') === 'true';
    if (isDemo) {
      setActionMessage('ĐÃ KHÓA ĐỒNG BỘ: Chế độ dữ liệu mẫu không cho phép đồng bộ 2 chiều.');
      return;
    }
    if (!isGoogleReady) {
      setActionMessage('Phiên kết nối Google Drive đã hết hạn hoặc chưa kết nối. Vui lòng đăng nhập Google trước.');
      return;
    }
    if (!syncState.spreadsheetId) {
      setActionMessage('Chưa liên kết bảng tính Google Sheets.');
      return;
    }
    if (!isHydratedForActiveDb) {
      setActionMessage('CHẶN ĐỒNG BỘ 2 CHIỀU: Dữ liệu chưa được nạp xong từ Google Sheets sau khi đăng nhập. Hãy bấm "Nạp Dữ Liệu Từ Google Sheets" trước!');
      return;
    }

    setIsProcessing(true);
    setActionMessage('Đang kiểm tra thay đổi mới nhất trên Google Sheets để chuẩn bị đồng bộ 2 chiều...');
    try {
      const remoteData = await importFullDataFromGoogleSheets(syncState.spreadsheetId);
      const mergeSummary = mergeTwoWayPayrollData(payrollData, remoteData, deletedIds);
      const totalPulled =
        mergeSummary.addedFromRemote.employees +
        mergeSummary.addedFromRemote.dependents +
        mergeSummary.addedFromRemote.allowances +
        mergeSummary.addedFromRemote.timekeepings +
        mergeSummary.addedFromRemote.meals +
        mergeSummary.addedFromRemote.users;

      const remoteDetailText =
        totalPulled > 0
          ? `Phát hiện ${totalPulled} bản ghi mới trên Google Sheets (${mergeSummary.addedFromRemote.employees} nhân viên, ${mergeSummary.addedFromRemote.timekeepings} bảng công, ${mergeSummary.addedFromRemote.allowances} phụ cấp, ${mergeSummary.addedFromRemote.meals} đăng ký ăn ca, ${mergeSummary.addedFromRemote.users} tài khoản). Hệ thống sẽ gộp vào dữ liệu cục bộ rồi đẩy bản hợp nhất lên Google Sheets.`
          : 'Không có bản ghi xung đột mới trên Google Sheets. Dữ liệu thay đổi trên máy sẽ được đẩy đồng bộ lên Google Sheets.';

      const performTwoWayCommit = async () => {
        onAbortAutoSync?.();
        setIsProcessing(true);
        setActionMessage('Đang gộp dữ liệu và cập nhật đồng bộ 2 chiều lên Google Sheets...');
        try {
          onDataImported(
            {
              ...mergeSummary.mergedData,
              remoteModifiedTime: mergeSummary.remoteModifiedTime
            },
            {
              id: syncState.spreadsheetId!,
              name: syncState.spreadsheetName,
              modifiedTime: mergeSummary.remoteModifiedTime
            }
          );

          const res = await exportDataToGoogleSheets(syncState.spreadsheetId!, mergeSummary.mergedData, {
            allowEmptyEmployeeOverwrite: Boolean(deletedIds && deletedIds.size > 0)
          });
          const nowStr = new Date().toLocaleTimeString('vi-VN') + ' ' + new Date().toLocaleDateString('vi-VN');

          setSyncState(prev => ({
            ...prev,
            isDemoMode: false,
            isDataLoaded: true,
            loadedSpreadsheetId: syncState.spreadsheetId,
            lastRemoteModifiedTime: res.modifiedTime,
            hasUnsyncedChanges: false,
            lastSyncTime: nowStr,
            syncSuccess: true,
            syncMessage: `Đồng bộ 2 chiều thành công (${res.totalUpdatedCells} ô) lúc ${nowStr}`
          }));
          onLogActivity?.(
            'Google Sheets / Drive',
            'Đồng bộ 2 chiều',
            `Đồng bộ 2 chiều thành công (nhận ${totalPulled} bản ghi mới, cập nhật ${res.totalUpdatedCells} ô)`,
            syncState.spreadsheetName || syncState.spreadsheetId || undefined
          );
          setActionMessage(
            `Đồng bộ 2 chiều thành công! (Đã nhận thêm ${totalPulled} bản ghi từ Sheets và cập nhật ${res.totalUpdatedCells} ô dữ liệu)`
          );
        } catch (err: any) {
          setActionMessage(`Lỗi đồng bộ 2 chiều: ${err.message}`);
        } finally {
          setIsProcessing(false);
          setConfirmDialog(null);
          setShowMismatchConfirmModal(null);
        }
      };

      setIsProcessing(false);
      setActionMessage(null);
      setConfirmDialog({
        show: true,
        title: 'Xác nhận Đồng bộ 2 chiều với Google Sheets',
        message: remoteDetailText,
        action: performTwoWayCommit
      });
    } catch (err: any) {
      setIsProcessing(false);
      setActionMessage(`Không thể kiểm tra Google Sheets: ${err.message}`);
    }
  };

  // Pull from Google Sheets (always allowed when connected & DB chosen so user can complete hydration)
  const requestImportFromGoogleSheets = () => {
    if (!isGoogleReady) {
      setActionMessage('Phiên Google Drive chưa kết nối hoặc đã hết hạn. Vui lòng đăng nhập lại Google.');
      return;
    }
    if (!syncState.spreadsheetId) {
      setActionMessage('Vui lòng chọn hoặc liên kết Google Spreadsheet trước.');
      return;
    }

    const performImport = async () => {
      onAbortAutoSync?.();
      setIsProcessing(true);
      setActionMessage('Đang nạp toàn bộ dữ liệu từ Google Sheets về phần mềm...');
      try {
        const imported = await importFullDataFromGoogleSheets(syncState.spreadsheetId!);
        onDataImported(imported, {
          id: syncState.spreadsheetId!,
          name: syncState.spreadsheetName,
          modifiedTime: imported.remoteModifiedTime || null
        });
        const nowStr = new Date().toLocaleTimeString('vi-VN') + ' ' + new Date().toLocaleDateString('vi-VN');
        setSyncState(prev => ({
          ...prev,
          isDataLoaded: true,
          loadedSpreadsheetId: syncState.spreadsheetId,
          lastRemoteModifiedTime: imported.remoteModifiedTime || null,
          hasUnsyncedChanges: false,
          lastSyncTime: nowStr,
          syncSuccess: true,
          syncMessage: `Đã nạp dữ liệu từ Google Sheets lúc ${nowStr}`
        }));
        onLogActivity?.(
          'Google Sheets / Drive',
          'Nạp dữ liệu',
          `Tải lại toàn bộ dữ liệu từ Google Sheets về phần mềm`,
          syncState.spreadsheetName || syncState.spreadsheetId || undefined
        );
        setActionMessage('Nạp dữ liệu từ Google Sheets thành công! Đã mở khóa đồng bộ và làm việc.');
      } catch (err: any) {
        console.error('Import error:', err);
        setActionMessage(`Lỗi nạp dữ liệu: ${err.message}`);
      } finally {
        setIsProcessing(false);
        setConfirmDialog(null);
        setShowMismatchConfirmModal(null);
      }
    };

    if (legalMismatch.isMismatch) {
      setShowMismatchConfirmModal({ show: true, action: performImport });
      return;
    }

    setConfirmDialog({
      show: true,
      title: 'Xác nhận nạp dữ liệu từ Google Sheets',
      message:
        'Bạn có chắc chắn muốn tải lại toàn bộ dữ liệu từ Google Spreadsheet về phần mềm? Dữ liệu trên trình duyệt sẽ được đồng bộ theo bản trên Google Sheets.',
      action: performImport
    });
  };

  const isDemo = syncState.isDemoMode || localStorage.getItem('payroll_is_demo_mode') === 'true';
  const pushBlockedReason = isDemo
    ? 'Chế độ dữ liệu mẫu đã khóa đẩy lên'
    : !isGoogleReady
      ? 'Chưa kết nối Google Drive'
      : !syncState.spreadsheetId
        ? 'Chưa chọn bảng tính Google Sheets'
        : !isHydratedForActiveDb
          ? hydrationStatus === 'loading'
            ? 'Đang nạp dữ liệu từ Google Sheets — Khóa đẩy & đồng bộ 2 chiều cho tới khi nạp xong'
            : 'Dữ liệu chưa được nạp xong từ Google Sheets — Phải nạp xong mới được đẩy lên'
          : '';

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/60 backdrop-blur-xs p-4 overflow-y-auto">
      <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 max-w-2xl w-full overflow-hidden animate-in fade-in zoom-in duration-200">
        {/* Header */}
        <div className="bg-gradient-to-r from-emerald-600 to-teal-700 px-6 py-5 text-white flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="p-2.5 bg-white/10 rounded-xl backdrop-blur-md">
              <Cloud className="w-6 h-6 text-emerald-200" />
            </div>
            <div>
              <h2 className="text-xl font-bold tracking-tight">Đồng Bộ 2 Chiều Google Sheets &amp; Drive</h2>
              <p className="text-xs text-emerald-100 mt-0.5">
                Nạp đủ dữ liệu trước khi làm việc và đồng bộ 2 chiều an toàn lên Google Drive
              </p>
            </div>
          </div>
          <button
            onClick={onClose}
            className="text-white/80 hover:text-white p-1.5 hover:bg-white/10 rounded-lg transition-colors cursor-pointer"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Content */}
        <div className="p-6 space-y-5">
          {/* Hydration Lock Warning */}
          {!isDemo && syncState.spreadsheetId && !isHydratedForActiveDb && (
            <div className="p-4 bg-rose-50 border-2 border-rose-400 rounded-2xl text-xs text-rose-900 flex items-start gap-3">
              <div className="p-2 bg-rose-600 text-white rounded-xl shrink-0 mt-0.5">
                <Lock className="w-4 h-4" />
              </div>
              <div className="space-y-1">
                <div className="font-bold text-sm text-rose-900">
                  {hydrationStatus === 'loading'
                    ? 'Đang Nạp Dữ Liệu — Khóa Đẩy & Đồng Bộ 2 Chiều'
                    : 'Khóa Đẩy Dữ Liệu Lên Google Sheets (Chưa Nạp Xong Dữ Liệu)'}
                </div>
                <p className="text-rose-800 leading-relaxed">
                  {hydrationStatus === 'loading'
                    ? 'Quá trình nạp dữ liệu từ Google Sheets về phần mềm đang diễn ra. Hệ thống khóa đẩy dữ liệu lên và đồng bộ 2 chiều cho tới khi nạp xong hoàn toàn để bảo vệ dữ liệu gốc.'
                    : 'Dữ liệu từ Google Sheets chưa được nạp xong cho bảng tính đang kết nối. Hệ thống nghiêm cấm đẩy dữ liệu lên hoặc đồng bộ 2 chiều để tránh ghi đè dữ liệu cũ. Hãy bấm "Nạp Dữ Liệu Từ Google Sheets" bên dưới trước.'}
                </p>
              </div>
            </div>
          )}

          {/* Legal Info Mismatch Warning */}
          {legalMismatch.isMismatch && !isDemo && syncState.spreadsheetId && (
            <div className="p-4 bg-red-50 border-2 border-red-500 rounded-xl space-y-2.5 shadow-xs">
              <div className="flex items-center gap-2 text-red-800 font-bold text-sm">
                <AlertOctagon className="w-5 h-5 text-red-600 shrink-0" />
                <span>CẢNH BÁO: SAI THÔNG TIN ĐƠN VỊ / MÃ SỐ THUẾ!</span>
              </div>
              <p className="text-xs text-red-700 leading-relaxed">
                Thông tin pháp nhân hiện tại không trùng khớp với file Google Sheets đang kết nối. Vui lòng kiểm tra kỹ trước khi đồng bộ!
              </p>
            </div>
          )}

          {/* Status Bar */}
          <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between p-4 rounded-xl bg-slate-50 border border-slate-200 gap-3">
            <div>
              <div className="text-xs font-semibold text-slate-500 uppercase tracking-wider">
                Trạng thái kết nối Google
              </div>
              <div className="flex items-center gap-2 mt-1">
                <span
                  className={`w-2.5 h-2.5 rounded-full ${
                    isGoogleReady ? 'bg-emerald-500 ring-4 ring-emerald-100' : 'bg-amber-400'
                  }`}
                ></span>
                <span className="font-medium text-slate-900 text-sm">
                  {isGoogleReady ? `Đã kết nối: ${syncState.userEmail}` : 'Chưa kết nối hoặc đã hết phiên Google'}
                </span>
              </div>
            </div>

            {isGoogleReady ? (
              <button
                onClick={handleLogout}
                disabled={isProcessing}
                className="px-3.5 py-1.5 text-xs font-medium text-red-600 bg-red-50 hover:bg-red-100 border border-red-200 rounded-lg transition-colors cursor-pointer"
              >
                Ngắt kết nối
              </button>
            ) : (
              <button
                onClick={handleSignIn}
                disabled={isProcessing}
                className="flex items-center gap-2.5 px-4 py-2 bg-white text-slate-700 text-sm font-medium rounded-lg border border-slate-300 shadow-xs hover:bg-slate-50 transition-all cursor-pointer"
              >
                <svg className="w-4 h-4" viewBox="0 0 48 48">
                  <path fill="#EA4335" d="M24 9.5c3.54 0 6.71 1.22 9.21 3.6l6.85-6.85C35.9 2.38 30.47 0 24 0 14.62 0 6.51 5.38 2.56 13.22l7.98 6.19C12.43 13.72 17.74 9.5 24 9.5z"/>
                  <path fill="#4285F4" d="M46.98 24.55c0-1.57-.15-3.09-.38-4.55H24v9.02h12.94c-.58 2.96-2.26 5.48-4.78 7.18l7.73 6c4.51-4.18 7.09-10.36 7.09-17.65z"/>
                  <path fill="#FBBC05" d="M10.53 28.59c-.48-1.45-.76-2.99-.76-4.59s.27-3.14.76-4.59l-7.98-6.19C.92 16.46 0 20.12 0 24c0 3.88.92 7.54 2.56 10.78l7.97-6.19z"/>
                  <path fill="#34A853" d="M24 48c6.48 0 11.93-2.13 15.89-5.81l-7.73-6c-2.15 1.45-4.92 2.3-8.16 2.3-6.26 0-11.57-4.22-13.47-9.91l-7.98 6.19C6.51 42.62 14.62 48 24 48z"/>
                </svg>
                <span>Đăng nhập với Google</span>
              </button>
            )}
          </div>

          {/* Spreadsheet Target */}
          <div className="space-y-3 p-4 rounded-xl bg-emerald-50/60 border border-emerald-200">
            <div className="flex items-center justify-between">
              <div className="flex items-center gap-2 text-emerald-900 font-semibold text-sm">
                <FileSpreadsheet className="w-4 h-4 text-emerald-600" />
                <span>Bảng tính Google Sheets trên Drive</span>
              </div>
              {syncState.spreadsheetUrl && (
                <a
                  href={syncState.spreadsheetUrl}
                  target="_blank"
                  rel="noreferrer"
                  className="flex items-center gap-1 text-xs font-semibold text-emerald-700 hover:text-emerald-800 bg-white px-2.5 py-1 rounded-md border border-emerald-300 shadow-2xs hover:bg-emerald-50 transition-colors"
                >
                  <span>Mở Google Sheets</span>
                  <ExternalLink className="w-3 h-3" />
                </a>
              )}
            </div>

            <div className="flex items-center justify-between p-2.5 bg-amber-50/80 border border-amber-200/90 rounded-lg text-xs">
              <div className="flex items-center gap-2">
                <Folder className="w-4 h-4 text-amber-600 fill-amber-100 shrink-0" />
                <div>
                  <span className="text-slate-500">Thư mục lưu trữ: </span>
                  <span className="font-bold text-amber-950 bg-amber-200/70 px-1.5 py-0.5 rounded">
                    Google Drive / {GOOGLE_DRIVE_FOLDER_NAME}
                  </span>
                </div>
              </div>
              {folderInfo?.webViewLink && (
                <a
                  href={folderInfo.webViewLink}
                  target="_blank"
                  rel="noreferrer"
                  className="flex items-center gap-1 text-[11px] font-bold text-amber-800 hover:text-amber-950 bg-white border border-amber-300 px-2 py-0.5 rounded-md hover:bg-amber-100/60 shadow-2xs transition-colors shrink-0"
                >
                  <FolderOpen className="w-3 h-3 text-amber-700" />
                  <span>Mở HR-Salary</span>
                  <ExternalLink className="w-2.5 h-2.5" />
                </a>
              )}
            </div>

            {syncState.spreadsheetId ? (
              <div className="text-xs text-emerald-800 space-y-1 bg-white/70 p-3 rounded-lg border border-emerald-200/60">
                <div className="flex justify-between">
                  <span className="text-slate-500">Tên bảng tính:</span>
                  <span className="font-semibold text-slate-900 truncate max-w-xs">
                    {syncState.spreadsheetName || `Bảng Lương & Nhân Sự - ${payrollData.settings.companyName}`}
                  </span>
                </div>
                <div className="flex justify-between">
                  <span className="text-slate-500">Trạng thái nạp dữ liệu:</span>
                  <span className={`font-bold ${isHydratedForActiveDb ? 'text-emerald-700' : 'text-rose-600'}`}>
                    {isHydratedForActiveDb ? 'Đã nạp xong đầy đủ' : 'Chưa nạp xong — Khóa đẩy dữ liệu'}
                  </span>
                </div>
                <div className="flex justify-between">
                  <span className="text-slate-500">Lần đồng bộ gần nhất:</span>
                  <span className="font-medium text-emerald-700">{syncState.lastSyncTime || 'Chưa đồng bộ'}</span>
                </div>
              </div>
            ) : (
              <div className="text-xs text-slate-600 flex items-center justify-between">
                <span>Chưa liên kết bảng tính trên Google Drive của bạn.</span>
                <button
                  onClick={handleCreateOrLinkSheet}
                  disabled={!isGoogleReady || isProcessing}
                  className="px-3 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white font-medium rounded-lg text-xs shadow-xs disabled:opacity-50 cursor-pointer"
                >
                  Tạo / Tìm Bảng Tính
                </button>
              </div>
            )}
          </div>

          {/* Primary 2-Way Sync Button */}
          <button
            onClick={requestTwoWaySync}
            disabled={Boolean(pushBlockedReason) || isProcessing}
            title={pushBlockedReason || 'Gộp thay đổi mới từ Google Sheets và đẩy bản hoàn chỉnh lên Drive'}
            className={`w-full flex items-center justify-center gap-2 p-3.5 rounded-xl font-bold text-sm shadow-xs transition-colors ${
              pushBlockedReason
                ? 'bg-slate-200 text-slate-500 border border-slate-300 cursor-not-allowed'
                : 'bg-slate-900 hover:bg-slate-800 text-white cursor-pointer'
            }`}
          >
            {pushBlockedReason ? <Lock className="w-4 h-4" /> : <ArrowUpDown className="w-4 h-4" />}
            <span>Đồng Bộ 2 Chiều (Nhận Mới &amp; Đẩy Lên Google Sheets)</span>
          </button>

          {/* Individual Pull / Push Actions */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <button
              onClick={requestImportFromGoogleSheets}
              disabled={!isGoogleReady || !syncState.spreadsheetId || isProcessing}
              className="flex items-center justify-center gap-2 p-3 bg-white hover:bg-slate-50 text-slate-800 border border-slate-300 rounded-xl font-semibold text-xs sm:text-sm shadow-xs transition-colors disabled:opacity-50 disabled:cursor-not-allowed cursor-pointer"
            >
              <DownloadCloud className="w-4 h-4 text-emerald-600" />
              <span>Nạp Dữ Liệu Từ Google Sheets</span>
            </button>

            <button
              onClick={requestPushToGoogleSheets}
              disabled={Boolean(pushBlockedReason) || isProcessing}
              title={pushBlockedReason || 'Đẩy dữ liệu từ phần mềm lên Google Sheets'}
              className={`flex items-center justify-center gap-2 p-3 rounded-xl font-semibold text-xs sm:text-sm shadow-xs transition-colors ${
                pushBlockedReason
                  ? 'bg-rose-50 text-rose-500 border border-rose-200 cursor-not-allowed opacity-80'
                  : 'bg-emerald-600 hover:bg-emerald-700 text-white cursor-pointer'
              }`}
            >
              {pushBlockedReason ? <Lock className="w-4 h-4 text-rose-500" /> : <UploadCloud className="w-4 h-4" />}
              <span>Đẩy Dữ Liệu Lên Google Sheets</span>
            </button>
          </div>

          {/* Action notification */}
          {actionMessage && (
            <div className="p-3 bg-blue-50 border border-blue-200 rounded-lg text-xs text-blue-900 flex items-center gap-2">
              <RefreshCw className={`w-3.5 h-3.5 shrink-0 ${isProcessing ? 'animate-spin' : ''}`} />
              <span>{actionMessage}</span>
            </div>
          )}

          {/* Security Note */}
          <div className="p-3.5 bg-slate-50 border border-slate-200 rounded-xl text-xs text-slate-600 space-y-1">
            <div className="font-semibold text-slate-800 flex items-center gap-1.5">
              <ShieldCheck className="w-4 h-4 text-emerald-600" />
              <span>Cơ chế bảo vệ dữ liệu &amp; Đồng bộ 2 chiều</span>
            </div>
            <p>
              Phần mềm luôn yêu cầu nạp xong toàn bộ dữ liệu từ Google Sheets trước khi làm việc và khóa thao tác đẩy lên nếu quá trình nạp chưa hoàn tất.
            </p>
          </div>
        </div>

        {/* Footer */}
        <div className="px-6 py-4 bg-slate-100 border-t border-slate-200 flex justify-end">
          <button
            onClick={onClose}
            className="px-5 py-2 bg-slate-800 hover:bg-slate-900 text-white rounded-lg text-sm font-medium transition-colors cursor-pointer"
          >
            Đóng
          </button>
        </div>
      </div>

      {/* Confirmation Dialog */}
      {confirmDialog && confirmDialog.show && (
        <div className="fixed inset-0 z-60 flex items-center justify-center bg-black/50 p-4">
          <div className="bg-white rounded-xl shadow-xl max-w-md w-full p-5 space-y-4 border border-slate-200">
            <div className="flex items-center gap-3 text-emerald-700">
              <AlertCircle className="w-6 h-6" />
              <h3 className="font-bold text-slate-900 text-base">{confirmDialog.title}</h3>
            </div>
            <p className="text-sm text-slate-600 leading-relaxed">{confirmDialog.message}</p>
            <div className="flex justify-end gap-2 pt-2">
              <button
                onClick={() => setConfirmDialog(null)}
                disabled={isProcessing}
                className="px-4 py-2 text-sm font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-lg cursor-pointer"
              >
                Hủy bỏ
              </button>
              <button
                onClick={confirmDialog.action}
                disabled={isProcessing}
                className="px-4 py-2 text-sm font-bold text-white bg-emerald-600 hover:bg-emerald-700 rounded-lg shadow-xs flex items-center gap-1.5 cursor-pointer"
              >
                {isProcessing && <RefreshCw className="w-3.5 h-3.5 animate-spin" />}
                <span>Xác nhận đồng bộ</span>
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Legal Mismatch Confirm Dialog */}
      {showMismatchConfirmModal && showMismatchConfirmModal.show && (
        <div className="fixed inset-0 z-70 flex items-center justify-center bg-black/60 p-4 backdrop-blur-2xs">
          <div className="bg-white rounded-2xl shadow-2xl max-w-lg w-full p-6 space-y-4 border-2 border-red-500">
            <div className="flex items-start gap-3">
              <div className="p-2.5 bg-red-100 text-red-600 rounded-xl shrink-0">
                <AlertOctagon className="w-7 h-7" />
              </div>
              <div>
                <h3 className="font-black text-slate-900 text-base">Sai thông tin đơn vị / MST!</h3>
                <p className="text-sm font-semibold text-red-600">
                  File Google Sheets đang kết nối có thông tin pháp nhân khác với cài đặt hiện tại.
                </p>
              </div>
            </div>
            <div className="flex justify-end gap-3 pt-2">
              <button
                type="button"
                onClick={() => setShowMismatchConfirmModal(null)}
                disabled={isProcessing}
                className="px-4 py-2.5 text-xs font-bold text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-xl cursor-pointer"
              >
                Hủy bỏ
              </button>
              <button
                type="button"
                onClick={() => {
                  const act = showMismatchConfirmModal.action;
                  setShowMismatchConfirmModal(null);
                  act();
                }}
                disabled={isProcessing}
                className="px-4 py-2.5 text-xs font-bold text-white bg-red-600 hover:bg-red-700 rounded-xl shadow-md flex items-center gap-2 cursor-pointer"
              >
                <span>Tiếp tục đồng bộ</span>
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
