import React, { useState, useEffect, useCallback, useRef, useMemo } from 'react';
import {
  Lock,
  Eye,
  EyeOff,
  LogIn,
  AlertCircle,
  CheckCircle2,
  FileSpreadsheet,
  FolderPlus,
  RefreshCw,
  ExternalLink,
  FolderSearch,
  Search,
  X,
  AlertOctagon,
  KeyRound,
  UserCheck,
  Link2,
  LogOut,
  ShieldCheck,
  Loader2,
  Building2,
  Cloud,
  ArrowUpDown,
  Phone,
  Trash2
} from 'lucide-react';
import { useAuthRole, createNewDatabaseAdminUser } from '../context/AuthRoleContext';
import { SystemSettings, GoogleSyncState, UserRole } from '../types';
import {
  googleSignIn,
  logout,
  hasValidGoogleToken,
  getGoogleUserProfile
} from '../services/authService';
import {
  listDriveSpreadsheets,
  enrichDriveSpreadsheets,
  DriveSpreadsheetItem,
  DriveFolderInfo,
  fetchSpreadsheetDetails,
  fetchSpreadsheetLegalInfo,
  extractSpreadsheetId,
  createNewCompanySpreadsheet,
  ensureSpreadsheetInHRSalaryFolder,
  GOOGLE_DRIVE_FOLDER_NAME,
  FullPayrollData,
  markSpreadsheetHydrated,
  isSpreadsheetHydrated
} from '../services/googleSheetsService';

export interface HydrationStats {
  employees: number;
  dependents: number;
  timekeepings: number;
  allowances: number;
  meals: number;
  users: number;
}

interface LoginModalProps {
  isOpen: boolean;
  onClose?: () => void;
  settings: SystemSettings;
  syncState: GoogleSyncState;
  setSyncState: React.Dispatch<React.SetStateAction<GoogleSyncState>>;
  hydrationStatus: 'idle' | 'loading' | 'ready' | 'error';
  hydratedSpreadsheetId: string | null;
  hydrationError: string | null;
  hydrationStats: HydrationStats;
  onApplyNewCompanyData?: (
    newData: FullPayrollData,
    spreadsheetInfo?: { id: string; url: string; title: string; modifiedTime?: string | null }
  ) => void;
  onLoadDataFromSpreadsheet?: (spreadsheetId: string, spreadsheetName?: string) => Promise<boolean>;
}

export interface SavedDatabaseInfo {
  id: string;
  name: string;
  url: string;
  companyName?: string;
  taxCode?: string;
  ownerEmail?: string;
  source?: 'linked' | 'drive';
  savedAt?: string;
}

const SAVED_DATABASES_LIST_KEY = 'payroll_saved_databases_list';

export const getSavedDatabaseInfo = (): SavedDatabaseInfo | null => {
  try {
    const raw = localStorage.getItem('payroll_saved_database_info');
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && parsed.id && (parsed.url || parsed.name)) {
        return {
          id: parsed.id,
          name: parsed.name || 'Bảng tính Google Sheets',
          url: parsed.url || `https://docs.google.com/spreadsheets/d/${parsed.id}/edit`,
          companyName: parsed.companyName,
          taxCode: parsed.taxCode,
          ownerEmail: parsed.ownerEmail,
          source: parsed.source,
          savedAt: parsed.savedAt
        };
      }
    }
    const savedUrl = localStorage.getItem('payroll_saved_database_url');
    if (savedUrl) {
      const cleanId = extractSpreadsheetId(savedUrl);
      if (cleanId) {
        return {
          id: cleanId,
          name: 'Bảng tính đã kết nối trước đó',
          url: savedUrl
        };
      }
    }
  } catch (e) {
    console.warn('Lỗi đọc saved database info từ localStorage:', e);
  }
  return null;
};

export const getSavedDatabaseList = (): SavedDatabaseInfo[] => {
  try {
    const raw = localStorage.getItem(SAVED_DATABASES_LIST_KEY);
    let list: SavedDatabaseInfo[] = [];
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) {
        list = parsed
          .filter((item: any) => item && typeof item.id === 'string' && item.id.trim())
          .map((item: any) => ({
            id: item.id.trim(),
            name: item.name || 'Bảng tính Google Sheets',
            url: item.url || `https://docs.google.com/spreadsheets/d/${item.id.trim()}/edit`,
            companyName: item.companyName || undefined,
            taxCode: item.taxCode || undefined,
            ownerEmail: item.ownerEmail || undefined,
            source: item.source === 'drive' ? 'drive' : 'linked',
            savedAt: item.savedAt
          }));
      }
    }
    const lastSaved = getSavedDatabaseInfo();
    if (lastSaved && !list.some(item => item.id === lastSaved.id)) {
      list = [{ ...lastSaved, source: lastSaved.source || 'linked' }, ...list];
    }
    return list;
  } catch (e) {
    console.warn('Lỗi đọc danh sách cơ sở dữ liệu đã lưu:', e);
    return [];
  }
};

export const upsertSavedDatabaseToList = (info: {
  id: string;
  name?: string | null;
  url?: string | null;
  companyName?: string | null;
  taxCode?: string | null;
  ownerEmail?: string | null;
  source?: 'linked' | 'drive';
}): SavedDatabaseInfo[] => {
  try {
    if (!info.id) return getSavedDatabaseList();
    const cleanId = info.id.trim();
    const current = getSavedDatabaseList();
    const existing = current.find(item => item.id === cleanId);
    const updatedItem: SavedDatabaseInfo = {
      id: cleanId,
      name: info.name || existing?.name || 'Bảng tính Google Sheets',
      url: info.url || existing?.url || `https://docs.google.com/spreadsheets/d/${cleanId}/edit`,
      companyName: info.companyName || existing?.companyName || undefined,
      taxCode: info.taxCode || existing?.taxCode || undefined,
      ownerEmail: info.ownerEmail || existing?.ownerEmail || undefined,
      source: info.source || existing?.source || 'linked',
      savedAt: new Date().toISOString()
    };
    const nextList = [updatedItem, ...current.filter(item => item.id !== cleanId)];
    localStorage.setItem(SAVED_DATABASES_LIST_KEY, JSON.stringify(nextList));
    return nextList;
  } catch (e) {
    console.warn('Lỗi lưu danh sách cơ sở dữ liệu:', e);
    return [];
  }
};

export const removeSavedDatabaseFromList = (id: string): SavedDatabaseInfo[] => {
  try {
    const nextList = getSavedDatabaseList().filter(item => item.id !== id);
    localStorage.setItem(SAVED_DATABASES_LIST_KEY, JSON.stringify(nextList));
    const currentSaved = getSavedDatabaseInfo();
    if (currentSaved?.id === id) {
      localStorage.removeItem('payroll_saved_database_info');
      localStorage.removeItem('payroll_saved_database_url');
    }
    return nextList;
  } catch (e) {
    console.warn('Lỗi xóa cơ sở dữ liệu khỏi danh sách đã lưu:', e);
    return [];
  }
};

export const saveDatabaseConnectionToStorage = (info: {
  id: string;
  name?: string | null;
  url?: string | null;
  companyName?: string | null;
  taxCode?: string | null;
  ownerEmail?: string | null;
  source?: 'linked' | 'drive';
}) => {
  try {
    if (!info.id) return;
    const url = info.url || `https://docs.google.com/spreadsheets/d/${info.id}/edit`;
    const payload: SavedDatabaseInfo = {
      id: info.id,
      name: info.name || 'Bảng tính Google Sheets',
      url,
      companyName: info.companyName || undefined,
      taxCode: info.taxCode || undefined,
      ownerEmail: info.ownerEmail || undefined,
      source: info.source,
      savedAt: new Date().toISOString()
    };
    localStorage.setItem('payroll_saved_database_info', JSON.stringify(payload));
    localStorage.setItem('payroll_saved_database_url', url);

    // Nếu là link đã gán hoặc đã nằm trong danh sách lưu thì cập nhật lại danh sách lưu trữ
    const existingList = getSavedDatabaseList();
    if (info.source === 'linked' || existingList.some(item => item.id === info.id)) {
      upsertSavedDatabaseToList({ ...info, url });
    }
  } catch (e) {
    console.warn('Lỗi lưu saved database info vào localStorage:', e);
  }
};

const getRoleShortLabel = (role: UserRole) => {
  switch (role) {
    case 'admin':
      return 'Admin (Quản trị hệ thống)';
    case 'accountant':
      return 'Kế toán trưởng';
    case 'payroll':
      return 'Kế toán tiền lương';
    default:
      return 'Nhân viên';
  }
};

export const LoginModal: React.FC<LoginModalProps> = ({
  isOpen,
  onClose,
  settings,
  syncState,
  setSyncState,
  hydrationStatus,
  hydratedSpreadsheetId,
  hydrationError,
  hydrationStats,
  onApplyNewCompanyData,
  onLoadDataFromSpreadsheet
}) => {
  const {
    users,
    login,
    validateCredentials,
    resetOfficialAdminPassword,
    resetOfficialUsersForNewDatabase,
    isAuthenticated
  } = useAuthRole();

  const [username, setUsername] = useState('admin');
  const [password, setPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [isPasswordUnlocked, setIsPasswordUnlocked] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [successMessage, setSuccessMessage] = useState<string | null>(null);

  const [showForgotPasswordConfirmModal, setShowForgotPasswordConfirmModal] = useState(false);
  const [showForgotPasswordNoticeModal, setShowForgotPasswordNoticeModal] = useState(false);

  const savedDb = getSavedDatabaseInfo();
  const googleProfile = getGoogleUserProfile();
  const isGoogleConnectedValid = syncState.isConnected && hasValidGoogleToken();

  const [isGoogleProcessing, setIsGoogleProcessing] = useState(false);
  const [isLoadingFiles, setIsLoadingFiles] = useState(false);
  const [driveFiles, setDriveFiles] = useState<DriveSpreadsheetItem[]>([]);
  const [savedLinkedDbs, setSavedLinkedDbs] = useState<SavedDatabaseInfo[]>(() => getSavedDatabaseList());
  const [hrSalaryFolder, setHrSalaryFolder] = useState<DriveFolderInfo | null>(null);
  const [customSheetInput, setCustomSheetInput] = useState('');
  const [fileSearchQuery, setFileSearchQuery] = useState('');

  const [selectedFileId, setSelectedFileId] = useState<string | null>(() => {
    return syncState.spreadsheetId || savedDb?.id || null;
  });
  const [selectedFileName, setSelectedFileName] = useState<string | null>(() => {
    return syncState.spreadsheetName || savedDb?.name || null;
  });
  const [selectedFileUrl, setSelectedFileUrl] = useState<string | null>(() => {
    return syncState.spreadsheetUrl || savedDb?.url || null;
  });

  // New Company Form state
  const [showCreateCompanyForm, setShowCreateCompanyForm] = useState(false);
  const [newCompanyName, setNewCompanyName] = useState('');
  const [newCompanyTaxCode, setNewCompanyTaxCode] = useState('');
  const [newCompanyDirector, setNewCompanyDirector] = useState('');
  const [newCompanyAccountant, setNewCompanyAccountant] = useState('');
  const [newCompanyAddress, setNewCompanyAddress] = useState('');
  const [newCompanyPhone, setNewCompanyPhone] = useState('');

  const autoScannedOnOpenRef = useRef(false);
  const autoHydratedIdRef = useRef<string | null>(null);
  const passwordInputRef = useRef<HTMLInputElement | null>(null);

  // Ensure demo mode is cleared on login screen & reset password input cleanly
  useEffect(() => {
    if (!isOpen) {
      autoScannedOnOpenRef.current = false;
      autoHydratedIdRef.current = null;
      return;
    }
    try {
      localStorage.setItem('payroll_is_demo_mode', 'false');
    } catch (_) {}
    setPassword('');
    setShowPassword(false);
    setIsPasswordUnlocked(false);
    setErrorMessage(null);
    setShowForgotPasswordConfirmModal(false);
    setShowForgotPasswordNoticeModal(false);

    setSavedLinkedDbs(getSavedDatabaseList());

    const currentSaved = getSavedDatabaseInfo();
    if (syncState.spreadsheetId) {
      setSelectedFileId(syncState.spreadsheetId);
      setSelectedFileName(syncState.spreadsheetName || currentSaved?.name || 'Bảng tính Google Sheets');
      setSelectedFileUrl(syncState.spreadsheetUrl || currentSaved?.url || `https://docs.google.com/spreadsheets/d/${syncState.spreadsheetId}/edit`);
    } else if (currentSaved?.id) {
      setSelectedFileId(currentSaved.id);
      setSelectedFileName(currentSaved.name);
      setSelectedFileUrl(currentSaved.url);
    }
  }, [isOpen, syncState.spreadsheetId, syncState.spreadsheetName, syncState.spreadsheetUrl]);

  // Keep username synced if synced user list changes
  useEffect(() => {
    if (!users || users.length === 0) return;
    const exists = users.some(u => u.username.toLowerCase() === username.trim().toLowerCase());
    if (!exists) {
      setUsername(users[0].username);
    }
  }, [users]);

  // Helper: scan HR-Salary folder on Google Drive and enrich companyName/taxCode (+ refresh saved linked DBs)
  const handleLoadDriveFiles = useCallback(async () => {
    if (!hasValidGoogleToken()) return;
    setIsLoadingFiles(true);
    setErrorMessage(null);
    try {
      const { folder, files } = await listDriveSpreadsheets();
      setHrSalaryFolder(folder);
      setDriveFiles(files);

      let enrichedDriveFiles = files;
      if (files.length > 0) {
        enrichedDriveFiles = await enrichDriveSpreadsheets(files);
        setDriveFiles(enrichedDriveFiles);
      }

      // Cập nhật thông tin đơn vị & MST cho các cơ sở dữ liệu đã lưu từ link ngoài thư mục
      const driveIdSet = new Set(enrichedDriveFiles.map(f => f.id));
      const currentSavedList = getSavedDatabaseList();
      if (currentSavedList.length > 0) {
        const refreshedSaved = await Promise.all(
          currentSavedList.map(async item => {
            const driveMatch = enrichedDriveFiles.find(d => d.id === item.id);
            if (driveMatch) {
              return {
                ...item,
                name: driveMatch.name || item.name,
                url: driveMatch.webViewLink || item.url,
                companyName: driveMatch.companyName || item.companyName,
                taxCode: driveMatch.taxCode || item.taxCode,
                ownerEmail: driveMatch.ownerEmail || item.ownerEmail
              };
            }
            if (!driveIdSet.has(item.id)) {
              try {
                const legal = await fetchSpreadsheetLegalInfo(item.id);
                if (legal) {
                  return {
                    ...item,
                    name: legal.title || item.name,
                    companyName: legal.companyName || item.companyName,
                    taxCode: legal.taxCode || item.taxCode
                  };
                }
              } catch (_) {}
            }
            return item;
          })
        );
        try {
          localStorage.setItem(SAVED_DATABASES_LIST_KEY, JSON.stringify(refreshedSaved));
        } catch (_) {}
        setSavedLinkedDbs(refreshedSaved);
      }
    } catch (err: any) {
      console.warn('Lỗi khi tải danh sách file Google Drive:', err);
      setErrorMessage(`Không thể quét Google Drive: ${err?.message || 'Vui lòng kiểm tra lại kết nối Google.'}`);
    } finally {
      setIsLoadingFiles(false);
    }
  }, []);

  const inFlightTriggerIdRef = useRef<string | null>(null);

  // Load full data from selected spreadsheet ID
  const triggerLoadDatabase = useCallback(
    async (fileId: string, fileName?: string | null, fileUrl?: string | null) => {
      if (!fileId || !onLoadDataFromSpreadsheet) return false;
      if (!hasValidGoogleToken()) {
        setErrorMessage('Bạn cần đăng nhập tài khoản Google Drive trước khi nạp dữ liệu!');
        return false;
      }
      if (inFlightTriggerIdRef.current === fileId) {
        return false;
      }

      inFlightTriggerIdRef.current = fileId;
      try {
        const resolvedUrl = fileUrl || `https://docs.google.com/spreadsheets/d/${fileId}/edit`;
        setSelectedFileId(fileId);
        if (fileName) setSelectedFileName(fileName);
        setSelectedFileUrl(resolvedUrl);
        setErrorMessage(null);
        saveDatabaseConnectionToStorage({
          id: fileId,
          name: fileName || 'Bảng tính Google Sheets',
          url: resolvedUrl
        });

        const ok = await onLoadDataFromSpreadsheet(fileId, fileName || undefined);
        if (ok) {
          setSuccessMessage(`Đã nhận toàn bộ dữ liệu từ "${fileName || fileId}" thành công!`);
          setTimeout(() => setSuccessMessage(null), 3000);
        }
        return ok;
      } finally {
        if (inFlightTriggerIdRef.current === fileId) {
          inFlightTriggerIdRef.current = null;
        }
      }
    },
    [onLoadDataFromSpreadsheet]
  );

  // Auto-scan Drive & auto-hydrate pre-selected DB when modal opens with a valid Google session
  useEffect(() => {
    if (!isOpen || !isGoogleConnectedValid) return;

    if (!autoScannedOnOpenRef.current) {
      autoScannedOnOpenRef.current = true;
      handleLoadDriveFiles();
    }

    if (
      selectedFileId &&
      autoHydratedIdRef.current !== selectedFileId &&
      hydrationStatus !== 'loading' &&
      !(hydrationStatus === 'ready' && hydratedSpreadsheetId === selectedFileId && isSpreadsheetHydrated(selectedFileId))
    ) {
      autoHydratedIdRef.current = selectedFileId;
      triggerLoadDatabase(selectedFileId, selectedFileName, selectedFileUrl);
    }
  }, [
    isOpen,
    isGoogleConnectedValid,
    selectedFileId,
    selectedFileName,
    selectedFileUrl,
    hydrationStatus,
    hydratedSpreadsheetId,
    handleLoadDriveFiles,
    triggerLoadDatabase
  ]);

  // Step 1: Google Sign-in / Switch Google Account
  const handleGoogleSignIn = async () => {
    setIsGoogleProcessing(true);
    setErrorMessage(null);
    try {
      const res = await googleSignIn();
      if (res) {
        const isDifferentGoogleAccount =
          Boolean(syncState.userEmail) &&
          Boolean(res.user.email) &&
          syncState.userEmail!.toLowerCase() !== res.user.email!.toLowerCase();

        if (isDifferentGoogleAccount) {
          markSpreadsheetHydrated(null, false);
          autoHydratedIdRef.current = null;
        }

        // Prevent useEffect from firing a duplicate scan & hydrate right after setSyncState flips isConnected=true
        autoScannedOnOpenRef.current = true;
        if (selectedFileId) {
          autoHydratedIdRef.current = selectedFileId;
        }

        localStorage.setItem('payroll_is_demo_mode', 'false');
        setSyncState(prev => ({
          ...prev,
          isConnected: true,
          isDemoMode: false,
          userEmail: res.user.email,
          userDisplayName: res.user.displayName,
          ...(isDifferentGoogleAccount
            ? { isDataLoaded: false, loadedSpreadsheetId: null }
            : {}),
          syncMessage: `Đã kết nối tài khoản Google: ${res.user.email}`
        }));
        setSuccessMessage(`Đã kết nối Google: ${res.user.displayName || res.user.email}`);
        setTimeout(() => setSuccessMessage(null), 3000);

        await handleLoadDriveFiles();

        if (selectedFileId) {
          autoHydratedIdRef.current = selectedFileId;
          await triggerLoadDatabase(selectedFileId, selectedFileName, selectedFileUrl);
        }
      }
    } catch (err: any) {
      console.error('Google sign in error:', err);
      if (err?.code !== 'auth/popup-closed-by-user') {
        setErrorMessage(`Đăng nhập Google không thành công: ${err?.message || 'Lỗi xác thực'}`);
      }
    } finally {
      setIsGoogleProcessing(false);
    }
  };

  const handleGoogleLogout = async () => {
    try {
      await logout();
      markSpreadsheetHydrated(null, false);
      autoScannedOnOpenRef.current = false;
      autoHydratedIdRef.current = null;
      setSyncState(prev => ({
        ...prev,
        isConnected: false,
        userEmail: null,
        userDisplayName: null,
        isDataLoaded: false,
        loadedSpreadsheetId: null,
        syncMessage: 'Đã ngắt kết nối tài khoản Google.'
      }));
      setDriveFiles([]);
      setSuccessMessage('Đã ngắt kết nối tài khoản Google.');
      setTimeout(() => setSuccessMessage(null), 2500);
    } catch (err: any) {
      setErrorMessage(`Lỗi khi ngắt kết nối Google: ${err.message}`);
    }
  };

  // Step 2a: Select an existing DB from HR-Salary list & load all data immediately
  const handleSelectAndConnectDb = async (file: DriveSpreadsheetItem) => {
    if (!isGoogleConnectedValid) {
      setErrorMessage('Vui lòng kết nối tài khoản Google ở Bước 1 trước.');
      return;
    }
    const fileUrl = file.webViewLink || `https://docs.google.com/spreadsheets/d/${file.id}/edit`;
    autoHydratedIdRef.current = file.id;
    await triggerLoadDatabase(file.id, file.name, fileUrl);
  };

  // Step 2b: Connect via direct link / ID & persist into saved database list for future selection
  const handleConnectCustomSheet = async () => {
    if (!customSheetInput.trim()) return;
    if (!isGoogleConnectedValid) {
      setErrorMessage('Vui lòng kết nối tài khoản Google ở Bước 1 trước.');
      return;
    }
    setIsGoogleProcessing(true);
    setErrorMessage(null);
    try {
      const cleanId = extractSpreadsheetId(customSheetInput);
      const details = await fetchSpreadsheetDetails(cleanId);
      const legalInfo = await fetchSpreadsheetLegalInfo(cleanId).catch(() => null);

      let moved = false;
      try {
        const moveRes = await ensureSpreadsheetInHRSalaryFolder(cleanId);
        setHrSalaryFolder(moveRes.folder);
        moved = moveRes.moved;
      } catch (moveErr) {
        console.warn('Không thể di chuyển bảng tính chia sẻ vào thư mục HR-Salary, vẫn tiếp tục lưu link:', moveErr);
      }

      // Lưu ngay vào danh sách cơ sở dữ liệu để lựa chọn cho các lần đăng nhập sau
      const nextSavedList = upsertSavedDatabaseToList({
        id: details.id,
        name: details.title,
        url: details.url,
        companyName: legalInfo?.companyName || undefined,
        taxCode: legalInfo?.taxCode || undefined,
        source: 'linked'
      });
      setSavedLinkedDbs(nextSavedList);
      saveDatabaseConnectionToStorage({
        id: details.id,
        name: details.title,
        url: details.url,
        companyName: legalInfo?.companyName || undefined,
        taxCode: legalInfo?.taxCode || undefined,
        source: 'linked'
      });

      setCustomSheetInput('');
      autoHydratedIdRef.current = details.id;
      const loadedOk = await triggerLoadDatabase(details.id, details.title, details.url);
      if (loadedOk) {
        setSuccessMessage(
          moved
            ? `Đã kết nối "${details.title}", lưu vào danh sách cơ sở dữ liệu (thư mục ${GOOGLE_DRIVE_FOLDER_NAME}) và nạp xong dữ liệu!`
            : `Đã kết nối "${details.title}" và lưu vào danh sách cơ sở dữ liệu để lựa chọn sau này!`
        );
      }
      handleLoadDriveFiles();
    } catch (err: any) {
      setErrorMessage(`Không thể kết nối bảng tính từ link/ID: ${err?.message || 'Kiểm tra quyền truy cập'}`);
    } finally {
      setIsGoogleProcessing(false);
    }
  };

  const handleRemoveSavedLink = (dbId: string, dbLabel: string) => {
    const nextList = removeSavedDatabaseFromList(dbId);
    setSavedLinkedDbs(nextList);
    if (selectedFileId === dbId && !driveFiles.some(f => f.id === dbId)) {
      setSelectedFileId(null);
      setSelectedFileName(null);
      setSelectedFileUrl(null);
    }
    setSuccessMessage(`Đã xóa "${dbLabel}" khỏi danh sách link đã lưu trên trình duyệt.`);
    setTimeout(() => setSuccessMessage(null), 3000);
  };

  // Step 2c: Create new DB in HR-Salary
  const handleCreateNewCompanyDatabase = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!isGoogleConnectedValid) {
      setErrorMessage('Vui lòng đăng nhập Google Drive ở Bước 1 trước khi tạo cơ sở dữ liệu.');
      return;
    }
    if (!newCompanyName.trim()) {
      setErrorMessage('Vui lòng nhập tên công ty / doanh nghiệp mới!');
      return;
    }

    setIsGoogleProcessing(true);
    setErrorMessage(null);
    try {
      const defaultUsers = createNewDatabaseAdminUser();
      const res = await createNewCompanySpreadsheet(
        {
          companyName: newCompanyName.trim(),
          taxCode: newCompanyTaxCode.trim(),
          directorName: newCompanyDirector.trim(),
          chiefAccountantName: newCompanyAccountant.trim(),
          address: newCompanyAddress.trim(),
          phoneNumber: newCompanyPhone.trim(),
          currentYear: new Date().getFullYear(),
          currentMonth: new Date().getMonth() + 1
        },
        defaultUsers
      );

      resetOfficialUsersForNewDatabase();
      setSelectedFileId(res.id);
      setSelectedFileName(res.title);
      setSelectedFileUrl(res.url);
      setHrSalaryFolder(res.folder);
      autoHydratedIdRef.current = res.id;
      saveDatabaseConnectionToStorage({ id: res.id, name: res.title, url: res.url });

      if (onApplyNewCompanyData) {
        onApplyNewCompanyData(res.cleanData, {
          id: res.id,
          url: res.url,
          title: res.title,
          modifiedTime: res.modifiedTime
        });
      }

      setShowCreateCompanyForm(false);
      setNewCompanyName('');
      setNewCompanyTaxCode('');
      setNewCompanyDirector('');
      setNewCompanyAccountant('');
      setNewCompanyAddress('');
      setNewCompanyPhone('');
      setUsername('admin');
      setSuccessMessage(`Đã tạo mới cơ sở dữ liệu "${res.title}" trong thư mục ${GOOGLE_DRIVE_FOLDER_NAME} và nạp sẵn sàng!`);
      handleLoadDriveFiles();
    } catch (err: any) {
      console.error('Lỗi tạo mới cơ sở dữ liệu:', err);
      setErrorMessage(`Tạo mới cơ sở dữ liệu thất bại: ${err?.message || 'Lỗi kết nối Google Sheets'}`);
    } finally {
      setIsGoogleProcessing(false);
    }
  };

  // Hydration readiness flags
  const isHydratedForSelected =
    Boolean(selectedFileId) &&
    hydrationStatus === 'ready' &&
    hydratedSpreadsheetId === selectedFileId &&
    isSpreadsheetHydrated(selectedFileId);

  const isLoadingSelected = Boolean(selectedFileId) && hydrationStatus === 'loading';

  const canLogin =
    isGoogleConnectedValid &&
    Boolean(selectedFileId) &&
    isHydratedForSelected &&
    !isGoogleProcessing;

  type CombinedDatabaseItem = DriveSpreadsheetItem & {
    isSavedLink?: boolean;
    inDriveFolder?: boolean;
  };

  const combinedDatabaseFiles = useMemo<CombinedDatabaseItem[]>(() => {
    const driveIdSet = new Set(driveFiles.map(f => f.id));
    const savedIdSet = new Set(savedLinkedDbs.map(s => s.id));

    const merged: CombinedDatabaseItem[] = driveFiles.map(f => ({
      ...f,
      inDriveFolder: true,
      isSavedLink: savedIdSet.has(f.id)
    }));

    savedLinkedDbs.forEach(saved => {
      if (!driveIdSet.has(saved.id)) {
        merged.push({
          id: saved.id,
          name: saved.name,
          webViewLink: saved.url,
          modifiedTime: saved.savedAt,
          companyName: saved.companyName,
          taxCode: saved.taxCode,
          ownerEmail: saved.ownerEmail,
          isSavedLink: true,
          inDriveFolder: false
        });
      }
    });

    return merged;
  }, [driveFiles, savedLinkedDbs]);

  const selectedDriveMeta = combinedDatabaseFiles.find(f => f.id === selectedFileId);
  const displayCompanyName =
    selectedDriveMeta?.companyName || settings.companyName || selectedFileName || 'Chưa chọn doanh nghiệp';
  const displayTaxCode = selectedDriveMeta?.taxCode || settings.taxCode || '---';

  // Reset admin password modal handlers
  const handleConfirmResetOfficialAdminPassword = () => {
    setShowForgotPasswordConfirmModal(false);
    resetOfficialAdminPassword();
    setPassword('');
    setErrorMessage(null);
    setShowForgotPasswordNoticeModal(true);
  };

  // Step 3: Submit Software Login (Strictly gated)
  const handleLoginSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setErrorMessage(null);

    if (!isGoogleConnectedValid) {
      setErrorMessage('Bắt buộc phải đăng nhập tài khoản Google Drive (Bước 1) trước khi đăng nhập phần mềm.');
      return;
    }

    if (!selectedFileId) {
      setErrorMessage('Bắt buộc phải chọn hoặc tạo mới Cơ sở dữ liệu (Bước 2) trước khi đăng nhập.');
      return;
    }

    if (!isHydratedForSelected) {
      setErrorMessage('Dữ liệu từ Google Sheets chưa được nạp xong. Vui lòng đợi hoặc bấm "Nạp lại từ Google Sheets" ở Bước 2.');
      return;
    }

    const validation = validateCredentials(username, password, false);
    if (!validation.success) {
      setErrorMessage(validation.error || 'Tên đăng nhập hoặc mật khẩu không chính xác!');
      return;
    }

    const result = login(username, password, false);
    if (!result.success) {
      setErrorMessage(result.error || 'Đăng nhập không thành công!');
      return;
    }

    setPassword('');
    if (onClose) onClose();
  };

  const filteredFiles = combinedDatabaseFiles.filter(f => {
    const q = fileSearchQuery.trim().toLowerCase();
    if (!q) return true;
    return (
      f.name.toLowerCase().includes(q) ||
      (f.companyName || '').toLowerCase().includes(q) ||
      (f.taxCode || '').toLowerCase().includes(q) ||
      f.id.toLowerCase().includes(q)
    );
  });

  if (!isOpen) return null;

  return (
    <div
      className={`fixed inset-0 z-50 overflow-y-auto overflow-x-hidden flex items-start lg:items-center justify-center p-3 sm:p-6 ${
        isAuthenticated ? 'bg-slate-900/65 backdrop-blur-xs' : 'bg-slate-50'
      }`}
    >
      <div className="w-full max-w-5xl min-w-0 my-auto space-y-4">
        {/* Top Software Information Header Banner */}
        <header className="bg-[#0e1024] text-white rounded-2xl p-4 sm:px-5 sm:py-3.5 shadow-md border border-slate-800/80 flex flex-col lg:flex-row lg:items-center justify-between gap-3.5 min-w-0">
          <div className="flex items-center gap-3 sm:gap-3.5 min-w-0 flex-1">
            <div className="w-10 h-10 sm:w-11 sm:h-11 rounded-xl bg-violet-600 text-white flex items-center justify-center shrink-0 shadow-xs">
              <Building2 className="w-5 h-5" />
            </div>
            <div className="min-w-0 flex-1">
              <h1 className="text-sm sm:text-lg font-bold text-white tracking-tight leading-snug break-words">
                Phần mềm Tính Lương &amp; Quản lý Tiền Công
              </h1>
              <p className="text-xs text-slate-300 leading-snug break-words">
                Đồng bộ thời gian thực Google Drive / Google Sheets
              </p>
            </div>
          </div>

          <div className="flex flex-col sm:flex-row sm:items-center gap-2 w-full lg:w-auto min-w-0">
            <div className="flex flex-col sm:flex-row sm:items-center bg-[#181b34] border border-slate-700/60 p-1 rounded-xl gap-1 w-full lg:w-auto min-w-0">
              <div className="flex items-center justify-center sm:justify-start gap-2 px-3 py-2 rounded-lg bg-white text-slate-900 text-xs font-semibold shadow-xs sm:whitespace-nowrap text-center">
                <Cloud className="w-3.5 h-3.5 text-slate-800 shrink-0" />
                <span>Dữ liệu Doanh nghiệp (Google Drive)</span>
              </div>
              <div
                className={`flex items-center justify-center sm:justify-start gap-1.5 px-3 py-1.5 sm:py-2 rounded-lg text-xs font-medium sm:whitespace-nowrap text-center ${
                  isHydratedForSelected ? 'text-emerald-300' : 'text-slate-300'
                }`}
              >
                <ArrowUpDown className="w-3.5 h-3.5 shrink-0" />
                <span>{isHydratedForSelected ? 'Đồng bộ 2 chiều · Sẵn sàng' : 'Bắt buộc kết nối & nạp dữ liệu'}</span>
              </div>
            </div>

            {isAuthenticated && onClose && (
              <button
                type="button"
                onClick={onClose}
                className="inline-flex items-center justify-center gap-1.5 px-3 py-2 bg-slate-800 hover:bg-slate-700 text-slate-100 border border-slate-700 rounded-xl text-xs font-semibold cursor-pointer shrink-0"
              >
                <X className="w-4 h-4" />
                <span>Đóng</span>
              </button>
            )}
          </div>
        </header>

        {/* Global Alert Messages */}
        {errorMessage && (
          <div className="p-3.5 bg-rose-50 border border-rose-300 text-rose-800 rounded-xl text-xs font-semibold flex items-center gap-2.5 shadow-xs">
            <AlertCircle className="w-4 h-4 shrink-0 text-rose-600" />
            <span className="flex-1">{errorMessage}</span>
            <button
              type="button"
              onClick={() => setErrorMessage(null)}
              className="text-rose-400 hover:text-rose-700 cursor-pointer"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        )}

        {successMessage && (
          <div className="p-3.5 bg-emerald-50 border border-emerald-300 text-emerald-800 rounded-xl text-xs font-semibold flex items-center gap-2.5 shadow-xs">
            <CheckCircle2 className="w-4 h-4 shrink-0 text-emerald-600" />
            <span className="flex-1">{successMessage}</span>
          </div>
        )}

        {/* Two-Column 3-Step Grid matching reference design */}
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 sm:gap-5 items-start min-w-0">
          {/* LEFT COLUMN (7 cols): Step 1 + Step 2 */}
          <div className="lg:col-span-7 space-y-4 sm:space-y-5 min-w-0">
            {/* CARD 1: Google Account Connection (Mandatory) */}
            <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs p-4 sm:p-5 space-y-4 min-w-0">
              <div className="flex items-center justify-between gap-3 flex-wrap">
                <div className="flex items-center gap-2.5 min-w-0">
                  <span className="w-6 h-6 rounded-full bg-slate-900 text-white text-xs font-bold flex items-center justify-center shrink-0 tabular-nums">
                    1
                  </span>
                  <h2 className="text-sm sm:text-base font-bold text-slate-900 leading-snug">
                    Kết nối tài khoản Google (Bắt buộc)
                  </h2>
                </div>

                {isGoogleConnectedValid ? (
                  <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full bg-emerald-50 border border-emerald-200 text-emerald-700 text-xs font-semibold">
                    <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600" />
                    <span>Đã kết nối Google</span>
                  </span>
                ) : (
                  <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full bg-amber-50 border border-amber-200 text-amber-800 text-xs font-semibold">
                    <AlertCircle className="w-3.5 h-3.5 text-amber-600" />
                    <span>Chưa kết nối Google</span>
                  </span>
                )}
              </div>

              {isGoogleConnectedValid ? (
                <div className="rounded-xl border border-slate-200 bg-slate-50/70 px-4 py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                  <div className="min-w-0">
                    <div className="text-sm font-bold text-slate-900 truncate">
                      {googleProfile.displayName || syncState.userDisplayName || 'Tài khoản Google Drive'}
                    </div>
                    <div className="text-xs font-mono text-slate-500 truncate">
                      {googleProfile.email || syncState.userEmail}
                    </div>
                  </div>
                  <div className="flex items-center gap-2 flex-wrap shrink-0">
                    <button
                      type="button"
                      onClick={handleGoogleSignIn}
                      disabled={isGoogleProcessing}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-white hover:bg-slate-50 text-slate-700 border border-slate-300 rounded-lg text-xs font-semibold shadow-2xs transition-colors cursor-pointer whitespace-nowrap disabled:opacity-60"
                    >
                      <LogOut className="w-3.5 h-3.5 text-slate-500" />
                      <span>Đổi tài khoản Google</span>
                    </button>
                    <button
                      type="button"
                      onClick={handleGoogleLogout}
                      disabled={isGoogleProcessing}
                      title="Ngắt kết nối Google hiện tại"
                      className="px-2.5 py-1.5 text-xs font-semibold text-rose-600 hover:bg-rose-50 border border-rose-200 rounded-lg transition-colors cursor-pointer"
                    >
                      Ngắt
                    </button>
                  </div>
                </div>
              ) : (
                <div className="rounded-xl border border-amber-200 bg-amber-50/60 p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                  <div className="space-y-0.5 text-xs text-slate-700">
                    <div className="font-semibold text-slate-900">
                      Bắt buộc đăng nhập Google Drive trước khi vào phần mềm
                    </div>
                    <div className="text-slate-600">
                      Cấp quyền đọc/ghi Google Drive & Google Sheets để nạp và đồng bộ 2 chiều dữ liệu doanh nghiệp.
                    </div>
                  </div>
                  {/* Official Google Sign-in Button */}
                  <button
                    type="button"
                    onClick={handleGoogleSignIn}
                    disabled={isGoogleProcessing}
                    className="w-full sm:w-auto inline-flex items-center justify-center gap-2.5 px-4 py-2.5 bg-white text-slate-700 text-xs sm:text-sm font-semibold rounded-lg border border-slate-300 shadow-xs hover:bg-slate-50 active:bg-slate-100 transition-all cursor-pointer shrink-0 whitespace-nowrap disabled:opacity-60"
                  >
                    {isGoogleProcessing ? (
                      <RefreshCw className="w-4 h-4 animate-spin text-slate-500" />
                    ) : (
                      <svg className="w-4 h-4 shrink-0" viewBox="0 0 48 48">
                        <path fill="#EA4335" d="M24 9.5c3.54 0 6.71 1.22 9.21 3.6l6.85-6.85C35.9 2.38 30.47 0 24 0 14.62 0 6.51 5.38 2.56 13.22l7.98 6.19C12.43 13.72 17.74 9.5 24 9.5z"/>
                        <path fill="#4285F4" d="M46.98 24.55c0-1.57-.15-3.09-.38-4.55H24v9.02h12.94c-.58 2.96-2.26 5.48-4.78 7.18l7.73 6c4.51-4.18 7.09-10.36 7.09-17.65z"/>
                        <path fill="#FBBC05" d="M10.53 28.59c-.48-1.45-.76-2.99-.76-4.59s.27-3.14.76-4.59l-7.98-6.19C.92 16.46 0 20.12 0 24c0 3.88.92 7.54 2.56 10.78l7.97-6.19z"/>
                        <path fill="#34A853" d="M24 48c6.48 0 11.93-2.13 15.89-5.81l-7.73-6c-2.15 1.45-4.92 2.3-8.16 2.3-6.26 0-11.57-4.22-13.47-9.91l-7.98 6.19C6.51 42.62 14.62 48 24 48z"/>
                      </svg>
                    )}
                    <span>Đăng nhập với Google</span>
                  </button>
                </div>
              )}
            </section>

            {/* CARD 2: Select or Create Payroll Database */}
            <section
              className={`bg-white rounded-2xl border border-slate-200/90 shadow-xs p-4 sm:p-5 space-y-4 min-w-0 transition-opacity ${
                !isGoogleConnectedValid ? 'opacity-70' : ''
              }`}
            >
              <div className="flex items-center justify-between gap-2 flex-wrap">
                <div className="flex items-center gap-2.5 min-w-0">
                  <span className="w-6 h-6 rounded-full bg-slate-900 text-white text-xs font-bold flex items-center justify-center shrink-0 tabular-nums">
                    2
                  </span>
                  <h2 className="text-sm sm:text-base font-bold text-slate-900 leading-snug">
                    Chọn hoặc tạo Cơ sở dữ liệu Bảng lương
                  </h2>
                </div>
                {selectedFileUrl && isGoogleConnectedValid && (
                  <a
                    href={selectedFileUrl}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="inline-flex items-center gap-1 text-xs font-semibold text-emerald-700 hover:underline"
                  >
                    <span>Mở Sheets</span>
                    <ExternalLink className="w-3 h-3" />
                  </a>
                )}
              </div>

              {/* Action buttons */}
              <div className="flex flex-wrap items-center gap-2.5">
                <button
                  type="button"
                  onClick={handleLoadDriveFiles}
                  disabled={!isGoogleConnectedValid || isLoadingFiles || isGoogleProcessing}
                  className="inline-flex items-center gap-2 px-3.5 py-2 bg-white hover:bg-slate-50 text-slate-700 border border-slate-300 rounded-lg text-xs font-semibold shadow-2xs transition-colors cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed whitespace-nowrap"
                >
                  {isLoadingFiles ? (
                    <RefreshCw className="w-4 h-4 animate-spin text-violet-600" />
                  ) : (
                    <FolderSearch className="w-4 h-4 text-violet-600" />
                  )}
                  <span>Quét Google Drive</span>
                </button>

                <button
                  type="button"
                  onClick={() => setShowCreateCompanyForm(prev => !prev)}
                  disabled={!isGoogleConnectedValid || isGoogleProcessing}
                  className="inline-flex items-center gap-2 px-3.5 py-2 bg-violet-600 hover:bg-violet-700 text-white rounded-lg text-xs font-bold shadow-xs transition-colors cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed whitespace-nowrap"
                >
                  <FolderPlus className="w-4 h-4" />
                  <span>Tạo cơ sở dữ liệu mới</span>
                </button>
              </div>

              {/* Create New Company DB Drawer */}
              {showCreateCompanyForm && isGoogleConnectedValid && (
                <form
                  onSubmit={handleCreateNewCompanyDatabase}
                  className="p-4 rounded-xl border border-violet-200 bg-violet-50/50 space-y-3"
                >
                  <div className="flex items-center justify-between">
                    <span className="text-xs font-bold text-violet-950">
                      Khởi tạo cơ sở dữ liệu công ty mới trong thư mục {GOOGLE_DRIVE_FOLDER_NAME}
                    </span>
                    <button
                      type="button"
                      onClick={() => setShowCreateCompanyForm(false)}
                      className="text-slate-400 hover:text-slate-700 cursor-pointer"
                    >
                      <X className="w-4 h-4" />
                    </button>
                  </div>
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 text-xs">
                    <input
                      type="text"
                      required
                      placeholder="Tên công ty / Đơn vị *"
                      value={newCompanyName}
                      onChange={e => setNewCompanyName(e.target.value)}
                      className="sm:col-span-2 px-3 py-2 bg-white border border-slate-300 rounded-lg text-slate-900 focus:ring-2 focus:ring-violet-500 focus:outline-none"
                    />
                    <input
                      type="text"
                      placeholder="Mã số thuế (MST)"
                      value={newCompanyTaxCode}
                      onChange={e => setNewCompanyTaxCode(e.target.value)}
                      className="px-3 py-2 bg-white border border-slate-300 rounded-lg text-slate-900 focus:ring-2 focus:ring-violet-500 focus:outline-none"
                    />
                    <input
                      type="text"
                      placeholder="Số điện thoại"
                      value={newCompanyPhone}
                      onChange={e => setNewCompanyPhone(e.target.value)}
                      className="px-3 py-2 bg-white border border-slate-300 rounded-lg text-slate-900 focus:ring-2 focus:ring-violet-500 focus:outline-none"
                    />
                    <input
                      type="text"
                      placeholder="Giám đốc"
                      value={newCompanyDirector}
                      onChange={e => setNewCompanyDirector(e.target.value)}
                      className="px-3 py-2 bg-white border border-slate-300 rounded-lg text-slate-900 focus:ring-2 focus:ring-violet-500 focus:outline-none"
                    />
                    <input
                      type="text"
                      placeholder="Kế toán trưởng"
                      value={newCompanyAccountant}
                      onChange={e => setNewCompanyAccountant(e.target.value)}
                      className="px-3 py-2 bg-white border border-slate-300 rounded-lg text-slate-900 focus:ring-2 focus:ring-violet-500 focus:outline-none"
                    />
                    <input
                      type="text"
                      placeholder="Địa chỉ trụ sở"
                      value={newCompanyAddress}
                      onChange={e => setNewCompanyAddress(e.target.value)}
                      className="sm:col-span-2 px-3 py-2 bg-white border border-slate-300 rounded-lg text-slate-900 focus:ring-2 focus:ring-violet-500 focus:outline-none"
                    />
                  </div>
                  <div className="flex justify-end gap-2">
                    <button
                      type="button"
                      onClick={() => setShowCreateCompanyForm(false)}
                      className="px-3 py-1.5 text-xs font-semibold text-slate-600 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
                    >
                      Hủy
                    </button>
                    <button
                      type="submit"
                      disabled={isGoogleProcessing}
                      className="inline-flex items-center gap-1.5 px-4 py-1.5 text-xs font-bold text-white bg-violet-600 hover:bg-violet-700 rounded-lg shadow-xs cursor-pointer disabled:opacity-50"
                    >
                      {isGoogleProcessing && <RefreshCw className="w-3.5 h-3.5 animate-spin" />}
                      <span>Tạo bảng tính & Kết nối</span>
                    </button>
                  </div>
                </form>
              )}

              {/* Data Load / Hydration Status Box (Exact match to screenshot) */}
              {isGoogleConnectedValid && selectedFileId && isHydratedForSelected && (
                <div className="rounded-xl border border-emerald-300 bg-emerald-50/75 p-3.5 space-y-2.5">
                  <div className="flex items-start gap-2.5">
                    <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5" />
                    <div className="space-y-0.5 text-xs">
                      <div className="font-bold text-emerald-900">
                        Đã nhận dữ liệu từ Google Sheets thành công
                      </div>
                      <div className="text-emerald-800 tabular-nums">
                        Đã nhận dữ liệu từ Google Sheets ({hydrationStats.employees} nhân viên ·{' '}
                        {hydrationStats.timekeepings} bảng công · {hydrationStats.allowances} phụ cấp ·{' '}
                        {hydrationStats.users} tài khoản).
                      </div>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => triggerLoadDatabase(selectedFileId, selectedFileName, selectedFileUrl)}
                    disabled={isGoogleProcessing}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-white hover:bg-emerald-50 text-emerald-700 border border-emerald-300 rounded-lg text-xs font-semibold shadow-2xs transition-colors cursor-pointer"
                  >
                    <RefreshCw className="w-3.5 h-3.5" />
                    <span>Nạp lại từ Google Sheets</span>
                  </button>
                </div>
              )}

              {isGoogleConnectedValid && isLoadingSelected && (
                <div className="rounded-xl border border-blue-300 bg-blue-50 p-3.5 flex items-center gap-3 text-xs text-blue-900">
                  <Loader2 className="w-4 h-4 text-blue-600 animate-spin shrink-0" />
                  <div>
                    <div className="font-bold">Đang tải toàn bộ dữ liệu từ Google Sheets...</div>
                    <div className="text-blue-700">
                      Vui lòng đợi dữ liệu nạp về hoàn tất trước khi đăng nhập vào phần mềm.
                    </div>
                  </div>
                </div>
              )}

              {isGoogleConnectedValid && selectedFileId && !isHydratedForSelected && !isLoadingSelected && (
                <div className="rounded-xl border border-amber-300 bg-amber-50 p-3.5 space-y-2 text-xs text-amber-900">
                  <div className="font-bold flex items-center gap-1.5">
                    <AlertCircle className="w-4 h-4 text-amber-600 shrink-0" />
                    <span>
                      {hydrationError
                        ? `Lỗi nạp dữ liệu: ${hydrationError}`
                        : 'Cơ sở dữ liệu đã chọn chưa nạp xong dữ liệu về phần mềm.'}
                    </span>
                  </div>
                  <button
                    type="button"
                    onClick={() => triggerLoadDatabase(selectedFileId, selectedFileName, selectedFileUrl)}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-amber-600 hover:bg-amber-700 text-white rounded-lg font-bold shadow-2xs cursor-pointer"
                  >
                    <RefreshCw className="w-3.5 h-3.5" />
                    <span>Nạp dữ liệu ngay từ Google Sheets</span>
                  </button>
                </div>
              )}

              {/* Scrollable HR-Salary Folder + Saved Linked DB List */}
              <div className="space-y-2">
                <div className="flex items-center justify-between gap-2 flex-wrap">
                  <div className="text-xs font-semibold text-slate-700">
                    Danh sách cơ sở dữ liệu ({hrSalaryFolder?.name || GOOGLE_DRIVE_FOLDER_NAME} &amp; Link đã lưu)
                  </div>
                  {combinedDatabaseFiles.length > 3 && (
                    <div className="relative">
                      <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-2" />
                      <input
                        type="text"
                        placeholder="Tìm công ty, MST..."
                        value={fileSearchQuery}
                        onChange={e => setFileSearchQuery(e.target.value)}
                        className="pl-7 pr-2.5 py-1 text-xs bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:ring-1 focus:ring-emerald-500"
                      />
                    </div>
                  )}
                </div>

                <div className="border border-slate-200 rounded-xl bg-white overflow-y-auto max-h-60 divide-y divide-slate-200">
                  {!isGoogleConnectedValid ? (
                    combinedDatabaseFiles.length > 0 ? (
                      <div className="divide-y divide-slate-200">
                        <div className="px-3.5 py-2 bg-amber-50/70 text-[11px] text-amber-800 font-medium">
                          Đã lưu {combinedDatabaseFiles.length} cơ sở dữ liệu. Hãy kết nối Google ở Bước 1 để nạp dữ liệu &amp; đăng nhập.
                        </div>
                        {combinedDatabaseFiles.map(file => (
                          <div key={file.id} className="p-3 opacity-75 flex items-center justify-between gap-2">
                            <div className="min-w-0">
                              <div className="text-xs font-bold text-slate-800 uppercase truncate">
                                {file.companyName || file.name}
                              </div>
                              <div className="text-[11px] font-mono text-slate-500 truncate">
                                File: {file.name} {file.taxCode ? `· MST: ${file.taxCode}` : ''}
                              </div>
                            </div>
                            {file.isSavedLink && (
                              <span className="shrink-0 px-2 py-0.5 bg-violet-50 text-violet-700 border border-violet-200 rounded-md text-[10px] font-semibold">
                                Link đã lưu
                              </span>
                            )}
                          </div>
                        ))}
                      </div>
                    ) : (
                      <div className="p-6 text-center text-xs text-slate-500">
                        Kết nối tài khoản Google ở Bước 1 để hiển thị danh sách cơ sở dữ liệu trong thư mục{' '}
                        <strong>{GOOGLE_DRIVE_FOLDER_NAME}</strong>.
                      </div>
                    )
                  ) : isLoadingFiles && combinedDatabaseFiles.length === 0 ? (
                    <div className="p-6 text-center text-xs text-slate-500 flex items-center justify-center gap-2">
                      <RefreshCw className="w-4 h-4 animate-spin text-slate-400" />
                      <span>Đang quét thư mục {GOOGLE_DRIVE_FOLDER_NAME} trên Google Drive...</span>
                    </div>
                  ) : filteredFiles.length === 0 ? (
                    <div className="p-6 text-center text-xs text-slate-500">
                      Chưa tìm thấy cơ sở dữ liệu nào trong thư mục <strong>{GOOGLE_DRIVE_FOLDER_NAME}</strong>. Bấm{' '}
                      <strong>"Tạo cơ sở dữ liệu mới"</strong> hoặc dán link Google Sheets bên dưới.
                    </div>
                  ) : (
                    filteredFiles.map(file => {
                      const isSelected = selectedFileId === file.id;
                      const isThisLoading = isSelected && hydrationStatus === 'loading';
                      return (
                        <div
                          key={file.id}
                          className={`p-3.5 space-y-2 transition-colors ${
                            isSelected ? 'bg-slate-50/90' : 'hover:bg-slate-50/60'
                          }`}
                        >
                          <div className="space-y-0.5 min-w-0">
                            <div className="flex items-start justify-between gap-2">
                              <div className="text-xs sm:text-sm font-bold text-slate-900 uppercase tracking-tight break-words min-w-0">
                                {file.companyName || file.name}
                              </div>
                              {file.isSavedLink && !file.inDriveFolder && (
                                <span className="shrink-0 inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-violet-50 border border-violet-200 text-violet-700 text-[10px] font-semibold">
                                  <Link2 className="w-2.5 h-2.5" />
                                  <span>Đã lưu từ link</span>
                                </span>
                              )}
                            </div>
                            <div className="text-[11px] font-mono text-slate-600 flex flex-wrap items-center gap-x-3 gap-y-0.5 min-w-0">
                              <span className="truncate max-w-full sm:max-w-[340px]" title={file.name}>
                                File: {file.name}
                              </span>
                              <span>MST: {file.taxCode || '---'}</span>
                            </div>
                            <div className="text-[11px] font-mono text-slate-500 break-all">
                              Admin: {file.ownerEmail || googleProfile.email || syncState.userEmail || '---'}
                            </div>
                          </div>

                          <div className="flex items-center justify-between gap-2 flex-wrap">
                            <div className="flex items-center gap-2">
                              {isSelected ? (
                                <button
                                  type="button"
                                  onClick={() => handleSelectAndConnectDb(file)}
                                  disabled={isThisLoading || isGoogleProcessing}
                                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-xs font-bold shadow-2xs cursor-pointer disabled:opacity-70"
                                >
                                  {isThisLoading && <RefreshCw className="w-3 h-3 animate-spin" />}
                                  <span>{isThisLoading ? 'Đang nạp...' : 'Đang chọn'}</span>
                                </button>
                              ) : (
                                <button
                                  type="button"
                                  onClick={() => handleSelectAndConnectDb(file)}
                                  disabled={isGoogleProcessing || hydrationStatus === 'loading'}
                                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 bg-slate-900 hover:bg-slate-800 text-white rounded-lg text-xs font-bold shadow-2xs cursor-pointer disabled:opacity-50"
                                >
                                  <span>Kết nối DB</span>
                                </button>
                              )}
                            </div>

                            {file.isSavedLink && (
                              <button
                                type="button"
                                onClick={() => handleRemoveSavedLink(file.id, file.companyName || file.name)}
                                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded-md transition-colors cursor-pointer"
                                title="Xóa khỏi danh sách link đã lưu (không xóa file trên Google Drive)"
                              >
                                <Trash2 className="w-3 h-3" />
                                <span>Bỏ lưu link</span>
                              </button>
                            )}
                          </div>
                        </div>
                      );
                    })
                  )}
                </div>
              </div>

              {/* Direct link / ID input */}
              <div className="space-y-1.5 pt-1 min-w-0">
                <label className="block text-xs font-semibold text-slate-700">
                  Hoặc gán link / ID cơ sở dữ liệu Google Sheets để kết nối
                </label>
                <div className="flex flex-col sm:flex-row sm:items-center gap-2 min-w-0">
                  <input
                    type="text"
                    placeholder="https://docs.google.com/spreadsheets/d/..."
                    value={customSheetInput}
                    onChange={e => setCustomSheetInput(e.target.value)}
                    onKeyDown={e => {
                      if (e.key === 'Enter') {
                        e.preventDefault();
                        handleConnectCustomSheet();
                      }
                    }}
                    disabled={!isGoogleConnectedValid || isGoogleProcessing || hydrationStatus === 'loading'}
                    className="w-full sm:flex-1 min-w-0 px-3 py-2 text-xs font-mono bg-white border border-slate-300 rounded-lg text-slate-800 focus:ring-2 focus:ring-emerald-500 focus:outline-none disabled:bg-slate-100"
                  />
                  <button
                    type="button"
                    onClick={handleConnectCustomSheet}
                    disabled={!isGoogleConnectedValid || !customSheetInput.trim() || isGoogleProcessing || hydrationStatus === 'loading'}
                    className="w-full sm:w-auto inline-flex items-center justify-center gap-1.5 px-3.5 py-2 bg-white hover:bg-slate-50 text-slate-700 border border-slate-300 rounded-lg text-xs font-semibold shadow-2xs transition-colors cursor-pointer whitespace-nowrap disabled:opacity-50 disabled:cursor-not-allowed shrink-0"
                  >
                    <Link2 className="w-3.5 h-3.5 text-slate-500" />
                    <span>Kiểm tra link</span>
                  </button>
                </div>
                <p className="text-[11px] text-slate-500">
                  Link kết nối thành công sẽ tự động được lưu vào danh sách cơ sở dữ liệu phía trên để lựa chọn cho các lần đăng nhập sau.
                </p>
              </div>
            </section>
          </div>

          {/* RIGHT COLUMN (5 cols): Step 3 Software Login */}
          <div className="lg:col-span-5 min-w-0">
            <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs p-4 sm:p-5 space-y-4 min-w-0">
              <div className="flex items-center gap-2.5">
                <span className="w-6 h-6 rounded-full bg-slate-900 text-white text-xs font-bold flex items-center justify-center shrink-0 tabular-nums">
                  3
                </span>
                <h2 className="text-sm sm:text-base font-bold text-slate-900">
                  Đăng nhập tài khoản phần mềm
                </h2>
              </div>

              {/* Database + Hydration Readiness Summary Banner */}
              {isGoogleConnectedValid && selectedFileId && isHydratedForSelected ? (
                <div className="rounded-xl border border-emerald-300 bg-emerald-50/75 p-3.5 space-y-1.5 min-w-0">
                  <div className="text-xs sm:text-sm font-bold text-emerald-950 uppercase tracking-tight break-words">
                    {displayCompanyName}
                  </div>
                  <div className="text-xs font-mono text-emerald-900 break-all">
                    MST: {displayTaxCode} · {selectedFileName || selectedFileId}
                  </div>
                  <div className="flex items-start gap-1.5 text-xs text-emerald-700 pt-0.5 tabular-nums">
                    <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0 mt-0.5" />
                    <span>
                      Đã nhận dữ liệu từ Google Sheets ({hydrationStats.employees} nhân viên ·{' '}
                      {hydrationStats.timekeepings} chấm công · {hydrationStats.users} tài khoản).
                    </span>
                  </div>
                </div>
              ) : (
                <div className="rounded-xl border border-amber-300 bg-amber-50 p-3.5 space-y-1 text-xs text-amber-950">
                  <div className="font-bold flex items-center gap-1.5 text-amber-900">
                    <AlertOctagon className="w-4 h-4 text-amber-600 shrink-0" />
                    <span>Chưa đủ điều kiện đăng nhập</span>
                  </div>
                  <p className="text-amber-800 leading-relaxed">
                    {!isGoogleConnectedValid
                      ? 'Vui lòng hoàn tất Bước 1: Đăng nhập tài khoản Google Drive.'
                      : !selectedFileId
                      ? 'Vui lòng hoàn tất Bước 2: Chọn hoặc tạo mới cơ sở dữ liệu Bảng lương.'
                      : hydrationStatus === 'loading'
                      ? 'Đang nạp dữ liệu từ Google Sheets về phần mềm. Vui lòng đợi hoàn tất...'
                      : 'Dữ liệu từ Google Sheets chưa nạp xong. Vui lòng bấm "Nạp lại từ Google Sheets" ở Bước 2.'}
                  </p>
                </div>
              )}

              {/* Login Form */}
              <form onSubmit={handleLoginSubmit} autoComplete="off" className="space-y-3.5">
                <div className="space-y-2">
                  <label className="block text-xs font-semibold text-slate-700">
                    Chọn tài khoản hoặc nhập tên đăng nhập
                  </label>

                  <select
                    value={
                      users.find(u => u.username.toLowerCase() === username.trim().toLowerCase())?.username || ''
                    }
                    onChange={e => {
                      const selectedUsername = e.target.value;
                      setUsername(selectedUsername);
                      setErrorMessage(null);
                      setPassword('');
                      if (selectedUsername) {
                        setIsPasswordUnlocked(true);
                        window.setTimeout(() => {
                          passwordInputRef.current?.focus();
                        }, 0);
                      }
                    }}
                    disabled={!isHydratedForSelected}
                    className="w-full max-w-full min-w-0 truncate px-3 py-2 text-xs sm:text-sm bg-white border border-slate-300 rounded-lg text-slate-900 focus:ring-2 focus:ring-slate-900/15 focus:border-slate-500 focus:outline-none disabled:bg-slate-100 disabled:text-slate-400 cursor-pointer"
                  >
                    <option value="">-- Chọn tài khoản đăng nhập --</option>
                    {users.map(u => (
                      <option key={u.id} value={u.username}>
                        {u.username} — {u.name} ({getRoleShortLabel(u.role)})
                      </option>
                    ))}
                  </select>

                  <input
                    type="text"
                    name="payroll_account_name"
                    required
                    autoComplete="off"
                    data-lpignore="true"
                    data-form-type="other"
                    disabled={!isHydratedForSelected}
                    placeholder="Nhập tên đăng nhập..."
                    value={username}
                    onChange={e => setUsername(e.target.value)}
                    className="w-full min-w-0 px-3 py-2 text-xs sm:text-sm bg-white border border-slate-300 rounded-lg text-slate-900 focus:ring-2 focus:ring-slate-900/15 focus:border-slate-500 focus:outline-none disabled:bg-slate-100 disabled:text-slate-400"
                  />
                </div>

                <div className="space-y-1.5">
                  <div className="flex items-center justify-between gap-2 flex-wrap">
                    <label className="text-xs font-semibold text-slate-700">Mật khẩu</label>
                    <button
                      type="button"
                      onClick={() => setShowForgotPasswordConfirmModal(true)}
                      className="text-[11px] font-medium text-amber-700 hover:text-amber-900 hover:underline inline-flex items-center gap-1 cursor-pointer"
                    >
                      <KeyRound className="w-3 h-3 shrink-0" />
                      <span>Quên mật khẩu Admin?</span>
                    </button>
                  </div>

                  <div className="relative">
                    <input
                      ref={passwordInputRef}
                      type={showPassword ? 'text' : 'password'}
                      name="payroll_access_secret"
                      required
                      disabled={!isHydratedForSelected}
                      readOnly={!isPasswordUnlocked}
                      onPointerDown={() => setIsPasswordUnlocked(true)}
                      onFocus={() => setIsPasswordUnlocked(true)}
                      autoComplete="off"
                      data-lpignore="true"
                      data-1p-ignore="true"
                      data-bwignore="true"
                      data-form-type="other"
                      placeholder="Nhập mật khẩu tài khoản..."
                      value={password}
                      onChange={e => setPassword(e.target.value)}
                      className="w-full pl-3 pr-10 py-2 text-xs sm:text-sm bg-white border border-slate-300 rounded-lg text-slate-900 focus:ring-2 focus:ring-slate-900/15 focus:border-slate-500 focus:outline-none disabled:bg-slate-100 disabled:text-slate-400"
                    />
                    <button
                      type="button"
                      disabled={!isHydratedForSelected}
                      onClick={() => setShowPassword(prev => !prev)}
                      className="absolute right-2.5 top-2 text-slate-400 hover:text-slate-600 cursor-pointer disabled:opacity-40"
                    >
                      {showPassword ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                    </button>
                  </div>

                  <div className="text-[11px] text-slate-500">
                    Sử dụng mật khẩu tài khoản phần mềm được cấp trong cơ sở dữ liệu doanh nghiệp.
                  </div>
                </div>

                <button
                  type="submit"
                  disabled={!canLogin}
                  className={`w-full py-2.5 px-4 rounded-xl font-bold text-xs sm:text-sm transition-all flex items-center justify-center gap-2 ${
                    canLogin
                      ? 'bg-slate-900 hover:bg-slate-800 active:bg-slate-950 text-white shadow-xs cursor-pointer'
                      : 'bg-slate-200 text-slate-400 cursor-not-allowed'
                  }`}
                >
                  {isLoadingSelected ? (
                    <RefreshCw className="w-4 h-4 animate-spin" />
                  ) : (
                    <UserCheck className="w-4 h-4" />
                  )}
                  <span>
                    {isLoadingSelected ? 'Đang nạp dữ liệu từ Google Sheets...' : 'Đăng nhập vào phần mềm'}
                  </span>
                </button>
              </form>

              {/* Footer Policy Notes (Exact style match to screenshot) */}
              <div className="pt-3 border-t border-slate-200 space-y-1.5 text-[11px] text-slate-500 leading-relaxed">
                <div>
                  • Bắt buộc đăng nhập Google Drive, kết nối cơ sở dữ liệu và nạp xong toàn bộ dữ liệu trước khi vào làm việc.
                </div>
                <div>
                  • Dữ liệu thay đổi sẽ được đồng bộ 2 chiều an toàn lên Google Sheets của doanh nghiệp; hệ thống khóa làm việc và chặn đẩy lên nếu chưa nạp xong dữ liệu.
                </div>
              </div>
            </section>
          </div>
        </div>

        {/* Bottom Support & Contact Bar */}
        <footer className="bg-white rounded-2xl border border-slate-200/90 shadow-xs px-4 sm:px-5 py-3.5 flex flex-col sm:flex-row sm:items-center justify-between gap-2 min-w-0">
          <div className="flex items-start sm:items-center gap-2.5 text-xs sm:text-sm text-slate-800 font-medium min-w-0">
            <Phone className="w-4 h-4 text-violet-600 shrink-0 mt-0.5 sm:mt-0" />
            <span className="break-words">
              Hỗ trợ triển khai &amp; cấp bản quyền sử dụng:{' '}
              <strong className="font-semibold text-slate-900">Mr. Hoàng</strong>
            </span>
          </div>
          <a
            href="tel:0943970656"
            className="text-xs sm:text-sm font-mono font-semibold text-violet-600 hover:text-violet-700 hover:underline sm:whitespace-nowrap break-words"
          >
            Số điện thoại / Zalo: 0943.970.656 (0943970656)
          </a>
        </footer>
      </div>

      {/* Confirm Reset Official Admin Password */}
      {showForgotPasswordConfirmModal && (
        <div className="fixed inset-0 z-70 flex items-center justify-center bg-slate-950/70 p-4 backdrop-blur-2xs">
          <div className="bg-white rounded-2xl max-w-md w-full p-6 shadow-2xl border border-amber-200 space-y-4">
            <div className="flex items-start gap-3">
              <div className="w-10 h-10 rounded-xl bg-amber-100 text-amber-700 flex items-center justify-center shrink-0">
                <KeyRound className="w-5 h-5" />
              </div>
              <div>
                <h3 className="text-base font-bold text-slate-900">
                  Khôi Phục Mật Khẩu Admin Mặc Định?
                </h3>
                <p className="text-xs text-slate-600 mt-1">
                  Đặt lại mật khẩu tài khoản <strong>admin</strong> cục bộ về mật khẩu mặc định ban đầu.
                </p>
              </div>
            </div>

            <div className="p-3 bg-amber-50 border border-amber-200 rounded-xl text-xs text-amber-900">
              Sau khi khôi phục, bạn hãy nhập lại mật khẩu mặc định và đồng bộ 2 chiều để cập nhật lên Google Sheets.
            </div>

            <div className="flex items-center justify-end gap-2 pt-1">
              <button
                type="button"
                onClick={() => setShowForgotPasswordConfirmModal(false)}
                className="px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold text-xs rounded-lg cursor-pointer"
              >
                Hủy bỏ
              </button>
              <button
                type="button"
                onClick={handleConfirmResetOfficialAdminPassword}
                className="px-4 py-2 bg-amber-600 hover:bg-amber-700 text-white font-bold text-xs rounded-lg cursor-pointer"
              >
                Xác nhận đặt lại
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Notice after resetting admin password */}
      {showForgotPasswordNoticeModal && (
        <div className="fixed inset-0 z-70 flex items-center justify-center bg-slate-950/70 p-4 backdrop-blur-2xs">
          <div className="bg-white rounded-2xl max-w-md w-full p-6 shadow-2xl border border-emerald-200 space-y-4">
            <div className="flex items-start gap-3">
              <div className="w-10 h-10 rounded-xl bg-emerald-100 text-emerald-700 flex items-center justify-center shrink-0">
                <ShieldCheck className="w-5 h-5" />
              </div>
              <div>
                <h3 className="text-base font-bold text-slate-900">
                  Đã Đặt Lại Mật Khẩu Admin
                </h3>
                <p className="text-xs text-slate-600 mt-1">
                  Mật khẩu tài khoản <strong>admin</strong> đã được đặt lại về giá trị mặc định ban đầu. Vui lòng nhập mật khẩu để đăng nhập.
                </p>
              </div>
            </div>
            <div className="flex justify-end">
              <button
                type="button"
                onClick={() => setShowForgotPasswordNoticeModal(false)}
                className="px-5 py-2 bg-slate-900 hover:bg-slate-800 text-white font-bold text-xs rounded-lg cursor-pointer"
              >
                Đã hiểu
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
