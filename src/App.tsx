import React, { useState, useEffect, useMemo, useCallback, useRef } from 'react';
import { EMPTY_SETTINGS } from './data/initialData';
import { 
  SystemSettings, 
  Employee, 
  Dependent, 
  InsuranceRecord, 
  MealRegistration, 
  SpecialAllowance, 
  TimekeepingRecord, 
  PayrollRecord, 
  GoogleSyncState,
  PaymentStatus,
  ActivityLogEntry,
  UserRole,
  SalaryDisbursement
} from './types';
import { calculateEmployeePayroll, isEmployeeActiveInMonth } from './utils/payrollCalculator';
import { EmployeeImportConfirmPayload } from './components/EmployeeImportPreviewModal';
import {
  FullPayrollData,
  importFullDataFromGoogleSheets,
  exportDataToGoogleSheets,
  syncActivityLogsOnlyToSheet,
  isSpreadsheetHydrated,
  markSpreadsheetHydrated,
  extractSpreadsheetId
} from './services/googleSheetsService';
import {
  getCurrentUser,
  hasValidGoogleToken,
  googleSignIn,
  getGoogleTokenRemainingMs,
  GOOGLE_DRIVE_CONNECTION_LOST_EVENT
} from './services/authService';
import { CloudOff, WifiOff, AlertTriangle, RefreshCw, Link2, X, Lock, ShieldAlert, Loader2 } from 'lucide-react';
import {
  sanitizeSettings,
  sanitizeEmployees,
  sanitizeDependents,
  sanitizeInsurances,
  sanitizeMealRegistrations,
  sanitizeSpecialAllowances,
  sanitizeTimekeepings,
  sanitizeActivityLogs,
  sanitizeSalaryDisbursements
} from './utils/sanitizeData';

import { AuthRoleProvider, useAuthRole } from './context/AuthRoleContext';
import { Navbar } from './components/Navbar';
import { Sidebar } from './components/Sidebar';
import { GoogleSyncModal } from './components/GoogleSyncModal';
import { PrintSlipModal } from './components/PrintSlipModal';
import { PrintPayrollModal } from './components/PrintPayrollModal';
import { EmployeeModal } from './components/EmployeeModal';

import { DashboardView } from './views/DashboardView';
import { SettingsView } from './views/SettingsView';
import { EmployeesView } from './views/EmployeesView';
import { DependentsView } from './views/DependentsView';
import { InsuranceView } from './views/InsuranceView';
import { MealView } from './views/MealView';
import { AllowancesView } from './views/AllowancesView';
import { TimekeepingView } from './views/TimekeepingView';
import { PayrollView } from './views/PayrollView';
import { AnnualPayrollView } from './views/AnnualPayrollView';
import { TaxReportView } from './views/TaxReportView';
import { UserManagementView } from './views/UserManagementView';
import { ActivityLogView } from './views/ActivityLogView';
import { MyPayslipView } from './views/MyPayslipView';
import { LoginModal, saveDatabaseConnectionToStorage, HydrationStats } from './components/LoginModal';
import { ChangePasswordModal } from './components/ChangePasswordModal';
import { LogoutSyncConfirmModal } from './components/LogoutSyncConfirmModal';
import { ConfirmModal } from './components/ConfirmModal';
import { ErrorBoundary } from './components/ErrorBoundary';

function PayrollAppContent() {
  const {
    users,
    currentUser,
    isAuthenticated,
    currentUserRole,
    canViewActivityLogs,
    logout,
    resetOfficialUsersForNewDatabase,
    syncOfficialUsersFromSheet
  } = useAuthRole();
  const [activeTab, setActiveTab] = useState<string>('dashboard');
  const [settingsTargetTab, setSettingsTargetTab] = useState<'general' | 'payroll_rules' | 'insurance_rules' | 'departments' | 'positions' | 'holidays' | null>(null);
  const [isMobileSidebarOpen, setIsMobileSidebarOpen] = useState(false);
  const [isSidebarCollapsed, setIsSidebarCollapsed] = useState<boolean>(() => {
    try {
      return localStorage.getItem('payroll_sidebar_collapsed') === 'true';
    } catch {
      return false;
    }
  });

  const handleToggleSidebarCollapse = () => {
    setIsSidebarCollapsed(prev => {
      const next = !prev;
      try {
        localStorage.setItem('payroll_sidebar_collapsed', String(next));
      } catch (e) {
        console.warn('Lỗi lưu trạng thái sidebar:', e);
      }
      return next;
    });
  };

  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'b') {
        const target = e.target as HTMLElement;
        if (target && (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.isContentEditable)) {
          return;
        }
        e.preventDefault();
        handleToggleSidebarCollapse();
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, []);

  const [isLoginModalOpen, setIsLoginModalOpen] = useState(false);
  const [isChangePasswordOpen, setIsChangePasswordOpen] = useState(false);
  const [isLogoutConfirmOpen, setIsLogoutConfirmOpen] = useState(false);
  const [deleteConfirmState, setDeleteConfirmState] = useState<{
    isOpen: boolean;
    title: string;
    message: string;
    onConfirm: () => void;
  }>({
    isOpen: false,
    title: '',
    message: '',
    onConfirm: () => {}
  });

  // Auto redirect employee to my_payslip
  useEffect(() => {
    if (currentUserRole === 'employee' && activeTab !== 'my_payslip' && activeTab !== 'timekeeping') {
      setActiveTab('my_payslip');
    }
  }, [currentUserRole, activeTab]);

  // Core Data States (strictly empty until loaded from Google Sheets — never auto-filled with sample data)
  const [settings, setSettings] = useState<SystemSettings>(() => {
    try {
      const saved = localStorage.getItem('payroll_system_settings');
      if (saved) return sanitizeSettings(JSON.parse(saved));
    } catch (e) {
      console.warn('Lỗi đọc settings từ localStorage:', e);
    }
    return sanitizeSettings(EMPTY_SETTINGS);
  });

  const [employees, setEmployees] = useState<Employee[]>(() => {
    try {
      const saved = localStorage.getItem('payroll_employees_data');
      if (saved) return sanitizeEmployees(JSON.parse(saved));
    } catch (e) {
      console.warn('Lỗi đọc employees từ localStorage:', e);
    }
    return [];
  });

  const [dependents, setDependents] = useState<Dependent[]>(() => {
    try {
      const saved = localStorage.getItem('payroll_dependents_data');
      if (saved) return sanitizeDependents(JSON.parse(saved));
    } catch (e) {
      console.warn('Lỗi đọc dependents từ localStorage:', e);
    }
    return [];
  });

  const [insurances, setInsurances] = useState<InsuranceRecord[]>(() => {
    try {
      const saved = localStorage.getItem('payroll_insurances_data');
      if (saved) return sanitizeInsurances(JSON.parse(saved));
    } catch (e) {
      console.warn('Lỗi đọc insurances từ localStorage:', e);
    }
    return [];
  });

  const [mealRegistrations, setMealRegistrations] = useState<MealRegistration[]>(() => {
    try {
      const saved = localStorage.getItem('payroll_meals_data');
      if (saved) return sanitizeMealRegistrations(JSON.parse(saved));
    } catch (e) {
      console.warn('Lỗi đọc meals từ localStorage:', e);
    }
    return [];
  });

  const [specialAllowances, setSpecialAllowances] = useState<SpecialAllowance[]>(() => {
    try {
      const saved = localStorage.getItem('payroll_allowances_data');
      if (saved) return sanitizeSpecialAllowances(JSON.parse(saved));
    } catch (e) {
      console.warn('Lỗi đọc allowances từ localStorage:', e);
    }
    return [];
  });

  const [timekeepings, setTimekeepings] = useState<TimekeepingRecord[]>(() => {
    try {
      const saved = localStorage.getItem('payroll_timekeepings_data');
      if (saved) return sanitizeTimekeepings(JSON.parse(saved));
    } catch (e) {
      console.warn('Lỗi đọc timekeepings từ localStorage:', e);
    }
    return [];
  });

  const [activityLogs, setActivityLogs] = useState<ActivityLogEntry[]>(() => {
    try {
      const saved = localStorage.getItem('payroll_activity_logs_data');
      if (saved) return sanitizeActivityLogs(JSON.parse(saved));
    } catch (e) {
      console.warn('Lỗi đọc activityLogs từ localStorage:', e);
    }
    return [];
  });

  const [salaryDisbursements, setSalaryDisbursements] = useState<SalaryDisbursement[]>(() => {
    try {
      const saved = localStorage.getItem('payroll_salary_disbursements_data');
      if (saved) return sanitizeSalaryDisbursements(JSON.parse(saved));
    } catch (e) {
      console.warn('Lỗi đọc salaryDisbursements từ localStorage:', e);
    }
    return [];
  });

  // Tự động lưu cấu hình và dữ liệu vào localStorage
  useEffect(() => {
    try {
      localStorage.setItem('payroll_system_settings', JSON.stringify(settings));
    } catch (e) {
      console.warn('Lỗi lưu settings:', e);
    }
  }, [settings]);

  useEffect(() => {
    try {
      localStorage.setItem('payroll_employees_data', JSON.stringify(employees));
    } catch (e) {}
  }, [employees]);

  useEffect(() => {
    try {
      localStorage.setItem('payroll_dependents_data', JSON.stringify(dependents));
    } catch (e) {}
  }, [dependents]);

  useEffect(() => {
    try {
      localStorage.setItem('payroll_insurances_data', JSON.stringify(insurances));
    } catch (e) {}
  }, [insurances]);

  useEffect(() => {
    try {
      localStorage.setItem('payroll_meals_data', JSON.stringify(mealRegistrations));
    } catch (e) {}
  }, [mealRegistrations]);

  useEffect(() => {
    try {
      localStorage.setItem('payroll_allowances_data', JSON.stringify(specialAllowances));
    } catch (e) {}
  }, [specialAllowances]);

  useEffect(() => {
    try {
      localStorage.setItem('payroll_timekeepings_data', JSON.stringify(timekeepings));
    } catch (e) {}
  }, [timekeepings]);

  useEffect(() => {
    try {
      localStorage.setItem('payroll_activity_logs_data', JSON.stringify(activityLogs));
    } catch (e) {}
  }, [activityLogs]);

  useEffect(() => {
    try {
      localStorage.setItem('payroll_salary_disbursements_data', JSON.stringify(salaryDisbursements));
    } catch (e) {}
  }, [salaryDisbursements]);

  // Sync State with Google Sheets / Drive (OAuth & hydration always re-verified per session)
  const [hydrationStatus, setHydrationStatus] = useState<'idle' | 'loading' | 'ready' | 'error'>('idle');
  const [hydratedSpreadsheetId, setHydratedSpreadsheetId] = useState<string | null>(null);
  const [hydrationError, setHydrationError] = useState<string | null>(null);
  const deletedIdsRef = useRef<Set<string>>(new Set());
  const skipDirtyMarkRef = useRef(true);
  const dirtySuppressSeqRef = useRef(0);
  const loadRequestSeqRef = useRef(0);
  const hydrationStatusRef = useRef<'idle' | 'loading' | 'ready' | 'error'>('idle');
  hydrationStatusRef.current = hydrationStatus;
  const hydratedSpreadsheetIdRef = useRef<string | null>(null);
  hydratedSpreadsheetIdRef.current = hydratedSpreadsheetId;
  const isLoggingOutOrClosingRef = useRef(false);
  const fullSyncNeededRef = useRef(false);

  const [syncState, setSyncState] = useState<GoogleSyncState>(() => {
    try {
      const saved = localStorage.getItem('payroll_google_sync_state');
      if (saved) {
        const parsed = JSON.parse(saved);
        return {
          ...parsed,
          isConnected: false,
          isDemoMode: false,
          isDataLoaded: false,
          loadedSpreadsheetId: null,
          hasUnsyncedChanges: false
        };
      }
    } catch (e) {
      console.warn('Lỗi đọc sync state từ localStorage:', e);
    }
    return {
      isConnected: false,
      userEmail: null,
      userDisplayName: null,
      spreadsheetId: null,
      spreadsheetUrl: null,
      lastSyncTime: null,
      isSyncing: false,
      syncSuccess: false,
      syncMessage: null,
      isDemoMode: false,
      isDataLoaded: false,
      loadedSpreadsheetId: null,
      lastRemoteModifiedTime: null,
      hasUnsyncedChanges: false
    };
  });

  // Track local edits after hydration so two-way sync badge accurately reflects unsaved changes
  useEffect(() => {
    if (skipDirtyMarkRef.current) return;
    if (hydrationStatus === 'ready') {
      setSyncState(prev => (prev.hasUnsyncedChanges ? prev : { ...prev, hasUnsyncedChanges: true }));
    }
  }, [settings, employees, dependents, insurances, mealRegistrations, specialAllowances, timekeepings, salaryDisbursements, users, activityLogs, hydrationStatus]);

  // Tự động lưu trạng thái đồng bộ và lưu đường dẫn file cơ sở dữ liệu để phục vụ lần đăng nhập tiếp theo
  useEffect(() => {
    try {
      localStorage.setItem('payroll_google_sync_state', JSON.stringify(syncState));
    } catch (e) {
      console.warn('Lỗi lưu sync state:', e);
    }
    if (syncState.spreadsheetId && !syncState.isDemoMode) {
      saveDatabaseConnectionToStorage({
        id: syncState.spreadsheetId,
        name: syncState.spreadsheetName,
        url: syncState.spreadsheetUrl
      });
    }
  }, [syncState]);

  // Bảo vệ dữ liệu khi đóng cửa sổ / tải lại tab trình duyệt (xử lý riêng khi nạp chưa xong vs có thay đổi chưa đồng bộ)
  const isWorkspaceHydratedForUnloadRef = useRef(false);
  const hasUnsyncedForUnloadRef = useRef(false);
  hasUnsyncedForUnloadRef.current = Boolean(syncState.hasUnsyncedChanges);

  useEffect(() => {
    const handleBeforeUnload = (e: BeforeUnloadEvent) => {
      const notReady =
        !isWorkspaceHydratedForUnloadRef.current ||
        hydrationStatusRef.current === 'loading' ||
        hydrationStatusRef.current === 'error';

      if (notReady) {
        if (autoSyncTimerRef.current) {
          window.clearTimeout(autoSyncTimerRef.current);
          autoSyncTimerRef.current = null;
        }
        pendingAutoSyncRef.current = false;
        latestCanAutoSyncRef.current = false;
        markSpreadsheetHydrated(null, false);

        if (hydrationStatusRef.current === 'loading') {
          e.preventDefault();
          const msg =
            'Dữ liệu từ Google Sheets chưa nạp xong. Nếu thoát ngay lúc này, hệ thống sẽ dừng nạp và khóa mọi thao tác đẩy dữ liệu lên để bảo vệ dữ liệu gốc.';
          e.returnValue = msg;
          return msg;
        }
        return;
      }

      if (hasUnsyncedForUnloadRef.current || autoSyncInFlightRef.current) {
        e.preventDefault();
        const confirmNotice =
          'Bạn có dữ liệu thay đổi chưa đồng bộ xong lên Google Sheets/Drive. Bạn có chắc chắn muốn đóng tab không?';
        e.returnValue = confirmNotice;
        return confirmNotice;
      }
    };

    const handlePageHide = () => {
      const notReady =
        !isWorkspaceHydratedForUnloadRef.current ||
        hydrationStatusRef.current !== 'ready';
      if (notReady) {
        isLoggingOutOrClosingRef.current = true;
        if (autoSyncTimerRef.current) {
          window.clearTimeout(autoSyncTimerRef.current);
          autoSyncTimerRef.current = null;
        }
        pendingAutoSyncRef.current = false;
        latestCanAutoSyncRef.current = false;
        markSpreadsheetHydrated(null, false);
      }
    };

    window.addEventListener('beforeunload', handleBeforeUnload);
    window.addEventListener('pagehide', handlePageHide);
    return () => {
      window.removeEventListener('beforeunload', handleBeforeUnload);
      window.removeEventListener('pagehide', handlePageHide);
    };
  }, []);

  // Modal states
  const [isSyncModalOpen, setIsSyncModalOpen] = useState(false);
  const [isPrintPayrollOpen, setIsPrintPayrollOpen] = useState(false);
  const [printPayrollDepartmentId, setPrintPayrollDepartmentId] = useState<string | undefined>(undefined);
  const [isPrintSlipOpen, setIsPrintSlipOpen] = useState(false);
  const [selectedSlipEmpId, setSelectedSlipEmpId] = useState<string | undefined>(undefined);
  const [selectedSlipEmpIds, setSelectedSlipEmpIds] = useState<string[] | undefined>(undefined);
  const [isEmployeeModalOpen, setIsEmployeeModalOpen] = useState(false);
  const [employeeToEdit, setEmployeeToEdit] = useState<Employee | null>(null);

  const isDemoMode = Boolean(syncState.isDemoMode) || localStorage.getItem('payroll_is_demo_mode') === 'true';
  const [isNetworkOnline, setIsNetworkOnline] = useState<boolean>(() =>
    typeof navigator !== 'undefined' ? navigator.onLine : true
  );
  const [driveConnectionAlert, setDriveConnectionAlert] = useState<{
    type: 'expired' | 'interrupted';
    reason: string;
  } | null>(null);
  const [tokenRemainingMs, setTokenRemainingMs] = useState<number>(() => getGoogleTokenRemainingMs());
  const [isReconnectingDrive, setIsReconnectingDrive] = useState(false);
  const [driveReconnectError, setDriveReconnectError] = useState<string | null>(null);
  const [isDriveBannerDismissed, setIsDriveBannerDismissed] = useState(false);

  // Check existing Google Auth session on mount
  useEffect(() => {
    const user = getCurrentUser();
    const validToken = hasValidGoogleToken();
    setTokenRemainingMs(getGoogleTokenRemainingMs());
    if (user && validToken) {
      setSyncState(prev => ({
        ...prev,
        isConnected: true,
        userEmail: user.email
      }));
    } else if (!validToken) {
      setSyncState(prev => (
        prev.isConnected
          ? {
              ...prev,
              isConnected: false,
              syncMessage: 'Phiên kết nối Google Drive đã hết hạn hoặc chưa được cấp quyền.'
            }
          : prev
      ));
    }
  }, []);

  // Theo dõi liên tục trạng thái mạng, phiên token Google Drive và sự kiện mất kết nối khi đồng bộ
  useEffect(() => {
    const checkDriveStatus = () => {
      const online = typeof navigator !== 'undefined' ? navigator.onLine : true;
      setIsNetworkOnline(online);
      const remaining = getGoogleTokenRemainingMs();
      setTokenRemainingMs(remaining);

      if (isDemoMode) {
        setDriveConnectionAlert(null);
        setDriveReconnectError(null);
        return;
      }

      if (syncState.isConnected && remaining <= 0) {
        setSyncState(prev => (
          prev.isConnected
            ? {
                ...prev,
                isConnected: false,
                syncMessage: 'Phiên kết nối Google Drive đã hết hạn. Vui lòng kết nối lại để tiếp tục đồng bộ.'
              }
            : prev
        ));
        setDriveConnectionAlert({
          type: 'expired',
          reason: 'Phiên đăng nhập Google Drive đã hết hạn (quá 55 phút). Vui lòng kết nối lại để việc đồng bộ được diễn ra liên tục.'
        });
        setIsDriveBannerDismissed(false);
      } else if (online && remaining >= 5 * 60 * 1000 && syncState.isConnected && syncState.spreadsheetId) {
        setDriveConnectionAlert(null);
        setDriveReconnectError(null);
      }
    };

    checkDriveStatus();
    const intervalId = window.setInterval(checkDriveStatus, 15000);

    const handleOnline = () => {
      setIsNetworkOnline(true);
      checkDriveStatus();
    };

    const handleOffline = () => {
      setIsNetworkOnline(false);
      setIsDriveBannerDismissed(false);
      setDriveConnectionAlert({
        type: 'interrupted',
        reason: 'Mất kết nối mạng Internet. Kết nối Google Drive đang bị gián đoạn — vui lòng kiểm tra lại đường truyền để tiếp tục đồng bộ.'
      });
    };

    const handleDriveLost = (ev: Event) => {
      if (isDemoMode) return;
      const detail = (ev as CustomEvent<{ type?: 'expired' | 'interrupted'; reason?: string }>).detail;
      const alertType: 'expired' | 'interrupted' = detail?.type === 'expired' ? 'expired' : 'interrupted';
      const reason = detail?.reason || 'Kết nối Google Drive bị gián đoạn hoặc đã hết phiên làm việc.';
      if (alertType === 'expired') {
        setSyncState(prev => ({
          ...prev,
          isConnected: false,
          syncMessage: reason
        }));
      }
      setTokenRemainingMs(getGoogleTokenRemainingMs());
      setDriveConnectionAlert({ type: alertType, reason });
      setIsDriveBannerDismissed(false);
    };

    const handleVisibilityOrFocus = () => {
      if (document.visibilityState !== 'hidden') {
        checkDriveStatus();
      }
    };

    window.addEventListener('online', handleOnline);
    window.addEventListener('offline', handleOffline);
    window.addEventListener(GOOGLE_DRIVE_CONNECTION_LOST_EVENT, handleDriveLost);
    window.addEventListener('focus', handleVisibilityOrFocus);
    document.addEventListener('visibilitychange', handleVisibilityOrFocus);

    return () => {
      window.clearInterval(intervalId);
      window.removeEventListener('online', handleOnline);
      window.removeEventListener('offline', handleOffline);
      window.removeEventListener(GOOGLE_DRIVE_CONNECTION_LOST_EVENT, handleDriveLost);
      window.removeEventListener('focus', handleVisibilityOrFocus);
      document.removeEventListener('visibilitychange', handleVisibilityOrFocus);
    };
  }, [isDemoMode, syncState.isConnected, syncState.spreadsheetId]);

  const normalizeMonthKey = (monthVal?: string | number, yearVal?: number) => {
    const str = String(monthVal || '');
    if (str.includes('-')) return str;
    const mNum = Number(monthVal) || settings.currentMonth;
    const yNum = yearVal || settings.currentYear;
    return `${yNum}-${String(mNum).padStart(2, '0')}`;
  };

  // Automatic Dynamic Payroll Calculation Engine
  const payrolls: PayrollRecord[] = useMemo(() => {
    // Chỉ tính lương cho những nhân viên đang hoạt động trong tháng này
    // (nhân viên đã nghỉ việc, thai sản, điều chuyển sẽ không hiển thị ở các tháng không liên quan)
    const activeEmployees = employees.filter(emp =>
      isEmployeeActiveInMonth(emp, settings.currentMonth, settings.currentYear)
    );

    const currentMonthKey = `${settings.currentYear}-${String(settings.currentMonth).padStart(2, '0')}`;
    return activeEmployees.map(emp => {
      const tk = timekeepings.find(t => 
        t.employeeId === emp.id && (
          normalizeMonthKey(t.month, t.year) === currentMonthKey ||
          (!t.month && settings.currentMonth === 9 && settings.currentYear === 2026)
        )
      );
      const ins = insurances.find(i => i.employeeId === emp.id);
      const meal = mealRegistrations.find(m => m.employeeId === emp.id && (m.month === currentMonthKey || !m.month));
      const empAllowances = specialAllowances.filter(a => a.employeeId === emp.id && (a.month === currentMonthKey || !a.month));
      const empDependents = dependents.filter(d => d.employeeId === emp.id);

      return calculateEmployeePayroll(
        emp,
        tk,
        ins,
        meal,
        empAllowances,
        empDependents,
        settings,
        0,
        0,
        timekeepings
      );
    });
  }, [employees, timekeepings, insurances, mealRegistrations, specialAllowances, dependents, settings]);

  // Handler: Change Month / Year
  const handleMonthChange = (month: number, year: number) => {
    setSettings(prev => ({ ...prev, currentMonth: month, currentYear: year }));
  };

  // Full data package for Google Sheets sync (includes users & activityLogs for 2-way sync)
  const fullPayrollData: FullPayrollData = useMemo(() => ({
    settings,
    employees,
    dependents,
    insurances,
    mealRegistrations,
    specialAllowances,
    timekeepings,
    payrolls,
    salaryDisbursements,
    users,
    activityLogs
  }), [settings, employees, dependents, insurances, mealRegistrations, specialAllowances, timekeepings, payrolls, salaryDisbursements, users, activityLogs]);

  const hydrationStats: HydrationStats = useMemo(() => ({
    employees: employees.length,
    dependents: dependents.length,
    timekeepings: timekeepings.length,
    allowances: specialAllowances.length,
    meals: mealRegistrations.length,
    users: users.length
  }), [employees.length, dependents.length, timekeepings.length, specialAllowances.length, mealRegistrations.length, users.length]);

  const autoSyncInFlightRef = useRef(false);
  const pendingAutoSyncRef = useRef(false);
  const autoSyncTimerRef = useRef<number | null>(null);
  const latestCanAutoSyncRef = useRef(false);

  const abortAutoSync = useCallback(() => {
    if (autoSyncTimerRef.current) {
      window.clearTimeout(autoSyncTimerRef.current);
      autoSyncTimerRef.current = null;
    }
    pendingAutoSyncRef.current = false;
    latestCanAutoSyncRef.current = false;
  }, []);

  const runWithoutDirtyMark = useCallback((fn: () => void) => {
    const seq = ++dirtySuppressSeqRef.current;
    skipDirtyMarkRef.current = true;
    fn();
    window.setTimeout(() => {
      if (dirtySuppressSeqRef.current === seq) {
        skipDirtyMarkRef.current = false;
      }
    }, 120);
  }, []);

  const clearWorkspaceData = useCallback(() => {
    abortAutoSync();
    fullSyncNeededRef.current = false;
    runWithoutDirtyMark(() => {
      setSettings(sanitizeSettings(EMPTY_SETTINGS));
      setEmployees([]);
      setDependents([]);
      setInsurances([]);
      setMealRegistrations([]);
      setSpecialAllowances([]);
      setTimekeepings([]);
      setSalaryDisbursements([]);
      setActivityLogs([]);
    });
  }, [abortAutoSync, runWithoutDirtyMark]);

  const logActivity = useCallback((
    module: string,
    action: string,
    summary: string,
    details?: string,
    overrideUser?: { username: string; name: string; role: UserRole }
  ) => {
    const actor = overrideUser || currentUser;
    const entry: ActivityLogEntry = {
      id: `log-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      timestamp: new Date().toISOString(),
      username: actor?.username || 'system',
      userDisplayName: actor?.name || actor?.username || 'Hệ thống',
      userRole: (actor?.role || currentUserRole || 'admin') as UserRole,
      googleEmail: syncState.userEmail || undefined,
      module,
      action,
      summary,
      details
    };
    setActivityLogs(prev => [entry, ...prev].slice(0, 2000));
  }, [currentUser, currentUserRole, syncState.userEmail]);

  const settingsRef = useRef(settings);
  settingsRef.current = settings;

  const handleUpdateSettings: React.Dispatch<React.SetStateAction<SystemSettings>> = useCallback((updater) => {
    const prev = settingsRef.current;
    const next = typeof updater === 'function' ? updater(prev) : updater;
    settingsRef.current = next;
    setSettings(next);

    if (skipDirtyMarkRef.current) return;

    if (JSON.stringify(prev.monthlyEmployeeTaxMethods || {}) !== JSON.stringify(next.monthlyEmployeeTaxMethods || {})) {
      logActivity('Báo cáo thuế TNCN', 'Cập nhật', `Thay đổi phương thức tính thuế TNCN tháng ${next.currentMonth}/${next.currentYear}`);
    } else if (JSON.stringify(prev.monthlyOtherTaxDeductions || {}) !== JSON.stringify(next.monthlyOtherTaxDeductions || {})) {
      logActivity('Báo cáo thuế TNCN', 'Cập nhật', `Cập nhật khoản giảm trừ khác tháng ${next.currentMonth}/${next.currentYear}`);
    } else if (JSON.stringify(prev.allowanceCatalog || []) !== JSON.stringify(next.allowanceCatalog || [])) {
      logActivity('Phụ cấp đặc thù', 'Cập nhật', 'Cập nhật danh mục các khoản phụ cấp');
    } else if (JSON.stringify(prev.insuranceRatePeriods || []) !== JSON.stringify(next.insuranceRatePeriods || [])) {
      logActivity('Cơ sở tính BHXH', 'Cập nhật', 'Cập nhật cấu hình tỷ lệ đóng BHXH theo thời điểm');
    } else if (
      prev.currentMonth !== next.currentMonth ||
      prev.currentYear !== next.currentYear
    ) {
      // Pure month/year view change without altering rules — do not clutter audit log unless other fields changed
    } else if (JSON.stringify(prev.monthlyPayrollStatuses || {}) === JSON.stringify(next.monthlyPayrollStatuses || {})) {
      logActivity('Cài đặt hệ thống', 'Cập nhật', 'Cập nhật thông số tính lương, công chuẩn & thuế TNCN');
    }
  }, [logActivity]);

  // Handler: Import Data from Google Sheets (pull or 2-way merge result)
  const handleDataImported = useCallback((
    imported: Partial<FullPayrollData> & { remoteModifiedTime?: string | null },
    spreadsheetInfo?: { id: string; name?: string | null; modifiedTime?: string | null }
  ) => {
    abortAutoSync();
    fullSyncNeededRef.current = false;
    runWithoutDirtyMark(() => {
      if (imported.settings !== undefined) setSettings(sanitizeSettings(imported.settings));
      if (imported.employees !== undefined) setEmployees(sanitizeEmployees(imported.employees));
      if (imported.dependents !== undefined) setDependents(sanitizeDependents(imported.dependents));
      if (imported.insurances !== undefined) setInsurances(sanitizeInsurances(imported.insurances));
      if (imported.mealRegistrations !== undefined) setMealRegistrations(sanitizeMealRegistrations(imported.mealRegistrations));
      if (imported.specialAllowances !== undefined) setSpecialAllowances(sanitizeSpecialAllowances(imported.specialAllowances));
      if (imported.timekeepings !== undefined) setTimekeepings(sanitizeTimekeepings(imported.timekeepings));
      if (imported.salaryDisbursements !== undefined) setSalaryDisbursements(sanitizeSalaryDisbursements(imported.salaryDisbursements));
      if (imported.activityLogs !== undefined) setActivityLogs(sanitizeActivityLogs(imported.activityLogs));
      if (imported.users && imported.users.length > 0) {
        syncOfficialUsersFromSheet(imported.users);
      }
    });

    const targetId = spreadsheetInfo?.id || syncState.spreadsheetId;
    if (targetId) {
      const cleanId = extractSpreadsheetId(targetId);
      isLoggingOutOrClosingRef.current = false;
      markSpreadsheetHydrated(cleanId, true, {
        employeeCount: imported.employees?.length ?? employees.length,
        dependentCount: imported.dependents?.length ?? dependents.length,
        timekeepingCount: imported.timekeepings?.length ?? timekeepings.length,
        hasCompanyName: Boolean((imported.settings?.companyName ?? settings.companyName)?.trim())
      });
      hydrationStatusRef.current = 'ready';
      hydratedSpreadsheetIdRef.current = cleanId;
      setHydrationStatus('ready');
      setHydratedSpreadsheetId(cleanId);
      setHydrationError(null);
      setSyncState(prev => ({
        ...prev,
        isDataLoaded: true,
        loadedSpreadsheetId: cleanId,
        lastRemoteModifiedTime: imported.remoteModifiedTime || spreadsheetInfo?.modifiedTime || prev.lastRemoteModifiedTime
      }));
    }
  }, [abortAutoSync, runWithoutDirtyMark, syncOfficialUsersFromSheet, syncState.spreadsheetId, employees.length, dependents.length, timekeepings.length, settings.companyName]);

  // Handler: Apply new company clean blank database
  const handleApplyNewCompanyData = (
    newData: FullPayrollData,
    spreadsheetInfo?: { id: string; url: string; title: string; modifiedTime?: string | null }
  ) => {
    abortAutoSync();
    loadRequestSeqRef.current += 1;
    deletedIdsRef.current.clear();
    fullSyncNeededRef.current = false;
    isLoggingOutOrClosingRef.current = false;
    try {
      localStorage.removeItem('payroll_company_address');
      localStorage.removeItem('payroll_company_phone');
    } catch (_) {}

    const initialLog: ActivityLogEntry = {
      id: `log-${Date.now()}-init`,
      timestamp: new Date().toISOString(),
      username: currentUser?.username || 'admin',
      userDisplayName: currentUser?.name || 'Quản Trị Hệ Thống',
      userRole: currentUser?.role || 'admin',
      googleEmail: syncState.userEmail || undefined,
      module: 'Cơ sở dữ liệu',
      action: 'Khởi tạo',
      summary: `Khởi tạo cơ sở dữ liệu mới trống hoàn toàn: ${spreadsheetInfo?.title || newData.settings?.companyName || 'Đơn vị mới'}`
    };

    runWithoutDirtyMark(() => {
      setSettings(sanitizeSettings(newData.settings));
      setEmployees(sanitizeEmployees(newData.employees));
      setDependents(sanitizeDependents(newData.dependents));
      setInsurances(sanitizeInsurances(newData.insurances));
      setMealRegistrations(sanitizeMealRegistrations(newData.mealRegistrations));
      setSpecialAllowances(sanitizeSpecialAllowances(newData.specialAllowances));
      setTimekeepings(sanitizeTimekeepings(newData.timekeepings));
      setSalaryDisbursements(sanitizeSalaryDisbursements(newData.salaryDisbursements ?? []));
      setActivityLogs([initialLog]);
      resetOfficialUsersForNewDatabase();
    });

    if (spreadsheetInfo) {
      const cleanId = extractSpreadsheetId(spreadsheetInfo.id);
      localStorage.setItem('payroll_is_demo_mode', 'false');
      saveDatabaseConnectionToStorage({
        id: cleanId,
        name: spreadsheetInfo.title,
        url: spreadsheetInfo.url
      });
      markSpreadsheetHydrated(cleanId, true, {
        employeeCount: newData.employees?.length || 0,
        dependentCount: newData.dependents?.length || 0,
        timekeepingCount: newData.timekeepings?.length || 0,
        hasCompanyName: Boolean(newData.settings?.companyName?.trim())
      });
      hydrationStatusRef.current = 'ready';
      hydratedSpreadsheetIdRef.current = cleanId;
      setHydrationStatus('ready');
      setHydratedSpreadsheetId(cleanId);
      setHydrationError(null);
      setSyncState(prev => ({
        ...prev,
        isConnected: true,
        isDemoMode: false,
        spreadsheetId: cleanId,
        spreadsheetName: spreadsheetInfo.title,
        spreadsheetUrl: spreadsheetInfo.url,
        isDataLoaded: true,
        loadedSpreadsheetId: cleanId,
        lastRemoteModifiedTime: spreadsheetInfo.modifiedTime || new Date().toISOString(),
        hasUnsyncedChanges: false,
        syncMessage: `Đang kết nối: ${spreadsheetInfo.title}`
      }));
    }
  };

  // Handler: Load full data from Google Spreadsheet & enforce complete hydration
  const handleLoadDataFromSpreadsheet = useCallback(async (
    spreadsheetId: string,
    spreadsheetName?: string
  ): Promise<boolean> => {
    const cleanId = extractSpreadsheetId(spreadsheetId);
    const reqSeq = ++loadRequestSeqRef.current;

    abortAutoSync();
    isLoggingOutOrClosingRef.current = false;
    fullSyncNeededRef.current = false;
    markSpreadsheetHydrated(null, false);
    hydrationStatusRef.current = 'loading';
    hydratedSpreadsheetIdRef.current = null;
    setHydrationStatus('loading');
    setHydratedSpreadsheetId(null);
    setHydrationError(null);
    clearWorkspaceData();
    setSyncState(prev => ({
      ...prev,
      isDataLoaded: false,
      loadedSpreadsheetId: null,
      hasUnsyncedChanges: false
    }));
    deletedIdsRef.current.clear();

    try {
      const fullData = await importFullDataFromGoogleSheets(cleanId);
      // Hủy bỏ kết quả cũ nếu người dùng đã đổi file hoặc đăng xuất trong lúc đang nạp
      if (loadRequestSeqRef.current !== reqSeq || isLoggingOutOrClosingRef.current) {
        markSpreadsheetHydrated(null, false);
        return false;
      }

      if (fullData) {
        const nextSettings = sanitizeSettings(fullData.settings);
        const sanitizedEmps = sanitizeEmployees(fullData.employees ?? []);
        const sanitizedDeps = sanitizeDependents(fullData.dependents ?? []);
        const sanitizedIns = sanitizeInsurances(fullData.insurances ?? []);
        const sanitizedMeals = sanitizeMealRegistrations(fullData.mealRegistrations ?? []);
        const sanitizedAllowances = sanitizeSpecialAllowances(fullData.specialAllowances ?? []);
        const sanitizedTks = sanitizeTimekeepings(fullData.timekeepings ?? []);
        const sanitizedDisb = sanitizeSalaryDisbursements(fullData.salaryDisbursements ?? []);
        const sanitizedLogs = sanitizeActivityLogs(fullData.activityLogs ?? []);

        try {
          localStorage.removeItem('payroll_company_address');
          localStorage.removeItem('payroll_company_phone');
        } catch (_) {}

        runWithoutDirtyMark(() => {
          setSettings(nextSettings);
          setEmployees(sanitizedEmps);
          setDependents(sanitizedDeps);
          setInsurances(sanitizedIns);
          setMealRegistrations(sanitizedMeals);
          setSpecialAllowances(sanitizedAllowances);
          setTimekeepings(sanitizedTks);
          setSalaryDisbursements(sanitizedDisb);
          setActivityLogs(sanitizedLogs);
          if (fullData.users && fullData.users.length > 0) {
            syncOfficialUsersFromSheet(fullData.users);
          } else {
            resetOfficialUsersForNewDatabase();
          }
        });

        localStorage.setItem('payroll_is_demo_mode', 'false');
        const sheetUrl = `https://docs.google.com/spreadsheets/d/${cleanId}/edit`;
        const sheetTitle = spreadsheetName || fullData.settings?.companyName || 'Bảng tính Google Sheets';
        saveDatabaseConnectionToStorage({
          id: cleanId,
          name: sheetTitle,
          url: sheetUrl
        });
        markSpreadsheetHydrated(cleanId, true, {
          employeeCount: sanitizedEmps.length,
          dependentCount: sanitizedDeps.length,
          timekeepingCount: sanitizedTks.length,
          hasCompanyName: Boolean(nextSettings.companyName?.trim())
        });
        hydrationStatusRef.current = 'ready';
        hydratedSpreadsheetIdRef.current = cleanId;
        setHydrationStatus('ready');
        setHydratedSpreadsheetId(cleanId);
        setHydrationError(null);
        setSyncState(prev => ({
          ...prev,
          isConnected: true,
          isDemoMode: false,
          spreadsheetId: cleanId,
          spreadsheetName: spreadsheetName || fullData.settings?.companyName || prev.spreadsheetName,
          spreadsheetUrl: sheetUrl,
          isDataLoaded: true,
          loadedSpreadsheetId: cleanId,
          lastRemoteModifiedTime: fullData.remoteModifiedTime || null,
          hasUnsyncedChanges: false,
          syncMessage: `Đã nạp xong dữ liệu Google Sheets: ${sheetTitle}`
        }));
        return true;
      }

      if (loadRequestSeqRef.current === reqSeq) {
        markSpreadsheetHydrated(null, false);
        hydrationStatusRef.current = 'error';
        hydratedSpreadsheetIdRef.current = null;
        setHydrationStatus('error');
        setHydratedSpreadsheetId(null);
        setHydrationError('Không nhận được dữ liệu từ Google Sheets.');
      }
      return false;
    } catch (err: any) {
      if (loadRequestSeqRef.current !== reqSeq) {
        return false;
      }
      const errMsg = err?.message || 'Lỗi khi nạp dữ liệu từ Google Sheets';
      const isAuthErr = !hasValidGoogleToken() || errMsg.includes('Chưa đăng nhập Google') || errMsg.includes('hết hạn');
      markSpreadsheetHydrated(null, false);
      hydrationStatusRef.current = 'error';
      hydratedSpreadsheetIdRef.current = null;
      setHydrationStatus('error');
      setHydratedSpreadsheetId(null);
      setHydrationError(errMsg);
      setSyncState(prev => ({
        ...prev,
        isConnected: isAuthErr ? false : prev.isConnected,
        isDataLoaded: false,
        loadedSpreadsheetId: null,
        hasUnsyncedChanges: false,
        syncMessage: isAuthErr
          ? 'Phiên đăng nhập Google đã hết hạn. Vui lòng kết nối lại tài khoản Google.'
          : errMsg
      }));
      return false;
    }
  }, [abortAutoSync, runWithoutDirtyMark, clearWorkspaceData, syncOfficialUsersFromSheet, resetOfficialUsersForNewDatabase]);

  const hasAutoLoadedOnStartupRef = useRef(false);
  useEffect(() => {
    if (!isAuthenticated) return;
    const targetId = syncState.spreadsheetId;
    if (
      targetId &&
      hydrationStatus === 'idle' &&
      syncState.isConnected &&
      hasValidGoogleToken() &&
      !hasAutoLoadedOnStartupRef.current
    ) {
      hasAutoLoadedOnStartupRef.current = true;
      handleLoadDataFromSpreadsheet(targetId, syncState.spreadsheetName || undefined);
    }
  }, [isAuthenticated, syncState.isConnected, syncState.spreadsheetId, syncState.spreadsheetName, hydrationStatus, handleLoadDataFromSpreadsheet]);

  // Employee CRUD
  const handleAddEmployeeClick = () => {
    setEmployeeToEdit(null);
    setIsEmployeeModalOpen(true);
  };

  const handleEditEmployeeClick = (emp: Employee) => {
    setEmployeeToEdit(emp);
    setIsEmployeeModalOpen(true);
  };

  const handleSaveEmployee = (emp: Employee) => {
    const exists = employees.some(e => e.id === emp.id);
    setEmployees(prev => {
      const idx = prev.findIndex(e => e.id === emp.id);
      if (idx >= 0) {
        const copy = [...prev];
        copy[idx] = emp;
        return copy;
      }
      return [...prev, emp];
    });
    logActivity(
      'Người lao động',
      exists ? 'Cập nhật' : 'Thêm mới',
      `${exists ? 'Cập nhật hồ sơ' : 'Thêm mới'} nhân viên ${emp.fullName} (${emp.employeeCode})`,
      `CCCD: ${emp.idCardNumber || '---'}`
    );
  };

  const handleBatchUpdateEmployees = (updatedList: Employee[], summaryDetail?: string) => {
    if (!updatedList || updatedList.length === 0) return;
    const mapById = new Map(updatedList.map(e => [e.id, e]));
    setEmployees(prev => prev.map(emp => mapById.get(emp.id) || emp));
    logActivity(
      'Người lao động',
      'Cập nhật hàng loạt',
      `Tạo/cập nhật quá trình làm việc hàng loạt cho ${updatedList.length} người lao động`,
      summaryDetail
    );
  };

  const handleDeleteEmployee = (id: string) => {
    const emp = employees.find(e => e.id === id);
    const empName = emp ? `${emp.fullName} (${emp.employeeCode})` : 'nhân viên này';
    setDeleteConfirmState({
      isOpen: true,
      title: 'Xác Nhận Xóa Nhân Viên',
      message: `Bạn có chắc chắn muốn xóa nhân viên "${empName}" khỏi hệ thống? Thao tác này sẽ đồng thời xóa toàn bộ dữ liệu chấm công, bảo hiểm, ăn ca, người phụ thuộc và phụ cấp liên quan.`,
      onConfirm: () => {
        deletedIdsRef.current.add(id);
        setEmployees(prev => prev.filter(e => e.id !== id));
        setTimekeepings(prev => prev.filter(t => t.employeeId !== id));
        setInsurances(prev => prev.filter(i => i.employeeId !== id));
        setMealRegistrations(prev => prev.filter(m => m.employeeId !== id));
        setDependents(prev => prev.filter(d => d.employeeId !== id));
        setSpecialAllowances(prev => prev.filter(a => a.employeeId !== id));
        logActivity('Người lao động', 'Xóa', `Xóa nhân viên ${empName}`);
        setDeleteConfirmState(prev => ({ ...prev, isOpen: false }));
      }
    });
  };

  const handleBatchDeleteEmployees = (ids: string[]) => {
    if (currentUserRole !== 'admin' || !ids || ids.length === 0) return;
    const idSet = new Set(ids);
    ids.forEach(id => deletedIdsRef.current.add(id));
    setEmployees(prev => prev.filter(e => !idSet.has(e.id)));
    setTimekeepings(prev => prev.filter(t => !idSet.has(t.employeeId)));
    setInsurances(prev => prev.filter(i => !idSet.has(i.employeeId)));
    setMealRegistrations(prev => prev.filter(m => !idSet.has(m.employeeId)));
    setDependents(prev => prev.filter(d => !idSet.has(d.employeeId)));
    setSpecialAllowances(prev => prev.filter(a => !idSet.has(a.employeeId)));
    logActivity('Người lao động', 'Xóa hàng loạt', `Xóa hàng loạt ${ids.length} nhân viên`);
  };

  const handleImportEmployees = (payload: EmployeeImportConfirmPayload) => {
    const baseTimestamp = Date.now();
    const { newEmployees: importedNew, updatedEmployees: importedUpdates } = payload;

    const newItems: Employee[] = importedNew.map((imp, idx) => {
      const cleanCccd = (imp.idCardNumber || '').trim();
      return {
        id: `emp-${baseTimestamp}-${idx}`,
        employeeCode: imp.employeeCode || `NV-${1000 + idx}`,
        fullName: (imp.fullName || '').trim().toLocaleUpperCase('vi-VN') || 'CHƯA ĐẶT TÊN',
        gender: imp.gender || 'Nam',
        nationality: (imp.nationality || '').trim() || 'Việt Nam',
        idCardNumber: cleanCccd,
        birthDate: imp.birthDate || '1995-01-01',
        issueDate: imp.issueDate || '2021-01-01',
        issuePlace: imp.issuePlace || 'Cục Cảnh sát QLHC về TTXH',
        address: imp.address || '',
        phoneNumber: imp.phoneNumber || '',
        email: imp.email || '',
        departmentId: imp.departmentId || settings.departments[0]?.id || '',
        positionId: imp.positionId || settings.positions[0]?.id || '',
        workStatus: imp.workStatus || 'active',
        startDate: imp.startDate || '2024-01-01',
        salaryBasis: imp.salaryBasis || 'monthly',
        baseSalary: imp.baseSalary ?? 10000000,
        hourlyRate: imp.hourlyRate ?? (imp.salaryBasis === 'hourly' ? 50000 : 0),
        salaryPercent: imp.salaryPercent ?? 100,
        bankAccount: imp.bankAccount || '',
        bankName: imp.bankName || 'Vietcombank',
        taxId: (imp.taxId || '').trim() || cleanCccd
      };
    });

    const updateMap = new Map(importedUpdates.map(u => [u.existingId, u]));

    setEmployees(prev => {
      const mergedExisting = prev.map(emp => {
        const update = updateMap.get(emp.id);
        if (!update) return emp;

        const nextEmp: Employee = { ...emp, ...update.data };
        // Giữ nguyên định danh, quá trình làm việc và các mốc trạng thái cũ nếu không có dữ liệu thay thế
        nextEmp.id = emp.id;
        nextEmp.workHistory = emp.workHistory;
        if (nextEmp.fullName) {
          nextEmp.fullName = nextEmp.fullName.trim().toLocaleUpperCase('vi-VN');
        }
        if (nextEmp.idCardNumber) {
          nextEmp.idCardNumber = nextEmp.idCardNumber.trim();
        }
        return nextEmp;
      });
      return newItems.length > 0 ? [...mergedExisting, ...newItems] : mergedExisting;
    });

    const summaryParts: string[] = [];
    if (newItems.length > 0) summaryParts.push(`thêm mới ${newItems.length} NV`);
    if (importedUpdates.length > 0) summaryParts.push(`cập nhật ${importedUpdates.length} NV`);
    const updateDetails = importedUpdates
      .slice(0, 10)
      .map(u => {
        const existing = employees.find(e => e.id === u.existingId);
        const label = existing ? `${existing.fullName} (${existing.employeeCode})` : u.existingId;
        const fields = u.changedFields.map(f => f.label).join(', ');
        return `${label}: [${fields}]`;
      })
      .join('; ');
    const extraCount = importedUpdates.length > 10 ? ` (+${importedUpdates.length - 10} NV khác)` : '';

    logActivity(
      'Người lao động',
      'Nhập Excel',
      `Nhập Excel: ${summaryParts.join(', ')}`,
      updateDetails ? `Cập nhật: ${updateDetails}${extraCount}` : undefined
    );
  };

  const handleUpdateEmployeeSalary = (employeeId: string, newSalary: number) => {
    const emp = employees.find(e => e.id === employeeId);
    setEmployees(prev => prev.map(e => e.id === employeeId ? { ...e, baseSalary: newSalary } : e));
    logActivity(
      'Người lao động',
      'Cập nhật',
      `Điều chỉnh mức lương cơ bản cho ${emp ? `${emp.fullName} (${emp.employeeCode})` : employeeId}`,
      `Mức mới: ${newSalary.toLocaleString('vi-VN')} đ`
    );
  };

  // Dependents CRUD
  const handleAddDependent = (dep: Dependent) => {
    setDependents(prev => [...prev, dep]);
    logActivity('Người phụ thuộc', 'Thêm mới', `Thêm người phụ thuộc ${dep.fullName}`, `Mã số/CCCD: ${dep.taxCodeOrId || '---'}`);
  };
  const handleBatchAddDependents = (newDeps: Dependent[]) => {
    setDependents(prev => [...prev, ...newDeps]);
    logActivity('Người phụ thuộc', 'Nhập Excel', `Thêm hàng loạt ${newDeps.length} người phụ thuộc`);
  };
  const handleUpdateDependent = (dep: Dependent) => {
    setDependents(prev => prev.map(d => d.id === dep.id ? dep : d));
    logActivity('Người phụ thuộc', 'Cập nhật', `Cập nhật thông tin người phụ thuộc ${dep.fullName}`);
  };
  const handleDeleteDependent = (id: string) => {
    const dep = dependents.find(d => d.id === id);
    const depName = dep ? dep.fullName : 'người phụ thuộc này';
    setDeleteConfirmState({
      isOpen: true,
      title: 'Xác Nhận Xóa Người Phụ Thuộc',
      message: `Bạn có chắc chắn muốn xóa người phụ thuộc "${depName}" khỏi hệ thống?`,
      onConfirm: () => {
        deletedIdsRef.current.add(id);
        setDependents(prev => prev.filter(d => d.id !== id));
        logActivity('Người phụ thuộc', 'Xóa', `Xóa người phụ thuộc ${depName}`);
        setDeleteConfirmState(prev => ({ ...prev, isOpen: false }));
      }
    });
  };

  const handleBatchDeleteDependents = (ids: string[]) => {
    if (currentUserRole !== 'admin' || !ids || ids.length === 0) return;
    const idSet = new Set(ids);
    ids.forEach(id => deletedIdsRef.current.add(id));
    setDependents(prev => prev.filter(d => !idSet.has(d.id)));
    logActivity('Người phụ thuộc', 'Xóa hàng loạt', `Xóa hàng loạt ${ids.length} người phụ thuộc`);
  };

  // Insurance update
  const handleUpdateInsurance = (ins: InsuranceRecord) => {
    const emp = employees.find(e => e.id === ins.employeeId);
    setInsurances(prev => {
      const idx = prev.findIndex(i => i.id === ins.id || (Boolean(ins.employeeId) && i.employeeId === ins.employeeId));
      if (idx >= 0) {
        const copy = [...prev];
        copy[idx] = ins;
        return copy;
      }
      return [...prev, ins];
    });
    logActivity(
      'Bảo hiểm xã hội',
      'Cập nhật',
      `Cập nhật hồ sơ BHXH của ${emp ? `${emp.fullName} (${emp.employeeCode})` : ins.employeeId}`,
      `Lương đóng BHXH: ${(ins.insuranceSalary || 0).toLocaleString('vi-VN')} đ`
    );
  };

  const handleBatchUpdateInsurances = (updatedList: InsuranceRecord[], summaryDetail?: string) => {
    if (!updatedList || updatedList.length === 0) return;
    setInsurances(prev => {
      const next = [...prev];
      updatedList.forEach(ins => {
        const idx = next.findIndex(i => i.id === ins.id || (Boolean(ins.employeeId) && i.employeeId === ins.employeeId));
        if (idx >= 0) next[idx] = ins;
        else next.push(ins);
      });
      return next;
    });
    logActivity(
      'Bảo hiểm xã hội',
      'Cập nhật hàng loạt',
      `Thiết lập trạng thái / quá trình tham gia BHXH hàng loạt cho ${updatedList.length} người lao động`,
      summaryDetail
    );
  };

  // Meal update
  const handleUpdateMeal = (meal: MealRegistration) => {
    const emp = employees.find(e => e.id === meal.employeeId);
    setMealRegistrations(prev => {
      const idx = prev.findIndex(m => m.id === meal.id || (m.employeeId === meal.employeeId && m.month === meal.month));
      if (idx >= 0) {
        const copy = [...prev];
        copy[idx] = meal;
        return copy;
      }
      return [...prev, meal];
    });
    logActivity(
      'Đăng ký ăn ca',
      'Cập nhật',
      `Cập nhật đăng ký ăn ca cho ${emp ? `${emp.fullName} (${emp.employeeCode})` : meal.employeeId}`,
      `Tháng: ${meal.month || `${settings.currentYear}-${String(settings.currentMonth).padStart(2, '0')}`}`
    );
  };

  const handleBatchUpdateMeals = (meals: MealRegistration[]) => {
    setMealRegistrations(prev => {
      const map = new Map(prev.map(m => [`${m.employeeId}_${m.month || ''}`, m]));
      meals.forEach(m => {
        map.set(`${m.employeeId}_${m.month || ''}`, m);
      });
      return Array.from(map.values());
    });
    logActivity('Đăng ký ăn ca', 'Cập nhật hàng loạt', `Cập nhật đăng ký ăn ca cho ${meals.length} nhân viên`);
  };

  // Allowances CRUD
  const handleAddAllowance = (a: SpecialAllowance) => {
    setSpecialAllowances(prev => [...prev, a]);
    const emp = employees.find(e => e.id === a.employeeId);
    logActivity('Phụ cấp đặc thù', 'Thêm mới', `Thêm phụ cấp "${a.name}" cho ${emp ? `${emp.fullName} (${emp.employeeCode})` : a.employeeId}`, `Số tiền: ${a.amount.toLocaleString('vi-VN')} đ`);
  };
  const handleBatchAddAllowances = (newAllowances: SpecialAllowance[]) => {
    setSpecialAllowances(prev => [...prev, ...newAllowances]);
    logActivity('Phụ cấp đặc thù', 'Thêm hàng loạt', `Thêm hàng loạt ${newAllowances.length} khoản phụ cấp`);
  };
  const handleBatchUpsertAllowances = (
    items: SpecialAllowance[],
    mode: 'overwrite' | 'skip' | 'append' = 'overwrite'
  ) => {
    setSpecialAllowances(prev => {
      if (mode === 'append') {
        return [...prev, ...items];
      }

      const next = [...prev];
      items.forEach(item => {
        const normalizedName = (item.name || '').trim().toLowerCase();
        const matchIdx = next.findIndex(existing => {
          if ((existing.id && existing.id.startsWith('adv-')) || (existing.name || '').toLowerCase().includes('tạm ứng')) {
            return false;
          }
          if (existing.employeeId !== item.employeeId || existing.month !== item.month) {
            return false;
          }
          if (item.catalogId && existing.catalogId && existing.catalogId === item.catalogId) {
            return true;
          }
          return (existing.name || '').trim().toLowerCase() === normalizedName;
        });

        if (matchIdx >= 0) {
          if (mode === 'overwrite') {
            next[matchIdx] = {
              ...next[matchIdx],
              allowanceType: item.allowanceType,
              catalogId: item.catalogId ?? next[matchIdx].catalogId,
              name: item.name,
              amount: item.amount,
              isTaxable: item.isTaxable,
              note: item.note
            };
          }
        } else {
          next.push(item);
        }
      });

      return next;
    });
    logActivity('Phụ cấp đặc thù', 'Áp dụng hàng loạt', `Áp dụng hàng loạt ${items.length} khoản phụ cấp (chế độ: ${mode})`);
  };
  const handleUpdateAllowance = (a: SpecialAllowance) => {
    setSpecialAllowances(prev => prev.map(item => item.id === a.id ? a : item));
    logActivity('Phụ cấp đặc thù', 'Cập nhật', `Cập nhật phụ cấp "${a.name}"`, `Số tiền: ${a.amount.toLocaleString('vi-VN')} đ`);
  };
  const handleDeleteAllowance = (id: string) => {
    const item = specialAllowances.find(a => a.id === id);
    const itemName = item ? item.name : 'khoản phụ cấp này';
    setDeleteConfirmState({
      isOpen: true,
      title: 'Xác Nhận Xóa Phụ Cấp',
      message: `Bạn có chắc muốn xóa khoản phụ cấp "${itemName}"?`,
      onConfirm: () => {
        deletedIdsRef.current.add(id);
        setSpecialAllowances(prev => prev.filter(item => item.id !== id));
        logActivity('Phụ cấp đặc thù', 'Xóa', `Xóa khoản phụ cấp "${itemName}"`);
        setDeleteConfirmState(prev => ({ ...prev, isOpen: false }));
      }
    });
  };

  // Timekeeping updates
  const handleUpdateTimekeeping = (tk: TimekeepingRecord) => {
    const emp = employees.find(e => e.id === tk.employeeId);
    setTimekeepings(prev => {
      const tkKey = normalizeMonthKey(tk.month, tk.year);
      const tkYear = tk.year || Number(tkKey.split('-')[0]) || settings.currentYear;
      const idx = prev.findIndex(t => 
        t.id === tk.id || 
        (t.employeeId === tk.employeeId && normalizeMonthKey(t.month, t.year) === tkKey)
      );
      if (idx >= 0) {
        const copy = [...prev];
        copy[idx] = { ...tk, month: tkKey, year: tkYear };
        return copy;
      }
      return [...prev, { ...tk, month: tkKey, year: tkYear }];
    });
    logActivity(
      'Chấm công & OT',
      'Cập nhật',
      `Cập nhật bảng công tháng ${normalizeMonthKey(tk.month, tk.year)} của ${emp ? `${emp.fullName} (${emp.employeeCode})` : tk.employeeId}`
    );
  };

  const handleBatchUpdateTimekeeping = (records: TimekeepingRecord[]) => {
    setTimekeepings(prev => {
      const map = new Map<string, TimekeepingRecord>();
      prev.forEach(t => {
        const k = `${t.employeeId}_${normalizeMonthKey(t.month, t.year)}`;
        map.set(k, t);
      });
      records.forEach(t => {
        const keyMonth = normalizeMonthKey(t.month, t.year);
        const k = `${t.employeeId}_${keyMonth}`;
        const recYear = t.year || Number(keyMonth.split('-')[0]) || settings.currentYear;
        map.set(k, { ...t, month: keyMonth, year: recYear });
      });
      return Array.from(map.values());
    });
    logActivity('Chấm công & OT', 'Cập nhật hàng loạt', `Cập nhật hàng loạt ${records.length} bản ghi chấm công`);
  };

  // Payroll updates (status, advance)
  const handleUpdatePayrollStatus = (payrollId: string, status: PaymentStatus) => {
    const p = payrolls.find(item => item.id === payrollId);
    const empId = p?.employeeId || payrollId.replace(/^pay-\d{4}-\d{2}-/, '');
    if (!empId) return;
    const emp = employees.find(e => e.id === empId);
    const monthKey = `${settings.currentYear}-${String(settings.currentMonth).padStart(2, '0')}`;
    const statusKey = `${monthKey}_${empId}`;
    const statusLabels: Record<PaymentStatus, string> = {
      draft: 'Dự thảo',
      approved: 'Đã duyệt',
      paid: 'Đã chi trả'
    };
    setSettings(prev => ({
      ...prev,
      monthlyPayrollStatuses: {
        ...(prev.monthlyPayrollStatuses || {}),
        [statusKey]: status
      }
    }));
    logActivity(
      'Bảng thanh toán lương',
      'Cập nhật trạng thái',
      `Chuyển trạng thái lương ${emp ? `${emp.fullName} (${emp.employeeCode})` : empId} tháng ${monthKey} sang "${statusLabels[status] || status}"`
    );
  };

  const handleUpdateAdvancePayment = (payrollId: string, amount: number) => {
    const p = payrolls.find(item => item.id === payrollId);
    if (!p) return;
    const empId = p.employeeId;
    const emp = employees.find(e => e.id === empId);
    const currentMonthKey = `${settings.currentYear}-${String(settings.currentMonth).padStart(2, '0')}`;
    const cleanAmount = Math.max(0, Number(amount) || 0);

    setSpecialAllowances(prev => {
      const existingIdx = prev.findIndex(
        a =>
          a.employeeId === empId &&
          ((a.id && a.id.startsWith('adv-')) || (a.name || '').toLowerCase().includes('tạm ứng')) &&
          (a.month === currentMonthKey || !a.month)
      );

      if (existingIdx >= 0) {
        if (cleanAmount === 0) {
          return prev.filter((_, i) => i !== existingIdx);
        }
        const copy = [...prev];
        copy[existingIdx] = {
          ...copy[existingIdx],
          month: currentMonthKey,
          amount: cleanAmount,
          isTaxable: false
        };
        return copy;
      }

      if (cleanAmount === 0) return prev;
      return [
        ...prev,
        {
          id: `adv-${empId}-${currentMonthKey}-${Date.now()}`,
          employeeId: empId,
          allowanceType: 'other',
          name: 'Tạm ứng lương trong tháng',
          amount: cleanAmount,
          isTaxable: false,
          month: currentMonthKey,
          note: 'Khấu trừ vào kỳ chi trả'
        }
      ];
    });
    logActivity(
      'Bảng thanh toán lương',
      'Cập nhật tạm ứng',
      `Cập nhật tạm ứng lương tháng ${currentMonthKey} cho ${emp ? `${emp.fullName} (${emp.employeeCode})` : empId}`,
      `Số tiền: ${cleanAmount.toLocaleString('vi-VN')} đ`
    );
  };

  // Salary Disbursement (Bảng chi lương / theo dõi công nợ lương) CRUD handlers
  const handleAddDisbursement = (item: SalaryDisbursement) => {
    setSalaryDisbursements(prev => [item, ...prev]);
    const emp = employees.find(e => e.id === item.employeeId);
    logActivity(
      'Bảng chi lương',
      'Thêm mới',
      `Chi lương ngày ${item.paymentDate} cho ${emp ? `${emp.fullName} (${emp.employeeCode})` : item.fullName || item.employeeId}`,
      `Số tiền: ${item.paidAmount.toLocaleString('vi-VN')} đ${item.payrollMonth ? ` · Kỳ lương: ${item.payrollMonth}` : ''}`
    );
  };

  const handleBatchAddDisbursements = (items: SalaryDisbursement[]) => {
    if (!items || items.length === 0) return;
    setSalaryDisbursements(prev => [...items, ...prev]);
    const totalAmount = items.reduce((s, i) => s + (i.paidAmount || 0), 0);
    logActivity(
      'Bảng chi lương',
      'Nhập Excel',
      `Nhập ${items.length} dòng chi lương từ Excel`,
      `Tổng số tiền: ${totalAmount.toLocaleString('vi-VN')} đ`
    );
  };

  const handleUpdateDisbursement = (updated: SalaryDisbursement) => {
    setSalaryDisbursements(prev => prev.map(d => (d.id === updated.id ? updated : d)));
    const emp = employees.find(e => e.id === updated.employeeId);
    logActivity(
      'Bảng chi lương',
      'Cập nhật',
      `Cập nhật chi lương ngày ${updated.paymentDate} cho ${emp ? `${emp.fullName} (${emp.employeeCode})` : updated.fullName || updated.employeeId}`,
      `Số tiền: ${updated.paidAmount.toLocaleString('vi-VN')} đ`
    );
  };

  const handleDeleteDisbursement = (id: string) => {
    const target = salaryDisbursements.find(d => d.id === id);
    deletedIdsRef.current.add(id);
    setSalaryDisbursements(prev => prev.filter(d => d.id !== id));
    if (target) {
      const emp = employees.find(e => e.id === target.employeeId);
      logActivity(
        'Bảng chi lương',
        'Xóa',
        `Xóa bản ghi chi lương ngày ${target.paymentDate} của ${emp ? `${emp.fullName} (${emp.employeeCode})` : target.fullName || target.employeeId}`,
        `Số tiền: ${target.paidAmount.toLocaleString('vi-VN')} đ`
      );
    }
  };

  const handleReconnectGoogleDrive = useCallback(async () => {
    if (typeof navigator !== 'undefined' && !navigator.onLine) {
      setDriveReconnectError('Thiết bị đang ngoại tuyến. Vui lòng kiểm tra kết nối Internet trước khi kết nối lại Google Drive.');
      return;
    }
    setIsReconnectingDrive(true);
    setDriveReconnectError(null);
    // Đảm bảo kết nối lại trong phiên làm việc không tự động tải đè dữ liệu đang sửa trên máy
    hasAutoLoadedOnStartupRef.current = true;
    try {
      const res = await googleSignIn();
      if (res) {
        setTokenRemainingMs(getGoogleTokenRemainingMs());
        setDriveConnectionAlert(null);
        setIsDriveBannerDismissed(false);
        setSyncState(prev => ({
          ...prev,
          isConnected: true,
          userEmail: res.user.email,
          syncMessage: 'Đã kết nối lại Google Drive thành công!'
        }));
        if (!syncState.spreadsheetId) {
          setIsSyncModalOpen(true);
        }
      }
    } catch (err: any) {
      console.error('Lỗi kết nối lại Google Drive:', err);
      setDriveReconnectError(
        err?.code === 'auth/popup-closed-by-user'
          ? 'Bạn đã đóng cửa sổ xác thực Google trước khi hoàn tất. Vui lòng bấm Kết nối lại để hoàn thành.'
          : `Không thể kết nối lại Google Drive: ${err?.message || 'Vui lòng thử lại.'}`
      );
    } finally {
      setIsReconnectingDrive(false);
    }
  }, [syncState.spreadsheetId]);

  const handleOpenPrintSlip = (empId?: string, empIds?: string[]) => {
    setSelectedSlipEmpId(empId);
    setSelectedSlipEmpIds(empIds);
    setIsPrintSlipOpen(true);
  };

  const canMonitorDrive = isAuthenticated && currentUserRole !== 'employee' && !isDemoMode;
  const isTokenExpiringSoon =
    syncState.isConnected &&
    Boolean(syncState.spreadsheetId) &&
    tokenRemainingMs > 0 &&
    tokenRemainingMs < 5 * 60 * 1000;
  const hasDriveConnectionIssue =
    canMonitorDrive &&
    (!isNetworkOnline ||
      Boolean(driveConnectionAlert) ||
      !syncState.isConnected ||
      !syncState.spreadsheetId ||
      isTokenExpiringSoon);

  const driveWarningConfig = useMemo(() => {
    if (!hasDriveConnectionIssue) return null;

    if (!isNetworkOnline) {
      return {
        severity: 'critical' as const,
        icon: 'offline' as const,
        title: 'Mất kết nối mạng — Đồng bộ Google Drive đang bị gián đoạn',
        description:
          'Thiết bị hiện không có kết nối Internet. Mọi dữ liệu bạn chỉnh sửa vẫn được giữ tạm trên trình duyệt; hãy kiểm tra đường truyền mạng và kết nối lại để đồng bộ liên tục.',
        primaryLabel: 'Thử kết nối lại Google Drive',
        actionMode: 'reconnect' as const
      };
    }

    if (driveConnectionAlert?.type === 'expired' || (!syncState.isConnected && Boolean(syncState.spreadsheetId))) {
      return {
        severity: 'critical' as const,
        icon: 'cloud-off' as const,
        title: 'Kết nối Google Drive đã hết phiên hoặc bị ngắt',
        description:
          driveConnectionAlert?.reason ||
          'Phiên kết nối tới Google Drive không còn hiệu lực. Vui lòng kết nối lại ngay để dữ liệu chấm công, ăn ca và bảng lương được đồng bộ liên tục.',
        primaryLabel: 'Kết nối lại Google Drive',
        actionMode: 'reconnect' as const
      };
    }

    if (driveConnectionAlert?.type === 'interrupted') {
      return {
        severity: 'critical' as const,
        icon: 'warning' as const,
        title: 'Kết nối Google Drive bị gián đoạn trong quá trình đồng bộ',
        description: driveConnectionAlert.reason,
        primaryLabel: 'Kết nối lại Google Drive',
        actionMode: 'reconnect' as const
      };
    }

    if (!syncState.isConnected) {
      return {
        severity: 'warning' as const,
        icon: 'cloud-off' as const,
        title: 'Chưa kết nối tài khoản Google Drive',
        description:
          'Phần mềm hiện chưa liên kết với Google Drive. Dữ liệu đang chỉ lưu tạm trên trình duyệt này — hãy kết nối Google Drive để đồng bộ an toàn và liên tục.',
        primaryLabel: 'Kết nối Google Drive ngay',
        actionMode: 'reconnect' as const
      };
    }

    if (!syncState.spreadsheetId) {
      return {
        severity: 'warning' as const,
        icon: 'link' as const,
        title: 'Chưa chọn hoặc khởi tạo bảng tính Google Sheets trên Drive',
        description:
          'Tài khoản Google đã đăng nhập nhưng chưa liên kết file bảng tính dữ liệu. Hãy mở hộp thoại đồng bộ để chọn hoặc tạo file Google Sheets.',
        primaryLabel: 'Chọn / Tạo bảng tính Drive',
        actionMode: 'open-sync' as const
      };
    }

    const minsLeft = Math.max(1, Math.ceil(tokenRemainingMs / 60000));
    return {
      severity: 'warning' as const,
      icon: 'warning' as const,
      title: `Phiên Google Drive sắp hết hạn (còn khoảng ${minsLeft} phút)`,
      description:
        'Phiên xác thực Google Drive chuẩn bị hết thời gian hiệu lực. Hãy gia hạn kết nối ngay để tránh gián đoạn khi bạn lưu và đồng bộ dữ liệu.',
      primaryLabel: 'Gia hạn kết nối Google Drive',
      actionMode: 'reconnect' as const
    };
  }, [
    hasDriveConnectionIssue,
    isNetworkOnline,
    driveConnectionAlert,
    syncState.isConnected,
    syncState.spreadsheetId,
    tokenRemainingMs
  ]);

  const isWorkspaceHydrated =
    Boolean(syncState.spreadsheetId) &&
    hydrationStatus === 'ready' &&
    Boolean(syncState.isDataLoaded) &&
    hydratedSpreadsheetId === extractSpreadsheetId(syncState.spreadsheetId || '') &&
    isSpreadsheetHydrated(syncState.spreadsheetId);
  isWorkspaceHydratedForUnloadRef.current = isWorkspaceHydrated;

  // Record user login activity once authenticated & workspace hydrated
  const prevLoggedUserIdRef = useRef<string | null>(null);
  useEffect(() => {
    if (!isAuthenticated || !currentUser) {
      prevLoggedUserIdRef.current = null;
      return;
    }
    if (isWorkspaceHydrated && prevLoggedUserIdRef.current !== currentUser.id) {
      prevLoggedUserIdRef.current = currentUser.id;
      logActivity(
        'Phiên làm việc',
        'Đăng nhập',
        `Đăng nhập hệ thống với tài khoản @${currentUser.username}`,
        syncState.spreadsheetName ? `CSDL: ${syncState.spreadsheetName}` : undefined
      );
    }
  }, [isAuthenticated, isWorkspaceHydrated, currentUser, syncState.spreadsheetName, logActivity]);

  // Đánh dấu cần đồng bộ toàn bộ bảng tính chỉ khi dữ liệu nghiệp vụ/cấu hình thực sự thay đổi sau khi nạp xong
  useEffect(() => {
    if (skipDirtyMarkRef.current) return;
    if (isWorkspaceHydrated) {
      fullSyncNeededRef.current = true;
    }
  }, [settings, employees, dependents, insurances, mealRegistrations, specialAllowances, timekeepings, salaryDisbursements, users, isWorkspaceHydrated]);

  // Serialized debounced automatic sync to Google Sheets whenever any module data/settings changes
  const latestFullPayrollDataRef = useRef(fullPayrollData);
  latestFullPayrollDataRef.current = fullPayrollData;
  const latestSpreadsheetIdRef = useRef(syncState.spreadsheetId);
  latestSpreadsheetIdRef.current = syncState.spreadsheetId;
  const latestSyncConnectedRef = useRef(syncState.isConnected);
  latestSyncConnectedRef.current = syncState.isConnected;
  latestCanAutoSyncRef.current =
    isAuthenticated &&
    !isDemoMode &&
    !isLoggingOutOrClosingRef.current &&
    isWorkspaceHydrated &&
    syncState.isConnected &&
    hasValidGoogleToken() &&
    isNetworkOnline &&
    !isSyncModalOpen &&
    !isLogoutConfirmOpen &&
    Boolean(syncState.spreadsheetId);

  useEffect(() => {
    if (!isWorkspaceHydrated || isSyncModalOpen || isLogoutConfirmOpen || !isAuthenticated) {
      abortAutoSync();
    }
  }, [isWorkspaceHydrated, isSyncModalOpen, isLogoutConfirmOpen, isAuthenticated, abortAutoSync]);

  const executeAutoSync = useCallback(async () => {
    const targetSheetId = latestSpreadsheetIdRef.current;
    const cleanTargetId = targetSheetId ? extractSpreadsheetId(targetSheetId) : '';
    const isStrictlyReady =
      latestCanAutoSyncRef.current &&
      !isLoggingOutOrClosingRef.current &&
      Boolean(cleanTargetId) &&
      hydrationStatusRef.current === 'ready' &&
      hydratedSpreadsheetIdRef.current === cleanTargetId &&
      isSpreadsheetHydrated(cleanTargetId) &&
      latestSyncConnectedRef.current &&
      hasValidGoogleToken();

    if (!isStrictlyReady || !targetSheetId) {
      abortAutoSync();
      return;
    }

    if (autoSyncInFlightRef.current) {
      pendingAutoSyncRef.current = true;
      return;
    }

    autoSyncInFlightRef.current = true;
    setSyncState(prev => (prev.isSyncing ? prev : { ...prev, isSyncing: true }));

    try {
      const shouldSyncFullWorkbook = fullSyncNeededRef.current;
      const res = shouldSyncFullWorkbook
        ? await exportDataToGoogleSheets(targetSheetId, latestFullPayrollDataRef.current, {
            allowEmptyEmployeeOverwrite: deletedIdsRef.current.size > 0
          })
        : await syncActivityLogsOnlyToSheet(
            targetSheetId,
            latestFullPayrollDataRef.current.activityLogs || []
          );

      if (shouldSyncFullWorkbook) {
        fullSyncNeededRef.current = false;
      }

      const nowStr = new Date().toLocaleTimeString('vi-VN') + ' ' + new Date().toLocaleDateString('vi-VN');
      setSyncState(prev => ({
        ...prev,
        isSyncing: false,
        hasUnsyncedChanges: pendingAutoSyncRef.current,
        lastRemoteModifiedTime: res.modifiedTime,
        lastSyncTime: nowStr,
        syncSuccess: true,
        syncMessage: shouldSyncFullWorkbook
          ? `Đã tự động đồng bộ (${res.totalUpdatedCells} ô) lúc ${nowStr}`
          : `Đã ghi nhận nhật ký phiên làm việc lên Google Sheets lúc ${nowStr}`
      }));
    } catch (err: any) {
      console.warn('Tự động đồng bộ Google Sheets thất bại:', err);
      setSyncState(prev => ({
        ...prev,
        isSyncing: false
      }));
    } finally {
      autoSyncInFlightRef.current = false;
      if (
        pendingAutoSyncRef.current &&
        latestCanAutoSyncRef.current &&
        !isLoggingOutOrClosingRef.current &&
        hydrationStatusRef.current === 'ready' &&
        isSpreadsheetHydrated(latestSpreadsheetIdRef.current)
      ) {
        pendingAutoSyncRef.current = false;
        if (autoSyncTimerRef.current) {
          window.clearTimeout(autoSyncTimerRef.current);
        }
        autoSyncTimerRef.current = window.setTimeout(() => {
          executeAutoSync();
        }, 600);
      } else {
        pendingAutoSyncRef.current = false;
      }
    }
  }, [abortAutoSync]);

  useEffect(() => {
    if (
      skipDirtyMarkRef.current ||
      !isAuthenticated ||
      isDemoMode ||
      isLoggingOutOrClosingRef.current ||
      !isWorkspaceHydrated ||
      !syncState.isConnected ||
      !hasValidGoogleToken() ||
      !isNetworkOnline ||
      isSyncModalOpen ||
      isLogoutConfirmOpen ||
      !syncState.spreadsheetId
    ) {
      return;
    }

    if (autoSyncTimerRef.current) {
      window.clearTimeout(autoSyncTimerRef.current);
    }

    autoSyncTimerRef.current = window.setTimeout(() => {
      executeAutoSync();
    }, 1200);

    return () => {
      if (autoSyncTimerRef.current) {
        window.clearTimeout(autoSyncTimerRef.current);
      }
    };
  }, [
    settings,
    employees,
    dependents,
    insurances,
    mealRegistrations,
    specialAllowances,
    timekeepings,
    salaryDisbursements,
    users,
    activityLogs,
    isAuthenticated,
    isDemoMode,
    isWorkspaceHydrated,
    syncState.isConnected,
    syncState.spreadsheetId,
    isNetworkOnline,
    isSyncModalOpen,
    isLogoutConfirmOpen,
    executeAutoSync
  ]);

  const handleReconnectAndHydrate = async () => {
    setDriveReconnectError(null);
    setIsReconnectingDrive(true);
    try {
      if (!hasValidGoogleToken()) {
        const res = await googleSignIn();
        if (res) {
          setSyncState(prev => ({
            ...prev,
            isConnected: true,
            isDemoMode: false,
            userEmail: res.user.email,
            userDisplayName: res.user.displayName
          }));
        }
      }
      if (syncState.spreadsheetId) {
        await handleLoadDataFromSpreadsheet(syncState.spreadsheetId, syncState.spreadsheetName || undefined);
      }
    } catch (err: any) {
      setDriveReconnectError(err?.message || 'Không thể kết nối Google Drive hoặc nạp dữ liệu.');
    } finally {
      setIsReconnectingDrive(false);
    }
  };

  // Gate 1: When unauthenticated, show only the 3-step Google + DB Login screen
  if (!isAuthenticated) {
    return (
      <LoginModal
        isOpen={true}
        settings={settings}
        syncState={syncState}
        setSyncState={setSyncState}
        hydrationStatus={hydrationStatus}
        hydratedSpreadsheetId={hydratedSpreadsheetId}
        hydrationError={hydrationError}
        hydrationStats={hydrationStats}
        onApplyNewCompanyData={handleApplyNewCompanyData}
        onLoadDataFromSpreadsheet={handleLoadDataFromSpreadsheet}
      />
    );
  }

  return (
    <div className="flex min-h-screen bg-slate-50 font-sans text-slate-800 relative">
      {/* Gate 2: Full blocking lock if logged in without complete data hydration for active DB */}
      {!isWorkspaceHydrated && !isLoginModalOpen && (
        <div className="fixed inset-0 z-50 bg-slate-900/75 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl border border-rose-200 shadow-2xl max-w-lg w-full p-6 space-y-4">
            <div className="flex items-start gap-3">
              <div className="w-11 h-11 rounded-xl bg-rose-100 text-rose-700 flex items-center justify-center shrink-0">
                {hydrationStatus === 'loading' ? (
                  <Loader2 className="w-6 h-6 animate-spin text-blue-600" />
                ) : (
                  <Lock className="w-6 h-6" />
                )}
              </div>
              <div className="space-y-1">
                <h2 className="text-base sm:text-lg font-bold text-slate-900">
                  {hydrationStatus === 'loading'
                    ? 'Đang nạp dữ liệu từ Google Sheets...'
                    : 'Khóa làm việc & đồng bộ đẩy lên'}
                </h2>
                <p className="text-xs text-slate-600 leading-relaxed">
                  {hydrationStatus === 'loading'
                    ? 'Hệ thống đang tải toàn bộ dữ liệu từ Google Sheets về phần mềm. Vui lòng đợi hoàn tất trước khi thao tác.'
                    : 'Dữ liệu cho cơ sở dữ liệu hiện tại chưa được nạp xong sau khi đăng nhập. Hệ thống không cho phép làm việc hoặc đẩy dữ liệu lên cho đến khi nạp xong dữ liệu từ Google Sheets.'}
                </p>
              </div>
            </div>

            {(hydrationError || driveReconnectError) && (
              <div className="p-3 bg-rose-50 border border-rose-200 rounded-xl text-xs text-rose-800 flex items-start gap-2">
                <ShieldAlert className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
                <span>{driveReconnectError || hydrationError}</span>
              </div>
            )}

            <div className="flex flex-col sm:flex-row gap-2.5 pt-1">
              {syncState.spreadsheetId && (
                <button
                  type="button"
                  disabled={hydrationStatus === 'loading' || isReconnectingDrive}
                  onClick={handleReconnectAndHydrate}
                  className="flex-1 inline-flex items-center justify-center gap-2 px-4 py-2.5 bg-slate-900 hover:bg-slate-800 text-white font-bold text-xs rounded-xl cursor-pointer disabled:opacity-60"
                >
                  <RefreshCw className={`w-4 h-4 ${hydrationStatus === 'loading' || isReconnectingDrive ? 'animate-spin' : ''}`} />
                  <span>
                    {hydrationStatus === 'loading' || isReconnectingDrive
                      ? 'Đang nạp dữ liệu...'
                      : 'Kết nối Google & Nạp xong dữ liệu'}
                  </span>
                </button>
              )}
              <button
                type="button"
                disabled={hydrationStatus === 'loading'}
                onClick={() => setIsLoginModalOpen(true)}
                className="px-4 py-2.5 bg-white hover:bg-slate-50 text-slate-700 border border-slate-300 font-semibold text-xs rounded-xl cursor-pointer disabled:opacity-50"
              >
                Chọn DB / Đăng nhập lại
              </button>
              <button
                type="button"
                onClick={() => {
                  isLoggingOutOrClosingRef.current = true;
                  loadRequestSeqRef.current += 1;
                  abortAutoSync();
                  markSpreadsheetHydrated(null, false);
                  hydrationStatusRef.current = 'idle';
                  hydratedSpreadsheetIdRef.current = null;
                  setHydrationStatus('idle');
                  setHydratedSpreadsheetId(null);
                  clearWorkspaceData();
                  setSyncState(prev => ({ ...prev, isDataLoaded: false, loadedSpreadsheetId: null, hasUnsyncedChanges: false }));
                  logout();
                }}
                className="px-4 py-2.5 bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 font-semibold text-xs rounded-xl cursor-pointer"
              >
                Đăng xuất an toàn
              </button>
            </div>
          </div>
        </div>
      )}
      {/* Sidebar Navigation */}
      <Sidebar
        activeTab={activeTab}
        onSelectTab={setActiveTab}
        isOpenMobile={isMobileSidebarOpen}
        onCloseMobile={() => setIsMobileSidebarOpen(false)}
        onOpenSyncModal={() => setIsSyncModalOpen(true)}
        onRequestLogout={() => setIsLogoutConfirmOpen(true)}
        isCollapsed={isSidebarCollapsed}
        onToggleCollapse={handleToggleSidebarCollapse}
        isWorkspaceLocked={!isWorkspaceHydrated}
      />

      {/* Main Content Area */}
      <div className="flex-1 flex flex-col min-w-0">
        <Navbar
          settings={settings}
          syncState={syncState}
          hydrationStatus={hydrationStatus}
          onOpenSync={() => setIsSyncModalOpen(true)}
          onToggleSidebar={() => setIsMobileSidebarOpen(prev => !prev)}
          isSidebarCollapsed={isSidebarCollapsed}
          onToggleSidebarCollapse={handleToggleSidebarCollapse}
          employees={employees}
          onMonthChange={handleMonthChange}
          onOpenUserManagement={() => setActiveTab('users')}
          onOpenChangePassword={() => setIsChangePasswordOpen(true)}
          onOpenLoginModal={() => setIsLoginModalOpen(true)}
          onRequestLogout={() => setIsLogoutConfirmOpen(true)}
        />

        <main
          aria-disabled={!isWorkspaceHydrated}
          className={`flex-1 w-full min-w-0 px-3 sm:px-4 lg:px-6 py-4 space-y-5 transition-opacity ${
            !isWorkspaceHydrated ? 'opacity-40 pointer-events-none select-none' : ''
          }`}
        >
          {driveWarningConfig && !isDriveBannerDismissed && (
            <div
              role="alert"
              className={`rounded-2xl border p-3.5 sm:p-4 shadow-xs transition-all ${
                driveWarningConfig.severity === 'critical'
                  ? 'bg-rose-50 border-rose-300 text-rose-950'
                  : 'bg-amber-50 border-amber-300 text-amber-950'
              }`}
            >
              <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
                <div className="flex items-start gap-3 min-w-0">
                  <div
                    className={`w-9 h-9 rounded-xl flex items-center justify-center shrink-0 mt-0.5 ${
                      driveWarningConfig.severity === 'critical'
                        ? 'bg-rose-100 text-rose-700 border border-rose-200'
                        : 'bg-amber-100 text-amber-700 border border-amber-200'
                    }`}
                  >
                    {driveWarningConfig.icon === 'offline' && <WifiOff className="w-5 h-5" />}
                    {driveWarningConfig.icon === 'cloud-off' && <CloudOff className="w-5 h-5" />}
                    {driveWarningConfig.icon === 'link' && <Link2 className="w-5 h-5" />}
                    {driveWarningConfig.icon === 'warning' && <AlertTriangle className="w-5 h-5" />}
                  </div>
                  <div className="min-w-0 space-y-1">
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="font-bold text-sm leading-snug">
                        {driveWarningConfig.title}
                      </span>
                      {syncState.spreadsheetName && (
                        <span className="text-[11px] font-semibold px-2 py-0.5 rounded-md bg-white/80 border border-slate-200 text-slate-700 truncate max-w-[260px]">
                          File: {syncState.spreadsheetName}
                        </span>
                      )}
                    </div>
                    <p
                      className={`text-xs leading-relaxed ${
                        driveWarningConfig.severity === 'critical' ? 'text-rose-800' : 'text-amber-800'
                      }`}
                    >
                      {driveWarningConfig.description}
                    </p>
                    {driveReconnectError && (
                      <p className="text-xs font-semibold text-rose-700 pt-0.5">
                        {driveReconnectError}
                      </p>
                    )}
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-2 shrink-0 pl-12 lg:pl-0">
                  <button
                    type="button"
                    disabled={isReconnectingDrive}
                    onClick={() => {
                      if (driveWarningConfig.actionMode === 'open-sync') {
                        setIsSyncModalOpen(true);
                      } else {
                        handleReconnectGoogleDrive();
                      }
                    }}
                    className={`inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-bold text-white shadow-xs transition-all cursor-pointer disabled:opacity-60 disabled:cursor-not-allowed ${
                      driveWarningConfig.severity === 'critical'
                        ? 'bg-rose-600 hover:bg-rose-700'
                        : 'bg-amber-600 hover:bg-amber-700'
                    }`}
                  >
                    <RefreshCw className={`w-3.5 h-3.5 ${isReconnectingDrive ? 'animate-spin' : ''}`} />
                    <span>{isReconnectingDrive ? 'Đang kết nối...' : driveWarningConfig.primaryLabel}</span>
                  </button>

                  {driveWarningConfig.actionMode !== 'open-sync' && (
                    <button
                      type="button"
                      onClick={() => setIsSyncModalOpen(true)}
                      className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl text-xs font-semibold bg-white hover:bg-slate-50 text-slate-700 border border-slate-300 transition-colors cursor-pointer"
                    >
                      Mở bảng đồng bộ
                    </button>
                  )}

                  <button
                    type="button"
                    onClick={() => setIsDriveBannerDismissed(true)}
                    title="Thu gọn thông báo này tạm thời"
                    className="p-1.5 rounded-lg text-slate-500 hover:text-slate-800 hover:bg-white/70 transition-colors cursor-pointer"
                  >
                    <X className="w-4 h-4" />
                  </button>
                </div>
              </div>
            </div>
          )}

          {activeTab === 'dashboard' && (
            <DashboardView
              employees={employees}
              payrolls={payrolls}
              timekeepings={timekeepings}
              dependents={dependents}
              settings={settings}
              syncState={syncState}
              onOpenSync={() => setIsSyncModalOpen(true)}
              onNavigate={setActiveTab}
              onPrintPayroll={() => setIsPrintPayrollOpen(true)}
              onPrintAllSlips={() => handleOpenPrintSlip()}
            />
          )}

          {activeTab === 'my_payslip' && (
            <MyPayslipView
              employees={employees}
              payrolls={payrolls}
              timekeepings={timekeepings}
              settings={settings}
              onPrintSlip={handleOpenPrintSlip}
            />
          )}

          {activeTab === 'users' && (
            <UserManagementView
              employees={employees}
              onLogActivity={(action, summary, details) =>
                logActivity('Người dùng & Phân quyền', action, summary, details)
              }
            />
          )}

          {activeTab === 'activity_logs' && canViewActivityLogs && (
            <ActivityLogView
              logs={activityLogs}
              spreadsheetName={syncState.spreadsheetName}
            />
          )}

          {activeTab === 'payroll' && (
            <PayrollView
              payrolls={payrolls}
              employees={employees}
              timekeepings={timekeepings}
              insurances={insurances}
              mealRegistrations={mealRegistrations}
              specialAllowances={specialAllowances}
              dependents={dependents}
              salaryDisbursements={salaryDisbursements}
              settings={settings}
              syncState={syncState}
              currentUsername={currentUser?.username}
              onOpenSync={() => setIsSyncModalOpen(true)}
              onPrintPayroll={(depId) => {
                setPrintPayrollDepartmentId(depId);
                setIsPrintPayrollOpen(true);
              }}
              onPrintSlip={handleOpenPrintSlip}
              onUpdatePayrollStatus={handleUpdatePayrollStatus}
              onUpdateAdvancePayment={handleUpdateAdvancePayment}
              onAddDisbursement={handleAddDisbursement}
              onBatchAddDisbursements={handleBatchAddDisbursements}
              onUpdateDisbursement={handleUpdateDisbursement}
              onDeleteDisbursement={handleDeleteDisbursement}
              onNavigateToAnnual={() => setActiveTab('annual_payroll')}
              onReorderEmployees={setEmployees}
            />
          )}

          {activeTab === 'annual_payroll' && (
            <AnnualPayrollView
              employees={employees}
              timekeepings={timekeepings}
              insurances={insurances}
              mealRegistrations={mealRegistrations}
              specialAllowances={specialAllowances}
              dependents={dependents}
              settings={settings}
              onReorderEmployees={setEmployees}
            />
          )}

          {activeTab === 'timekeeping' && (
            <TimekeepingView
              timekeepings={timekeepings}
              employees={employees}
              settings={settings}
              mealRegistrations={mealRegistrations}
              onUpdateTimekeeping={handleUpdateTimekeeping}
              onBatchUpdateTimekeeping={handleBatchUpdateTimekeeping}
              onMonthChange={handleMonthChange}
              onReorderEmployees={setEmployees}
            />
          )}

          {activeTab === 'employees' && (
            <EmployeesView
              employees={employees}
              departments={settings.departments}
              positions={settings.positions}
              settings={settings}
              insurances={insurances}
              onAddEmployee={handleAddEmployeeClick}
              onEditEmployee={handleEditEmployeeClick}
              onDeleteEmployee={handleDeleteEmployee}
              onBatchDeleteEmployees={handleBatchDeleteEmployees}
              onImportEmployees={handleImportEmployees}
              onUpdateEmployeeSalary={handleUpdateEmployeeSalary}
              onUpdateEmployee={handleSaveEmployee}
              onBatchUpdateEmployees={handleBatchUpdateEmployees}
              onUpdateSettings={handleUpdateSettings}
              onReorderEmployees={setEmployees}
            />
          )}

          {activeTab === 'insurance' && (
            <InsuranceView
              insurances={insurances}
              employees={employees}
              settings={settings}
              onUpdateInsurance={handleUpdateInsurance}
              onBatchUpdateInsurances={handleBatchUpdateInsurances}
              onUpdateSettings={handleUpdateSettings}
              onReorderEmployees={setEmployees}
              onNavigateToInsuranceSettings={() => {
                setSettingsTargetTab('insurance_rules');
                setActiveTab('settings');
              }}
            />
          )}

          {activeTab === 'dependents' && (
            <DependentsView
              dependents={dependents}
              employees={employees}
              settings={settings}
              onAddDependent={handleAddDependent}
              onUpdateDependent={handleUpdateDependent}
              onDeleteDependent={handleDeleteDependent}
              onBatchDeleteDependents={handleBatchDeleteDependents}
              onBatchAddDependents={handleBatchAddDependents}
            />
          )}

          {activeTab === 'meal' && (
            <MealView
              mealRegistrations={mealRegistrations}
              employees={employees}
              timekeepings={timekeepings}
              settings={settings}
              onUpdateMeal={handleUpdateMeal}
              onBatchUpdateMeals={handleBatchUpdateMeals}
              onReorderEmployees={setEmployees}
            />
          )}

          {activeTab === 'allowances' && (
            <AllowancesView
              specialAllowances={specialAllowances}
              employees={employees}
              settings={settings}
              onUpdateSettings={handleUpdateSettings}
              onAddAllowance={handleAddAllowance}
              onUpdateAllowance={handleUpdateAllowance}
              onDeleteAllowance={handleDeleteAllowance}
              onBatchAddAllowances={handleBatchAddAllowances}
              onBatchUpsertAllowances={handleBatchUpsertAllowances}
            />
          )}

          {activeTab === 'tax' && (
            <TaxReportView
              payrolls={payrolls}
              employees={employees}
              settings={settings}
              timekeepings={timekeepings}
              insurances={insurances}
              mealRegistrations={mealRegistrations}
              specialAllowances={specialAllowances}
              dependents={dependents}
              onUpdateSettings={handleUpdateSettings}
              onReorderEmployees={setEmployees}
            />
          )}

          {activeTab === 'settings' && (
            <SettingsView
              settings={settings}
              onUpdateSettings={handleUpdateSettings}
              syncState={syncState}
              initialTab={settingsTargetTab}
              onInitialTabConsumed={() => setSettingsTargetTab(null)}
            />
          )}
        </main>
      </div>

      {/* Modals */}
      <GoogleSyncModal
        isOpen={isSyncModalOpen}
        onClose={() => setIsSyncModalOpen(false)}
        syncState={syncState}
        setSyncState={setSyncState}
        hydrationStatus={hydrationStatus}
        onAbortAutoSync={abortAutoSync}
        payrollData={fullPayrollData}
        deletedIds={deletedIdsRef.current}
        onDataImported={handleDataImported}
        onLogActivity={logActivity}
      />

      <PrintSlipModal
        isOpen={isPrintSlipOpen}
        onClose={() => setIsPrintSlipOpen(false)}
        employees={employees}
        payrolls={payrolls}
        settings={settings}
        selectedEmployeeId={selectedSlipEmpId}
        initialSelectedEmployeeIds={selectedSlipEmpIds}
        month={`${settings.currentMonth}/${settings.currentYear}`}
      />

      <PrintPayrollModal
        isOpen={isPrintPayrollOpen}
        onClose={() => {
          setIsPrintPayrollOpen(false);
          setPrintPayrollDepartmentId(undefined);
        }}
        employees={employees}
        payrolls={payrolls}
        settings={settings}
        month={`${settings.currentMonth}/${settings.currentYear}`}
        initialDepartmentId={printPayrollDepartmentId}
      />

      <EmployeeModal
        isOpen={isEmployeeModalOpen}
        onClose={() => setIsEmployeeModalOpen(false)}
        onSave={handleSaveEmployee}
        departments={settings.departments}
        positions={settings.positions}
        employeeToEdit={employeeToEdit}
      />

      {/* Login & Security Modals */}
      <LoginModal
        isOpen={isLoginModalOpen}
        onClose={() => setIsLoginModalOpen(false)}
        settings={settings}
        syncState={syncState}
        setSyncState={setSyncState}
        hydrationStatus={hydrationStatus}
        hydratedSpreadsheetId={hydratedSpreadsheetId}
        hydrationError={hydrationError}
        hydrationStats={hydrationStats}
        onApplyNewCompanyData={handleApplyNewCompanyData}
        onLoadDataFromSpreadsheet={handleLoadDataFromSpreadsheet}
      />

      <ChangePasswordModal
        isOpen={isChangePasswordOpen}
        onClose={() => setIsChangePasswordOpen(false)}
      />

      <LogoutSyncConfirmModal
        isOpen={isLogoutConfirmOpen}
        onClose={() => setIsLogoutConfirmOpen(false)}
        syncState={syncState}
        setSyncState={setSyncState}
        hydrationStatus={hydrationStatus}
        onAbortAutoSync={abortAutoSync}
        payrollData={fullPayrollData}
        deletedIds={deletedIdsRef.current}
        onDirectLogout={() => {
          isLoggingOutOrClosingRef.current = true;
          loadRequestSeqRef.current += 1;
          abortAutoSync();
          setIsLogoutConfirmOpen(false);
          if (syncState.spreadsheetId && !syncState.isDemoMode) {
            saveDatabaseConnectionToStorage({
              id: syncState.spreadsheetId,
              name: syncState.spreadsheetName,
              url: syncState.spreadsheetUrl
            });
          }
          markSpreadsheetHydrated(null, false);
          hydrationStatusRef.current = 'idle';
          hydratedSpreadsheetIdRef.current = null;
          setHydrationStatus('idle');
          setHydratedSpreadsheetId(null);
          clearWorkspaceData();
          setSyncState(prev => ({ ...prev, isDataLoaded: false, loadedSpreadsheetId: null, hasUnsyncedChanges: false }));
          logout();
        }}
        onOpenSyncModal={() => {
          setIsLogoutConfirmOpen(false);
          setIsSyncModalOpen(true);
        }}
      />

      <ConfirmModal
        isOpen={deleteConfirmState.isOpen}
        title={deleteConfirmState.title}
        message={deleteConfirmState.message}
        onConfirm={deleteConfirmState.onConfirm}
        onCancel={() => setDeleteConfirmState(prev => ({ ...prev, isOpen: false }))}
      />
    </div>
  );
}

export default function App() {
  return (
    <ErrorBoundary>
      <AuthRoleProvider>
        <PayrollAppContent />
      </AuthRoleProvider>
    </ErrorBoundary>
  );
}
