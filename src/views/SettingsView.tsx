import React, { useState, useRef, useMemo, useEffect } from 'react';
import { 
  Building, 
  UserCheck, 
  Calendar, 
  Settings2, 
  ShieldCheck, 
  Percent, 
  Clock, 
  Plus, 
  Trash2, 
  Save, 
  CheckCircle2, 
  Utensils, 
  CalendarDays, 
  Sparkles, 
  Sliders, 
  Pencil, 
  Check, 
  X,
  CalendarRange,
  History,
  Info,
  Download,
  Upload,
  ArrowUpDown,
  ArrowUp,
  ArrowDown,
  FileSpreadsheet,
  AlertOctagon,
  AlertTriangle,
  RotateCcw,
  Moon,
  Sun,
  ChevronDown,
  ChevronUp
} from 'lucide-react';
import * as XLSX from 'xlsx';
import {
  SystemSettings,
  GoogleSyncState,
  Department,
  Position,
  Holiday,
  SalaryCalculationBasis,
  FixedDaysOffPolicy,
  TaxBracket,
  TaxExemptionRules,
  InsuranceRatePeriod,
  OvertimeRatePeriod,
  FamilyDeductionPeriod,
  TaxBracketPeriod,
  TaxWithholdingPeriod,
  TaxExemptionPeriod
} from '../types';
import {
  formatVND,
  calculateStandardDaysFromPolicy,
  DEFAULT_TAX_BRACKETS,
  DEFAULT_TAX_EXEMPTION_RULES,
  getAvailableYears,
  normalizeToMonthKey,
  getInsuranceRatesForMonth,
  getOvertimeRatesForMonth,
  getFamilyDeductionsForMonth,
  getTaxBracketsForMonth,
  getTaxWithholdingForMonth,
  getTaxExemptionRulesForMonth,
  findPeriodOverlaps,
  findCandidatePeriodOverlaps
} from '../utils/payrollCalculator';
import {
  buildDepartmentHierarchy,
  normalizeDepartmentLevels,
  getInvalidParentIdsForDepartment,
  getDepartmentOptionLabel
} from '../utils/departmentHelper';
import { useAuthRole } from '../context/AuthRoleContext';
import { EditTaxBracketsModal, TaxBracketPeriodEditPayload } from '../components/EditTaxBracketsModal';
import { EditTaxExemptionModal, TaxExemptionPeriodEditPayload } from '../components/EditTaxExemptionModal';
import { ConfirmModal } from '../components/ConfirmModal';
import { PeriodOverlapAlert } from '../components/PeriodOverlapAlert';
import { VietnameseDatePicker } from '../components/VietnameseDatePicker';
import {
  formatLunarFull,
  formatLunarShort,
  getSolar2LunarFromIso,
  getSuggestedHolidaysForYear,
  getVietnameseEventsForDate,
  getWeekdayVN,
  SuggestedHolidayItem
} from '../utils/vietnameseLunarCalendar';
import { fetchSpreadsheetLegalInfo, checkLegalInfoMismatch, SpreadsheetLegalInfo } from '../services/googleSheetsService';


type SettingsTabId = 'general' | 'payroll_rules' | 'insurance_rules' | 'departments' | 'positions' | 'holidays';

interface SettingsViewProps {
  settings: SystemSettings;
  onUpdateSettings: (newSettings: SystemSettings) => void;
  syncState?: GoogleSyncState;
  initialTab?: SettingsTabId | null;
  onInitialTabConsumed?: () => void;
}

export const SettingsView: React.FC<SettingsViewProps> = ({
  settings,
  onUpdateSettings,
  syncState,
  initialTab,
  onInitialTabConsumed
}) => {
  const { canEditSettings } = useAuthRole();
  const [formData, setFormData] = useState<SystemSettings>(settings);

  // Sync formData whenever settings prop updates (e.g. from Google Sheets import or session restore)
  React.useEffect(() => {
    setFormData(settings);
  }, [settings]);

  const [saveSuccess, setSaveSuccess] = useState(false);
  const [activeTab, setActiveTab] = useState<SettingsTabId>(() => initialTab || 'general');

  React.useEffect(() => {
    if (initialTab) {
      setActiveTab(initialTab);
      onInitialTabConsumed?.();
      window.scrollTo({ top: 0, behavior: 'smooth' });
    }
  }, [initialTab, onInitialTabConsumed]);
  const [standardConfigYear, setStandardConfigYear] = useState<number>(settings.currentYear || 2026);

  // Thông tin pháp nhân Google Sheets & Kiểm tra sai lệch
  const [sheetLegalInfo, setSheetLegalInfo] = useState<SpreadsheetLegalInfo | null>(null);
  const [isLoadingSheetLegal, setIsLoadingSheetLegal] = useState(false);
  const [showLegalMismatchSaveModal, setShowLegalMismatchSaveModal] = useState(false);

  // Chức năng cho phép tự động lưu toàn bộ cấu hình khi có thay đổi (Mặc định: BẬT)
  const [autoSaveEnabled, setAutoSaveEnabled] = useState<boolean>(() => {
    if (typeof settings.autoSaveSettings === 'boolean') return settings.autoSaveSettings;
    const saved = localStorage.getItem('payroll_auto_save_settings');
    if (saved !== null) return saved === 'true';
    return true; // Mặc định bật
  });
  const [lastAutoSaveTime, setLastAutoSaveTime] = useState<string | null>(null);
  const [autoSaveBlockedDueToMismatch, setAutoSaveBlockedDueToMismatch] = useState(false);

  // Bảng tính Google Sheets đang kết nối
  const targetSpreadsheetId = syncState?.spreadsheetId || (() => {
    try {
      const saved = localStorage.getItem('payroll_saved_database_info');
      if (saved) return JSON.parse(saved).id;
    } catch (_) {}
    return null;
  })();
  const isConnectedToSheet = Boolean(syncState?.isConnected && targetSpreadsheetId && !syncState?.isDemoMode);

  useEffect(() => {
    let isMounted = true;
    if (isConnectedToSheet && targetSpreadsheetId) {
      setIsLoadingSheetLegal(true);
      fetchSpreadsheetLegalInfo(targetSpreadsheetId)
        .then(info => {
          if (isMounted) setSheetLegalInfo(info);
        })
        .catch(err => {
          console.warn('Lỗi đọc thông tin pháp nhân Google Sheets trong Cài đặt:', err);
        })
        .finally(() => {
          if (isMounted) setIsLoadingSheetLegal(false);
        });
    } else {
      setSheetLegalInfo(null);
    }
    return () => {
      isMounted = false;
    };
  }, [isConnectedToSheet, targetSpreadsheetId]);

  // Kiểm tra thông tin pháp nhân đơn vị (Tên đơn vị/Doanh nghiệp và mã số thuế) so với Google Sheets
  const legalMismatch = checkLegalInfoMismatch(formData, sheetLegalInfo);

  // Giá trị hiện hành theo Tháng/Năm làm việc hiện tại (lấy từ Cấu hình theo từng thời điểm Từ Tháng -> Đến Tháng)
  const effectiveOtRates = useMemo(
    () => getOvertimeRatesForMonth(formData, formData.currentYear, formData.currentMonth),
    [formData]
  );
  const effectiveFamilyDeductions = useMemo(
    () => getFamilyDeductionsForMonth(formData, formData.currentYear, formData.currentMonth),
    [formData]
  );
  const effectiveTaxBrackets = useMemo(
    () => getTaxBracketsForMonth(formData, formData.currentYear, formData.currentMonth),
    [formData]
  );
  const effectiveTaxWithholding = useMemo(
    () => getTaxWithholdingForMonth(formData, formData.currentYear, formData.currentMonth),
    [formData]
  );
  const effectiveTaxExemption = useMemo(
    () => getTaxExemptionRulesForMonth(formData, formData.currentYear, formData.currentMonth),
    [formData]
  );
  const effectiveInsuranceRates = useMemo(
    () => getInsuranceRatesForMonth(formData, formData.currentYear, formData.currentMonth),
    [formData]
  );

  // Đồng bộ các thông số hiện hành vào các trường cấp cao của SystemSettings để đồng bộ Google Sheets & báo cáo
  const syncEffectivePeriodsToSettings = (s: SystemSettings): SystemSettings => {
    const ot = getOvertimeRatesForMonth(s, s.currentYear, s.currentMonth);
    const fam = getFamilyDeductionsForMonth(s, s.currentYear, s.currentMonth);
    const tb = getTaxBracketsForMonth(s, s.currentYear, s.currentMonth);
    const tw = getTaxWithholdingForMonth(s, s.currentYear, s.currentMonth);
    const te = getTaxExemptionRulesForMonth(s, s.currentYear, s.currentMonth);
    const ins = getInsuranceRatesForMonth(s, s.currentYear, s.currentMonth);
    return {
      ...s,
      otWeekdayRate: ot.otWeekdayRate,
      otWeekendRate: ot.otWeekendRate,
      otHolidayRate: ot.otHolidayRate,
      otNightBonusRate: ot.otNightBonusRate,
      personalDeduction: fam.personalDeduction,
      dependentDeduction: fam.dependentDeduction,
      monthlyMealFlatRate: fam.monthlyMealFlatRate,
      taxBrackets: tb.brackets,
      taxWithholdingRateResident: tw.taxWithholdingRateResident,
      taxWithholdingThreshold: tw.taxWithholdingThreshold,
      taxWithholdingRateNonResident: tw.taxWithholdingRateNonResident,
      taxExemptionRules: te.rules,
      socialInsRateEmployee: ins.socialInsRateEmployee,
      healthInsRateEmployee: ins.healthInsRateEmployee,
      unemploymentInsRateEmployee: ins.unemploymentInsRateEmployee,
      socialInsRateEmployer: ins.socialInsRateEmployer,
      healthInsRateEmployer: ins.healthInsRateEmployer,
      unemploymentInsRateEmployer: ins.unemploymentInsRateEmployer,
      tradeUnionRateEmployer: ins.tradeUnionRateEmployer
    };
  };


  // Modals / new items
  const [newDep, setNewDep] = useState({ code: '', name: '', parentId: '', managerName: '', description: '' });
  const newDepNameInputRef = useRef<HTMLInputElement | null>(null);
  const [newPos, setNewPos] = useState({ code: '', name: '', responsibilityAllowance: 0 });
  const [newHol, setNewHol] = useState({ date: '2026-09-02', name: '', isPaid: true });
  const [isTaxBracketsModalOpen, setIsTaxBracketsModalOpen] = useState(false);
  const [isTaxExemptionModalOpen, setIsTaxExemptionModalOpen] = useState(false);

  // Modal quản lý giai đoạn áp dụng tỷ lệ đóng BHXH theo thời gian
  const [isInsurancePeriodModalOpen, setIsInsurancePeriodModalOpen] = useState(false);
  const [periodForm, setPeriodForm] = useState<{
    id: string | null;
    fromMonth: string;
    toMonth: string;
    isOngoing: boolean;
    name: string;
    socialInsRateEmployee: number;
    healthInsRateEmployee: number;
    unemploymentInsRateEmployee: number;
    socialInsRateEmployer: number;
    healthInsRateEmployer: number;
    unemploymentInsRateEmployer: number;
    tradeUnionRateEmployer: number;
    note: string;
  }>({
    id: null,
    fromMonth: `${settings.currentYear || 2026}-01`,
    toMonth: '',
    isOngoing: true,
    name: 'Giai đoạn chuẩn quy định',
    socialInsRateEmployee: 8.0,
    healthInsRateEmployee: 1.5,
    unemploymentInsRateEmployee: 1.0,
    socialInsRateEmployer: 17.5,
    healthInsRateEmployer: 3.0,
    unemploymentInsRateEmployer: 1.0,
    tradeUnionRateEmployer: 2.0,
    note: ''
  });

  // Modal quản lý giai đoạn OT theo thời gian
  const [otPeriodModal, setOtPeriodModal] = useState<{
    isOpen: boolean;
    id: string | null;
    name: string;
    fromMonth: string;
    toMonth: string;
    isOngoing: boolean;
    otWeekdayRatePercent: number;
    otWeekendRatePercent: number;
    otHolidayRatePercent: number;
    otNightBonusRatePercent: number;
    note: string;
  } | null>(null);

  // Modal quản lý giai đoạn Giảm trừ gia cảnh & ăn ca theo thời gian
  const [familyDedPeriodModal, setFamilyDedPeriodModal] = useState<{
    isOpen: boolean;
    id: string | null;
    name: string;
    fromMonth: string;
    toMonth: string;
    isOngoing: boolean;
    personalDeduction: number;
    dependentDeduction: number;
    monthlyMealFlatRate: number;
    note: string;
  } | null>(null);

  // Modal quản lý giai đoạn Khấu trừ % thuế tại nguồn theo thời gian
  const [taxWithholdingPeriodModal, setTaxWithholdingPeriodModal] = useState<{
    isOpen: boolean;
    id: string | null;
    name: string;
    fromMonth: string;
    toMonth: string;
    isOngoing: boolean;
    taxWithholdingRateResident: number;
    taxWithholdingThreshold: number;
    taxWithholdingRateNonResident: number;
    note: string;
  } | null>(null);

  // Payload sửa Biểu thuế lũy tiến & Quy tắc miễn thuế theo giai đoạn thời gian
  const [editingTaxBracketPeriod, setEditingTaxBracketPeriod] = useState<TaxBracketPeriodEditPayload | null>(null);
  const [editingTaxExemptionPeriod, setEditingTaxExemptionPeriod] = useState<TaxExemptionPeriodEditPayload | null>(null);

  // Xác nhận & cảnh báo trùng thời gian giữa các giai đoạn trong modal cài đặt
  const [confirmOverlapModalKey, setConfirmOverlapModalKey] = useState<'ot' | 'family' | 'withholding' | 'insurance' | null>(null);
  const [periodModalError, setPeriodModalError] = useState<string | null>(null);

  // Phân tích trùng thời gian cho toàn bộ 6 bảng cấu hình theo giai đoạn
  const otOverlaps = useMemo(
    () => findPeriodOverlaps(formData.otRatePeriods, p => p.name || `${p.fromMonth} → ${p.toMonth || 'Nay'}`),
    [formData.otRatePeriods]
  );
  const familyDedOverlaps = useMemo(
    () => findPeriodOverlaps(formData.familyDeductionPeriods, p => p.name || `${p.fromMonth} → ${p.toMonth || 'Nay'}`),
    [formData.familyDeductionPeriods]
  );
  const taxBracketOverlaps = useMemo(
    () => findPeriodOverlaps(formData.taxBracketPeriods, p => p.name || `${p.fromMonth} → ${p.toMonth || 'Nay'}`),
    [formData.taxBracketPeriods]
  );
  const taxWithholdingOverlaps = useMemo(
    () => findPeriodOverlaps(formData.taxWithholdingPeriods, p => p.name || `${p.fromMonth} → ${p.toMonth || 'Nay'}`),
    [formData.taxWithholdingPeriods]
  );
  const taxExemptionOverlaps = useMemo(
    () => findPeriodOverlaps(formData.taxExemptionPeriods, p => p.name || `${p.fromMonth} → ${p.toMonth || 'Nay'}`),
    [formData.taxExemptionPeriods]
  );
  const insuranceRateOverlaps = useMemo(
    () => findPeriodOverlaps(formData.insuranceRatePeriods, p => p.name || `${p.fromMonth} → ${p.toMonth || 'Nay'}`),
    [formData.insuranceRatePeriods]
  );

  const payrollOverlapSections = useMemo(() => {
    const sections: string[] = [];
    if (otOverlaps.hasOverlap) sections.push('Hệ số OT theo thời điểm');
    if (familyDedOverlaps.hasOverlap) sections.push('Mức giảm trừ gia cảnh theo thời điểm');
    if (taxBracketOverlaps.hasOverlap) sections.push('Biểu thuế lũy tiến theo thời điểm');
    if (taxWithholdingOverlaps.hasOverlap) sections.push('Khấu trừ % thuế tại nguồn theo thời điểm');
    if (taxExemptionOverlaps.hasOverlap) sections.push('Thu nhập miễn thuế TNCN theo thời điểm');
    return sections;
  }, [
    otOverlaps.hasOverlap,
    familyDedOverlaps.hasOverlap,
    taxBracketOverlaps.hasOverlap,
    taxWithholdingOverlaps.hasOverlap,
    taxExemptionOverlaps.hasOverlap
  ]);

  // Kiểm tra trùng thời gian trực tiếp khi đang nhập trong 4 modal inline
  const otCandidateOverlaps = useMemo(() => {
    if (!otPeriodModal?.isOpen) return { hasOverlap: false, conflicts: [], summaryMessage: '' };
    return findCandidatePeriodOverlaps(
      formData.otRatePeriods,
      {
        id: otPeriodModal.id,
        fromMonth: otPeriodModal.fromMonth,
        toMonth: otPeriodModal.toMonth,
        isOngoing: otPeriodModal.isOngoing
      },
      p => p.name || `${p.fromMonth} → ${p.toMonth || 'Nay'}`
    );
  }, [formData.otRatePeriods, otPeriodModal]);

  const familyDedCandidateOverlaps = useMemo(() => {
    if (!familyDedPeriodModal?.isOpen) return { hasOverlap: false, conflicts: [], summaryMessage: '' };
    return findCandidatePeriodOverlaps(
      formData.familyDeductionPeriods,
      {
        id: familyDedPeriodModal.id,
        fromMonth: familyDedPeriodModal.fromMonth,
        toMonth: familyDedPeriodModal.toMonth,
        isOngoing: familyDedPeriodModal.isOngoing
      },
      p => p.name || `${p.fromMonth} → ${p.toMonth || 'Nay'}`
    );
  }, [formData.familyDeductionPeriods, familyDedPeriodModal]);

  const taxWithholdingCandidateOverlaps = useMemo(() => {
    if (!taxWithholdingPeriodModal?.isOpen) return { hasOverlap: false, conflicts: [], summaryMessage: '' };
    return findCandidatePeriodOverlaps(
      formData.taxWithholdingPeriods,
      {
        id: taxWithholdingPeriodModal.id,
        fromMonth: taxWithholdingPeriodModal.fromMonth,
        toMonth: taxWithholdingPeriodModal.toMonth,
        isOngoing: taxWithholdingPeriodModal.isOngoing
      },
      p => p.name || `${p.fromMonth} → ${p.toMonth || 'Nay'}`
    );
  }, [formData.taxWithholdingPeriods, taxWithholdingPeriodModal]);

  const insuranceCandidateOverlaps = useMemo(() => {
    if (!isInsurancePeriodModalOpen) return { hasOverlap: false, conflicts: [], summaryMessage: '' };
    return findCandidatePeriodOverlaps(
      formData.insuranceRatePeriods,
      {
        id: periodForm.id,
        fromMonth: periodForm.fromMonth,
        toMonth: periodForm.toMonth,
        isOngoing: periodForm.isOngoing
      },
      p => p.name || `${p.fromMonth} → ${p.toMonth || 'Nay'}`
    );
  }, [formData.insuranceRatePeriods, isInsurancePeriodModalOpen, periodForm.id, periodForm.fromMonth, periodForm.toMonth, periodForm.isOngoing]);

  // Hàm lưu cấu hình hệ thống
  const executeSave = (dataToSave: SystemSettings, isAuto = false) => {
    try {
      if (dataToSave.address && dataToSave.address.trim()) {
        localStorage.setItem('payroll_company_address', dataToSave.address.trim());
      }
      if (dataToSave.phoneNumber && dataToSave.phoneNumber.trim() && dataToSave.phoneNumber !== 'capped' && dataToSave.phoneNumber !== 'fully_exempt') {
        localStorage.setItem('payroll_company_phone', dataToSave.phoneNumber.trim());
      }
    } catch (_) {}
    onUpdateSettings(dataToSave);
    if (!isAuto) {
      setSaveSuccess(true);
      setTimeout(() => setSaveSuccess(false), 3500);
    } else {
      const timeStr = new Date().toLocaleTimeString('vi-VN');
      setLastAutoSaveTime(timeStr);
    }
    setAutoSaveBlockedDueToMismatch(false);
  };

  // Bật/tắt chế độ tự động lưu
  const handleToggleAutoSave = (enable: boolean) => {
    setAutoSaveEnabled(enable);
    localStorage.setItem('payroll_auto_save_settings', String(enable));
    const updated = { ...formData, autoSaveSettings: enable };
    setFormData(updated);
    onUpdateSettings(updated);
  };

  // Tự động lưu toàn bộ cấu hình khi có thay đổi (kèm chặn nếu sai thông tin đơn vị / MST)
  const isInitialMount = useRef(true);
  useEffect(() => {
    if (isInitialMount.current) {
      isInitialMount.current = false;
      return;
    }
    if (!autoSaveEnabled || !canEditSettings) return;

    // Khi lưu cấu hình nếu thông tin pháp nhân đơn vị (Tên đơn vị và MST) sai so với Google Sheets đang kết nối:
    // Cảnh báo đỏ sai thông tin trước khi lưu, cập nhật cấu hình -> Tạm dừng tự động lưu để cảnh báo
    if (isConnectedToSheet && legalMismatch.isMismatch) {
      setAutoSaveBlockedDueToMismatch(true);
      return;
    }

    setAutoSaveBlockedDueToMismatch(false);
    const timer = setTimeout(() => {
      executeSave(formData, true);
    }, 700);

    return () => clearTimeout(timer);
  }, [formData, autoSaveEnabled, isConnectedToSheet, legalMismatch.isMismatch]);

  // Xử lý khi nhấn nút Lưu Toàn Bộ Cấu Hình
  const handleSave = (e?: React.FormEvent) => {
    if (e) e.preventDefault();

    // Nếu thông tin pháp nhân (Tên đơn vị hoặc MST) sai so với dữ liệu Google Sheets đang kết nối:
    // CẢNH BÁO ĐỎ SAI THÔNG TIN TRƯỚC KHI LƯU, CẬP NHẬT CẤU HÌNH
    if (isConnectedToSheet && legalMismatch.isMismatch) {
      setShowLegalMismatchSaveModal(true);
      return;
    }

    executeSave(formData, false);
  };

  // Tiếp tục lưu cấu hình dù có sai lệch pháp nhân (người dùng đã xác nhận)
  const handleConfirmSaveWithMismatch = () => {
    setShowLegalMismatchSaveModal(false);
    executeSave(formData, false);
  };

  // Khắc phục nhanh: Cập nhật Tên đơn vị và MST từ Google Sheets vào cấu hình rồi lưu
  const handleSyncLegalInfoFromSheet = () => {
    if (!sheetLegalInfo) return;
    const updated: SystemSettings = {
      ...formData,
      companyName: sheetLegalInfo.companyName || formData.companyName,
      taxCode: sheetLegalInfo.taxCode || formData.taxCode
    };
    setFormData(updated);
    executeSave(updated, false);
    setShowLegalMismatchSaveModal(false);
  };

  const depHierarchy = useMemo(
    () => buildDepartmentHierarchy(formData.departments || []),
    [formData.departments]
  );

  const selectedNewDepLevel = useMemo(() => {
    if (!newDep.parentId) return 1;
    const parentNode = depHierarchy.find(item => item.department.id === newDep.parentId);
    return parentNode ? parentNode.level + 1 : 1;
  }, [newDep.parentId, depHierarchy]);

  const handleAddDepartment = () => {
    if (!newDep.code.trim() || !newDep.name.trim()) {
      alert('Vui lòng nhập Mã và Tên phòng ban / đơn vị');
      return;
    }
    const item: Department = {
      id: `dep-${Date.now()}`,
      code: newDep.code.toUpperCase().trim(),
      name: newDep.name.trim(),
      parentId: newDep.parentId ? newDep.parentId : undefined,
      managerName: newDep.managerName.trim(),
      description: newDep.description.trim()
    };
    const nextDeps = normalizeDepartmentLevels([...formData.departments, item]);
    const updated = { ...formData, departments: nextDeps };
    setFormData(updated);
    onUpdateSettings(updated);
    setNewDep(prev => ({ ...prev, code: '', name: '', managerName: '', description: '' }));
  };

  const handleQuickAddChildDepartment = (parentDep: Department) => {
    setNewDep({
      code: '',
      name: '',
      parentId: parentDep.id,
      managerName: '',
      description: ''
    });
    setTimeout(() => {
      newDepNameInputRef.current?.focus();
    }, 30);
  };

  const [deleteConfirmModal, setDeleteConfirmModal] = useState<{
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

  const handleDeleteDepartment = (id: string) => {
    const dep = formData.departments.find(d => d.id === id);
    const depName = dep ? dep.name : 'phòng ban này';
    const directChildrenCount = formData.departments.filter(d => d.parentId === id).length;
    setDeleteConfirmModal({
      isOpen: true,
      title: 'Xác Nhận Xóa Phòng Ban',
      message:
        directChildrenCount > 0
          ? `Đơn vị "${depName}" đang có ${directChildrenCount} bộ phận/tổ trực thuộc. Khi xóa, các đơn vị cấp dưới sẽ được chuyển lên cấp trên gần nhất. Bạn có chắc chắn muốn xóa?`
          : `Bạn có chắc chắn muốn xóa phòng ban "${depName}"?`,
      onConfirm: () => {
        const nextDeps = normalizeDepartmentLevels(
          formData.departments
            .filter(d => d.id !== id)
            .map(d => (d.parentId === id ? { ...d, parentId: dep?.parentId || undefined } : d))
        );
        const updated = { ...formData, departments: nextDeps };
        setFormData(updated);
        onUpdateSettings(updated);
        setDeleteConfirmModal(prev => ({ ...prev, isOpen: false }));
      }
    });
  };

  const handleAddPosition = () => {
    if (!newPos.code || !newPos.name) {
      alert('Vui lòng nhập Mã và Tên chức vụ');
      return;
    }
    const item: Position = {
      id: `pos-${Date.now()}`,
      code: newPos.code.toUpperCase().trim(),
      name: newPos.name.trim(),
      responsibilityAllowance: Number(newPos.responsibilityAllowance) || 0
    };
    const updated = { ...formData, positions: [...formData.positions, item] };
    setFormData(updated);
    onUpdateSettings(updated);
    setNewPos({ code: '', name: '', responsibilityAllowance: 0 });
  };

  const handleDeletePosition = (id: string) => {
    const pos = formData.positions.find(p => p.id === id);
    const posName = pos ? pos.name : 'chức vụ này';
    setDeleteConfirmModal({
      isOpen: true,
      title: 'Xác Nhận Xóa Chức Vụ',
      message: `Bạn có chắc chắn muốn xóa chức vụ "${posName}"?`,
      onConfirm: () => {
        const updated = { ...formData, positions: formData.positions.filter(p => p.id !== id) };
        setFormData(updated);
        onUpdateSettings(updated);
        setDeleteConfirmModal(prev => ({ ...prev, isOpen: false }));
      }
    });
  };

  // Holidays state: Sắp xếp theo ngày nghỉ (asc: tăng dần, desc: giảm dần)
  const [holidaySortOrder, setHolidaySortOrder] = useState<'asc' | 'desc'>('asc');
  const [holidayNotice, setHolidayNotice] = useState<{ type: 'success' | 'info' | 'error'; message: string } | null>(null);
  const holidayFileInputRef = useRef<HTMLInputElement>(null);

  // Bộ chọn ngày Âm/Dương & Gợi ý ngày nghỉ lễ theo năm dương lịch
  const [showHolidayDatePicker, setShowHolidayDatePicker] = useState(false);
  const [suggestionYear, setSuggestionYear] = useState<number>(settings.currentYear || 2026);
  const [showSuggestionsPanel, setShowSuggestionsPanel] = useState(true);
  const [suggestionFilterMode, setSuggestionFilterMode] = useState<'all' | 'statutory'>('all');
  const [selectedSuggestionIds, setSelectedSuggestionIds] = useState<string[]>([]);

  const existingHolidayDateSet = useMemo(
    () => new Set((formData.holidays || []).map(h => (h.date || '').trim())),
    [formData.holidays]
  );

  const newHolLunarInfo = useMemo(() => getSolar2LunarFromIso(newHol.date), [newHol.date]);
  const newHolWeekday = useMemo(() => getWeekdayVN(newHol.date), [newHol.date]);
  const newHolVietnamEvents = useMemo(() => getVietnameseEventsForDate(newHol.date), [newHol.date]);

  const yearSuggestedHolidays = useMemo(() => {
    const all = getSuggestedHolidaysForYear(suggestionYear);
    if (suggestionFilterMode === 'statutory') {
      return all.filter(i => i.isStatutory);
    }
    return all;
  }, [suggestionYear, suggestionFilterMode]);

  const statutoryPendingForYear = useMemo(
    () => getSuggestedHolidaysForYear(suggestionYear).filter(i => i.isStatutory && !existingHolidayDateSet.has(i.date)),
    [suggestionYear, existingHolidayDateSet]
  );

  const sortedHolidays = useMemo(() => {
    return [...formData.holidays].sort((a, b) => {
      const cmp = (a.date || '').localeCompare(b.date || '');
      return holidaySortOrder === 'asc' ? cmp : -cmp;
    });
  }, [formData.holidays, holidaySortOrder]);

  const recalculateStandardConfigsForHolidays = (base: SystemSettings, nextHolidays: Holiday[]): SystemSettings => {
    const defaultPol = base.fixedDaysOffPolicy || 'sundays_and_half_saturdays';
    if (defaultPol === 'custom') {
      return { ...base, holidays: nextHolidays };
    }
    const newConfigs = { ...(base.monthlyStandardConfigs || {}) };
    const yearsToUpdate = Array.from(new Set([base.currentYear || 2026, standardConfigYear]));
    yearsToUpdate.forEach(yr => {
      for (let m = 1; m <= 12; m++) {
        const mKey = `${yr}-${String(m).padStart(2, '0')}`;
        const pol = base.monthlyPolicyConfigs?.[mKey] || defaultPol;
        if (pol !== 'custom') {
          newConfigs[mKey] = calculateStandardDaysFromPolicy(yr, m, pol, nextHolidays);
        }
      }
    });
    const curKey = `${base.currentYear || 2026}-${String(base.currentMonth || 1).padStart(2, '0')}`;
    const curPol = base.monthlyPolicyConfigs?.[curKey] || defaultPol;
    return {
      ...base,
      holidays: nextHolidays,
      monthlyStandardConfigs: newConfigs,
      standardWorkDays: curPol !== 'custom' && newConfigs[curKey] ? newConfigs[curKey] : base.standardWorkDays
    };
  };

  const handleAddHoliday = () => {
    if (!newHol.name.trim() || !newHol.date) {
      setHolidayNotice({ type: 'error', message: 'Vui lòng nhập đầy đủ Ngày và Tên ngày nghỉ lễ.' });
      return;
    }
    if (formData.holidays.some(h => (h.date || '').trim() === newHol.date.trim())) {
      setHolidayNotice({ type: 'error', message: `Ngày nghỉ lễ ${newHol.date} đã tồn tại trong danh sách!` });
      return;
    }
    const item: Holiday = {
      id: `hol-${Date.now()}`,
      date: newHol.date,
      name: newHol.name.trim(),
      isPaid: newHol.isPaid
    };
    const updated = recalculateStandardConfigsForHolidays(formData, [...formData.holidays, item]);
    setFormData(updated);
    onUpdateSettings(updated);
    setNewHol({ date: newHol.date, name: '', isPaid: true });
    setHolidayNotice({ type: 'success', message: `Đã thêm mới ngày lễ "${item.name}" (${item.date})!` });
    setTimeout(() => setHolidayNotice(null), 3500);
  };

  const handleBatchAddSuggestedHolidays = (itemsToAdd: SuggestedHolidayItem[], labelContext: string) => {
    if (!canEditSettings) return;
    const existingSet = new Set(formData.holidays.map(h => (h.date || '').trim()));
    const freshItems: Holiday[] = [];
    let skipped = 0;

    itemsToAdd.forEach((sug, idx) => {
      if (existingSet.has(sug.date)) {
        skipped += 1;
      } else {
        existingSet.add(sug.date);
        freshItems.push({
          id: `hol-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
          date: sug.date,
          name: sug.name,
          isPaid: sug.isPaid
        });
      }
    });

    if (freshItems.length === 0) {
      setHolidayNotice({
        type: 'info',
        message: `${labelContext}: Toàn bộ ${skipped} ngày gợi ý đều đã có trong danh sách hiện tại.`
      });
      return;
    }

    const updated = recalculateStandardConfigsForHolidays(formData, [...formData.holidays, ...freshItems]);
    setFormData(updated);
    onUpdateSettings(updated);
    setSelectedSuggestionIds([]);
    setHolidayNotice({
      type: 'success',
      message: `${labelContext}: Đã thêm nhanh ${freshItems.length} ngày nghỉ lễ vào danh sách${skipped > 0 ? ` (bỏ qua ${skipped} ngày đã có)` : ''}!`
    });
    setTimeout(() => setHolidayNotice(null), 4000);
  };

  const handleDeleteHoliday = (id: string) => {
    const hol = formData.holidays.find(h => h.id === id);
    const holName = hol ? `${hol.name} (${hol.date})` : 'ngày nghỉ lễ này';
    setDeleteConfirmModal({
      isOpen: true,
      title: 'Xác Nhận Xóa Ngày Nghỉ Lễ',
      message: `Bạn có chắc chắn muốn xóa ngày nghỉ lễ "${holName}" khỏi hệ thống?`,
      onConfirm: () => {
        const updated = recalculateStandardConfigsForHolidays(
          formData,
          formData.holidays.filter(h => h.id !== id)
        );
        setFormData(updated);
        onUpdateSettings(updated);
        setDeleteConfirmModal(prev => ({ ...prev, isOpen: false }));
        setHolidayNotice({ type: 'info', message: `Đã xóa ngày nghỉ lễ "${holName}".` });
        setTimeout(() => setHolidayNotice(null), 3000);
      }
    });
  };

  // Xuất danh sách Ngày nghỉ lễ ra file Excel
  const handleExportHolidaysExcel = () => {
    const list = [...formData.holidays].sort((a, b) => (a.date || '').localeCompare(b.date || ''));
    const rows = [
      [`DANH SÁCH NGÀY NGHỈ LỄ TẾT TRONG NĂM`],
      [`Đơn vị: ${formData.companyName}`],
      [`Năm áp dụng: ${formData.currentYear || 2026}`],
      [],
      ['STT', 'Ngày Nghỉ (YYYY-MM-DD)', 'Tên Ngày Nghỉ Lễ / Tết', 'Hưởng Nguyên Lương', 'Ghi Chú'],
      ...list.map((h, idx) => [
        idx + 1,
        h.date,
        h.name,
        h.isPaid ? 'Hưởng 100% Lương' : 'Không hưởng lương',
        h.isPaid ? 'Được tính nguyên lương theo Bộ luật Lao động' : ''
      ])
    ];

    const ws = XLSX.utils.aoa_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'NgayNghiLeTet');
    XLSX.writeFile(wb, `Danh_Sach_Ngay_Nghi_Le_Tet_${formData.currentYear || 2026}.xlsx`);
  };

  // Nhập danh sách Ngày nghỉ lễ từ file Excel & tự động bỏ ngày trùng đã có
  const handleImportHolidaysExcel = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const bstr = evt.target?.result;
        const wb = XLSX.read(bstr, { type: 'binary', cellDates: true });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const rawData = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1 });

        if (!rawData || rawData.length === 0) {
          setHolidayNotice({ type: 'error', message: 'File Excel không có dữ liệu hoặc không đọc được!' });
          return;
        }

        // Tìm dòng tiêu đề chứa "Ngày" hoặc "Ngày Nghỉ" hoặc "Tên"
        let headerRowIndex = 0;
        let dateColIndex = -1;
        let nameColIndex = -1;
        let paidColIndex = -1;

        for (let r = 0; r < Math.min(10, rawData.length); r++) {
          const row = rawData[r] || [];
          for (let c = 0; c < row.length; c++) {
            const cell = String(row[c] || '').toLowerCase().trim();
            if (cell.includes('ngày') && (cell.includes('nghỉ') || cell.includes('lễ') || cell.includes('yyyy') || cell.includes('date'))) {
              dateColIndex = c;
              headerRowIndex = r;
            } else if (cell.includes('tên') && (cell.includes('lễ') || cell.includes('nghỉ') || cell.includes('name'))) {
              nameColIndex = c;
            } else if (cell.includes('hưởng') || cell.includes('lương') || cell.includes('paid')) {
              paidColIndex = c;
            }
          }
          if (dateColIndex !== -1 && nameColIndex !== -1) {
            break;
          }
        }

        // Nếu không tự nhận diện được tiêu đề, dùng mặc định
        if (dateColIndex === -1 || nameColIndex === -1) {
          headerRowIndex = 0;
          for (let r = 0; r < Math.min(10, rawData.length); r++) {
            const row = rawData[r] || [];
            if (row.length >= 2) {
              const str0 = String(row[0] || '').trim();
              const str1 = String(row[1] || '').trim();
              if (/\d{4}-\d{2}-\d{2}|\d{1,2}\/\d{1,2}\/\d{4}/.test(str0)) {
                dateColIndex = 0;
                nameColIndex = 1;
                paidColIndex = 2;
                headerRowIndex = r - 1;
                break;
              } else if (/\d{4}-\d{2}-\d{2}|\d{1,2}\/\d{1,2}\/\d{4}/.test(str1)) {
                dateColIndex = 1;
                nameColIndex = 2;
                paidColIndex = 3;
                headerRowIndex = r - 1;
                break;
              }
            }
          }
          if (dateColIndex === -1) dateColIndex = 1;
          if (nameColIndex === -1) nameColIndex = 2;
          if (paidColIndex === -1) paidColIndex = 3;
        }

        // Tập hợp các ngày đã có trong hệ thống để tự động bỏ trùng
        const existingDateSet = new Set(formData.holidays.map(h => (h.date || '').trim()));
        const seenInFile = new Set<string>();
        let skippedDuplicateCount = 0;
        let invalidDateCount = 0;
        const newHolidays: Holiday[] = [];

        for (let r = headerRowIndex + 1; r < rawData.length; r++) {
          const row = rawData[r];
          if (!row || row.length === 0) continue;

          let rawDate = row[dateColIndex];
          let rawName = row[nameColIndex];
          let rawPaid = row[paidColIndex];

          if (rawDate === undefined || rawDate === null || String(rawDate).trim() === '') continue;

          // Xử lý chuẩn hóa ngày về YYYY-MM-DD
          let parsedDate = '';
          if (rawDate instanceof Date) {
            const y = rawDate.getFullYear();
            const m = String(rawDate.getMonth() + 1).padStart(2, '0');
            const d = String(rawDate.getDate()).padStart(2, '0');
            parsedDate = `${y}-${m}-${d}`;
          } else {
            const dStr = String(rawDate).trim();
            if (/^\d{4}-\d{2}-\d{2}$/.test(dStr)) {
              parsedDate = dStr;
            } else if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(dStr)) {
              const parts = dStr.split('/');
              parsedDate = `${parts[2]}-${parts[1].padStart(2, '0')}-${parts[0].padStart(2, '0')}`;
            } else if (/^\d{1,2}-\d{1,2}-\d{4}$/.test(dStr)) {
              const parts = dStr.split('-');
              parsedDate = `${parts[2]}-${parts[1].padStart(2, '0')}-${parts[0].padStart(2, '0')}`;
            } else if (typeof rawDate === 'number') {
              // Excel serial date number
              const parsedEpoch = new Date((rawDate - (25567 + 2)) * 86400 * 1000);
              const y = parsedEpoch.getFullYear();
              const m = String(parsedEpoch.getMonth() + 1).padStart(2, '0');
              const d = String(parsedEpoch.getDate()).padStart(2, '0');
              parsedDate = `${y}-${m}-${d}`;
            }
          }

          if (!parsedDate || !/^\d{4}-\d{2}-\d{2}$/.test(parsedDate)) {
            invalidDateCount++;
            continue;
          }

          // Tự động bỏ ngày trùng đã có trong danh sách hiện tại hoặc lặp trong file
          if (existingDateSet.has(parsedDate) || seenInFile.has(parsedDate)) {
            skippedDuplicateCount++;
            continue;
          }

          seenInFile.add(parsedDate);

          const holidayName = String(rawName || '').trim() || `Nghỉ lễ ${parsedDate}`;
          const isPaidStr = String(rawPaid || '').toLowerCase().trim();
          const isPaid = isPaidStr.includes('không') || isPaidStr === 'false' || isPaidStr === '0' ? false : true;

          newHolidays.push({
            id: `hol-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
            date: parsedDate,
            name: holidayName,
            isPaid
          });
        }

        if (newHolidays.length === 0) {
          if (skippedDuplicateCount > 0) {
            setHolidayNotice({
              type: 'info',
              message: `Toàn bộ ${skippedDuplicateCount} ngày lễ trong file đều đã tồn tại trong hệ thống (đã tự động bỏ qua toàn bộ ngày trùng lặp).`
            });
          } else {
            setHolidayNotice({
              type: 'error',
              message: 'Không tìm thấy dòng ngày nghỉ hợp lệ trong file Excel tải lên.'
            });
          }
          return;
        }

        const updatedHolidays = [...formData.holidays, ...newHolidays];
        const updated = recalculateStandardConfigsForHolidays(formData, updatedHolidays);
        setFormData(updated);
        onUpdateSettings(updated);

        setHolidayNotice({
          type: 'success',
          message: `Đã nhập thành công ${newHolidays.length} ngày nghỉ lễ mới (đã tự động bỏ qua ${skippedDuplicateCount} ngày bị trùng lặp)!`
        });
        setTimeout(() => setHolidayNotice(null), 5000);
      } catch (err: any) {
        console.error('Lỗi nhập Excel ngày lễ:', err);
        setHolidayNotice({ type: 'error', message: `Lỗi khi đọc file Excel: ${err.message}` });
      } finally {
        if (holidayFileInputRef.current) {
          holidayFileInputRef.current.value = '';
        }
      }
    };
    reader.readAsBinaryString(file);
  };

  // Handlers: Quản lý giai đoạn áp dụng tỷ lệ đóng BHXH theo thời gian
  const handleOpenAddPeriod = () => {
    setConfirmOverlapModalKey(null);
    setPeriodModalError(null);
    setPeriodForm({
      id: null,
      fromMonth: `${formData.currentYear || 2026}-01`,
      toMonth: '',
      isOngoing: true,
      name: `Quy định mới áp dụng từ năm ${formData.currentYear || 2026}`,
      socialInsRateEmployee: effectiveInsuranceRates.socialInsRateEmployee ?? 8.0,
      healthInsRateEmployee: effectiveInsuranceRates.healthInsRateEmployee ?? 1.5,
      unemploymentInsRateEmployee: effectiveInsuranceRates.unemploymentInsRateEmployee ?? 1.0,
      socialInsRateEmployer: effectiveInsuranceRates.socialInsRateEmployer ?? 17.5,
      healthInsRateEmployer: effectiveInsuranceRates.healthInsRateEmployer ?? 3.0,
      unemploymentInsRateEmployer: effectiveInsuranceRates.unemploymentInsRateEmployer ?? 1.0,
      tradeUnionRateEmployer: effectiveInsuranceRates.tradeUnionRateEmployer ?? 2.0,
      note: ''
    });
    setIsInsurancePeriodModalOpen(true);
  };

  const handleOpenEditPeriod = (period: InsuranceRatePeriod) => {
    setConfirmOverlapModalKey(null);
    setPeriodModalError(null);
    setPeriodForm({
      id: period.id,
      fromMonth: period.fromMonth,
      toMonth: period.toMonth || '',
      isOngoing: !period.toMonth,
      name: period.name || '',
      socialInsRateEmployee: period.socialInsRateEmployee,
      healthInsRateEmployee: period.healthInsRateEmployee,
      unemploymentInsRateEmployee: period.unemploymentInsRateEmployee,
      socialInsRateEmployer: period.socialInsRateEmployer,
      healthInsRateEmployer: period.healthInsRateEmployer,
      unemploymentInsRateEmployer: period.unemploymentInsRateEmployer,
      tradeUnionRateEmployer: period.tradeUnionRateEmployer,
      note: period.note || ''
    });
    setIsInsurancePeriodModalOpen(true);
  };

  const handleDeletePeriod = (id: string) => {
    const period = (formData.insuranceRatePeriods || []).find(p => p.id === id);
    const periodName = period ? (period.name || period.fromMonth) : 'giai đoạn này';
    setDeleteConfirmModal({
      isOpen: true,
      title: 'Xác Nhận Xóa Giai Đoạn Đóng BHXH',
      message: `Bạn có chắc chắn muốn xóa giai đoạn áp dụng tỷ lệ đóng BHXH "${periodName}"?`,
      onConfirm: () => {
        const updated = syncEffectivePeriodsToSettings({
          ...formData,
          insuranceRatePeriods: (formData.insuranceRatePeriods || []).filter(p => p.id !== id)
        });
        setFormData(updated);
        onUpdateSettings(updated);
        setDeleteConfirmModal(prev => ({ ...prev, isOpen: false }));
      }
    });
  };

  const commitSaveInsurancePeriod = () => {
    const normFrom = normalizeToMonthKey(periodForm.fromMonth) || periodForm.fromMonth;
    const rawTo = periodForm.isOngoing ? '' : periodForm.toMonth;
    const normTo = rawTo ? (normalizeToMonthKey(rawTo) || rawTo) : '';
    const currentList = [...(formData.insuranceRatePeriods || [])];
    let updatedList: InsuranceRatePeriod[];

    if (periodForm.id) {
      updatedList = currentList.map(p =>
        p.id === periodForm.id
          ? {
              ...p,
              fromMonth: normFrom,
              toMonth: normTo,
              name: periodForm.name.trim() || `Quy định từ ${normFrom}`,
              socialInsRateEmployee: Number(periodForm.socialInsRateEmployee) || 0,
              healthInsRateEmployee: Number(periodForm.healthInsRateEmployee) || 0,
              unemploymentInsRateEmployee: Number(periodForm.unemploymentInsRateEmployee) || 0,
              socialInsRateEmployer: Number(periodForm.socialInsRateEmployer) || 0,
              healthInsRateEmployer: Number(periodForm.healthInsRateEmployer) || 0,
              unemploymentInsRateEmployer: Number(periodForm.unemploymentInsRateEmployer) || 0,
              tradeUnionRateEmployer: Number(periodForm.tradeUnionRateEmployer) || 0,
              note: periodForm.note.trim()
            }
          : p
      );
    } else {
      const newPeriod: InsuranceRatePeriod = {
        id: `irp-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        fromMonth: normFrom,
        toMonth: normTo,
        name: periodForm.name.trim() || `Quy định từ ${normFrom}`,
        socialInsRateEmployee: Number(periodForm.socialInsRateEmployee) || 0,
        healthInsRateEmployee: Number(periodForm.healthInsRateEmployee) || 0,
        unemploymentInsRateEmployee: Number(periodForm.unemploymentInsRateEmployee) || 0,
        socialInsRateEmployer: Number(periodForm.socialInsRateEmployer) || 0,
        healthInsRateEmployer: Number(periodForm.healthInsRateEmployer) || 0,
        unemploymentInsRateEmployer: Number(periodForm.unemploymentInsRateEmployer) || 0,
        tradeUnionRateEmployer: Number(periodForm.tradeUnionRateEmployer) || 0,
        note: periodForm.note.trim()
      };
      updatedList = [...currentList, newPeriod];
    }

    updatedList.sort((a, b) => (b.fromMonth || '').localeCompare(a.fromMonth || ''));

    const updated = syncEffectivePeriodsToSettings({
      ...formData,
      insuranceRatePeriods: updatedList
    });
    setFormData(updated);
    onUpdateSettings(updated);
    setConfirmOverlapModalKey(null);
    setPeriodModalError(null);
    setIsInsurancePeriodModalOpen(false);
  };

  const handleSavePeriod = (e: React.FormEvent) => {
    e.preventDefault();
    const normFrom = normalizeToMonthKey(periodForm.fromMonth) || periodForm.fromMonth;
    if (!normFrom) {
      setPeriodModalError('Vui lòng chọn tháng bắt đầu áp dụng');
      return;
    }
    const rawTo = periodForm.isOngoing ? '' : periodForm.toMonth;
    const normTo = rawTo ? (normalizeToMonthKey(rawTo) || rawTo) : '';
    if (normTo && normTo < normFrom) {
      setPeriodModalError('Tháng kết thúc phải lớn hơn hoặc bằng tháng bắt đầu áp dụng');
      return;
    }
    setPeriodModalError(null);

    if (insuranceCandidateOverlaps.hasOverlap && confirmOverlapModalKey !== 'insurance') {
      setConfirmOverlapModalKey('insurance');
      return;
    }
    commitSaveInsurancePeriod();
  };

  // --- CRUD Handlers cho 5 nhóm cấu hình theo từng thời điểm trong Lương & Thuế ---
  const defaultPeriodStartMonth = `${formData.currentYear || 2026}-01`;

  // 1. OT Rate Periods
  const handleOpenAddOtPeriod = () => {
    setConfirmOverlapModalKey(null);
    setPeriodModalError(null);
    setOtPeriodModal({
      isOpen: true,
      id: null,
      name: `Hệ số làm thêm giờ từ ${defaultPeriodStartMonth}`,
      fromMonth: defaultPeriodStartMonth,
      toMonth: '',
      isOngoing: true,
      otWeekdayRatePercent: Math.round((effectiveOtRates.otWeekdayRate ?? 1.5) * 1000) / 10,
      otWeekendRatePercent: Math.round((effectiveOtRates.otWeekendRate ?? 2.0) * 1000) / 10,
      otHolidayRatePercent: Math.round((effectiveOtRates.otHolidayRate ?? 3.0) * 1000) / 10,
      otNightBonusRatePercent: Math.round((effectiveOtRates.otNightBonusRate ?? 0.3) * 1000) / 10,
      note: ''
    });
  };

  const handleOpenEditOtPeriod = (period: OvertimeRatePeriod) => {
    setConfirmOverlapModalKey(null);
    setPeriodModalError(null);
    setOtPeriodModal({
      isOpen: true,
      id: period.id,
      name: period.name || '',
      fromMonth: normalizeToMonthKey(period.fromMonth) || period.fromMonth,
      toMonth: period.toMonth ? (normalizeToMonthKey(period.toMonth) || period.toMonth) : '',
      isOngoing: !period.toMonth,
      otWeekdayRatePercent: Math.round((period.otWeekdayRate ?? 1.5) * 1000) / 10,
      otWeekendRatePercent: Math.round((period.otWeekendRate ?? 2.0) * 1000) / 10,
      otHolidayRatePercent: Math.round((period.otHolidayRate ?? 3.0) * 1000) / 10,
      otNightBonusRatePercent: Math.round((period.otNightBonusRate ?? 0.3) * 1000) / 10,
      note: period.note || ''
    });
  };

  const commitSaveOtPeriod = () => {
    if (!otPeriodModal) return;
    const normFrom = normalizeToMonthKey(otPeriodModal.fromMonth) || otPeriodModal.fromMonth;
    const rawTo = otPeriodModal.isOngoing ? '' : otPeriodModal.toMonth;
    const normTo = rawTo ? (normalizeToMonthKey(rawTo) || rawTo) : '';

    const item: OvertimeRatePeriod = {
      id: otPeriodModal.id || `otp-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      fromMonth: normFrom,
      toMonth: normTo,
      name: otPeriodModal.name.trim() || `Hệ số OT từ ${normFrom}`,
      otWeekdayRate: Number(otPeriodModal.otWeekdayRatePercent) / 100,
      otWeekendRate: Number(otPeriodModal.otWeekendRatePercent) / 100,
      otHolidayRate: Number(otPeriodModal.otHolidayRatePercent) / 100,
      otNightBonusRate: Number(otPeriodModal.otNightBonusRatePercent) / 100,
      note: otPeriodModal.note.trim()
    };

    const existing = formData.otRatePeriods || [];
    const nextList = (otPeriodModal.id
      ? existing.map(p => (p.id === otPeriodModal.id ? item : p))
      : [...existing, item]
    ).sort((a, b) => (b.fromMonth || '').localeCompare(a.fromMonth || ''));

    const updated = syncEffectivePeriodsToSettings({ ...formData, otRatePeriods: nextList });
    setFormData(updated);
    onUpdateSettings(updated);
    setConfirmOverlapModalKey(null);
    setPeriodModalError(null);
    setOtPeriodModal(null);
  };

  const handleSaveOtPeriod = (e: React.FormEvent) => {
    e.preventDefault();
    if (!otPeriodModal) return;
    const normFrom = normalizeToMonthKey(otPeriodModal.fromMonth) || otPeriodModal.fromMonth;
    if (!normFrom) {
      setPeriodModalError('Vui lòng chọn tháng bắt đầu áp dụng');
      return;
    }
    const rawTo = otPeriodModal.isOngoing ? '' : otPeriodModal.toMonth;
    const normTo = rawTo ? (normalizeToMonthKey(rawTo) || rawTo) : '';
    if (normTo && normTo < normFrom) {
      setPeriodModalError('Tháng kết thúc phải lớn hơn hoặc bằng tháng bắt đầu áp dụng');
      return;
    }
    setPeriodModalError(null);

    if (otCandidateOverlaps.hasOverlap && confirmOverlapModalKey !== 'ot') {
      setConfirmOverlapModalKey('ot');
      return;
    }
    commitSaveOtPeriod();
  };

  const handleDeleteOtPeriod = (id: string) => {
    const target = (formData.otRatePeriods || []).find(p => p.id === id);
    setDeleteConfirmModal({
      isOpen: true,
      title: 'Xác Nhận Xóa Giai Đoạn Hệ Số OT',
      message: `Bạn có chắc chắn muốn xóa giai đoạn "${target?.name || target?.fromMonth || 'này'}"?`,
      onConfirm: () => {
        const updated = syncEffectivePeriodsToSettings({
          ...formData,
          otRatePeriods: (formData.otRatePeriods || []).filter(p => p.id !== id)
        });
        setFormData(updated);
        onUpdateSettings(updated);
        setDeleteConfirmModal(prev => ({ ...prev, isOpen: false }));
      }
    });
  };

  // 2. Family Deduction Periods
  const handleOpenAddFamilyDedPeriod = () => {
    setConfirmOverlapModalKey(null);
    setPeriodModalError(null);
    setFamilyDedPeriodModal({
      isOpen: true,
      id: null,
      name: `Giảm trừ gia cảnh từ ${defaultPeriodStartMonth}`,
      fromMonth: defaultPeriodStartMonth,
      toMonth: '',
      isOngoing: true,
      personalDeduction: effectiveFamilyDeductions.personalDeduction ?? 15500000,
      dependentDeduction: effectiveFamilyDeductions.dependentDeduction ?? 6200000,
      monthlyMealFlatRate: effectiveFamilyDeductions.monthlyMealFlatRate ?? 1200000,
      note: ''
    });
  };

  const handleOpenEditFamilyDedPeriod = (period: FamilyDeductionPeriod) => {
    setConfirmOverlapModalKey(null);
    setPeriodModalError(null);
    setFamilyDedPeriodModal({
      isOpen: true,
      id: period.id,
      name: period.name || '',
      fromMonth: normalizeToMonthKey(period.fromMonth) || period.fromMonth,
      toMonth: period.toMonth ? (normalizeToMonthKey(period.toMonth) || period.toMonth) : '',
      isOngoing: !period.toMonth,
      personalDeduction: period.personalDeduction,
      dependentDeduction: period.dependentDeduction,
      monthlyMealFlatRate: period.monthlyMealFlatRate ?? formData.monthlyMealFlatRate ?? 1200000,
      note: period.note || ''
    });
  };

  const commitSaveFamilyDedPeriod = () => {
    if (!familyDedPeriodModal) return;
    const normFrom = normalizeToMonthKey(familyDedPeriodModal.fromMonth) || familyDedPeriodModal.fromMonth;
    const rawTo = familyDedPeriodModal.isOngoing ? '' : familyDedPeriodModal.toMonth;
    const normTo = rawTo ? (normalizeToMonthKey(rawTo) || rawTo) : '';

    const item: FamilyDeductionPeriod = {
      id: familyDedPeriodModal.id || `fdp-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      fromMonth: normFrom,
      toMonth: normTo,
      name: familyDedPeriodModal.name.trim() || `Giảm trừ gia cảnh từ ${normFrom}`,
      personalDeduction: Math.max(0, Number(familyDedPeriodModal.personalDeduction) || 0),
      dependentDeduction: Math.max(0, Number(familyDedPeriodModal.dependentDeduction) || 0),
      monthlyMealFlatRate: Math.max(0, Number(familyDedPeriodModal.monthlyMealFlatRate) || 0),
      note: familyDedPeriodModal.note.trim()
    };

    const existing = formData.familyDeductionPeriods || [];
    const nextList = (familyDedPeriodModal.id
      ? existing.map(p => (p.id === familyDedPeriodModal.id ? item : p))
      : [...existing, item]
    ).sort((a, b) => (b.fromMonth || '').localeCompare(a.fromMonth || ''));

    const updated = syncEffectivePeriodsToSettings({ ...formData, familyDeductionPeriods: nextList });
    setFormData(updated);
    onUpdateSettings(updated);
    setConfirmOverlapModalKey(null);
    setPeriodModalError(null);
    setFamilyDedPeriodModal(null);
  };

  const handleSaveFamilyDedPeriod = (e: React.FormEvent) => {
    e.preventDefault();
    if (!familyDedPeriodModal) return;
    const normFrom = normalizeToMonthKey(familyDedPeriodModal.fromMonth) || familyDedPeriodModal.fromMonth;
    if (!normFrom) {
      setPeriodModalError('Vui lòng chọn tháng bắt đầu áp dụng');
      return;
    }
    const rawTo = familyDedPeriodModal.isOngoing ? '' : familyDedPeriodModal.toMonth;
    const normTo = rawTo ? (normalizeToMonthKey(rawTo) || rawTo) : '';
    if (normTo && normTo < normFrom) {
      setPeriodModalError('Tháng kết thúc phải lớn hơn hoặc bằng tháng bắt đầu áp dụng');
      return;
    }
    setPeriodModalError(null);

    if (familyDedCandidateOverlaps.hasOverlap && confirmOverlapModalKey !== 'family') {
      setConfirmOverlapModalKey('family');
      return;
    }
    commitSaveFamilyDedPeriod();
  };

  const handleDeleteFamilyDedPeriod = (id: string) => {
    const target = (formData.familyDeductionPeriods || []).find(p => p.id === id);
    setDeleteConfirmModal({
      isOpen: true,
      title: 'Xác Nhận Xóa Giai Đoạn Giảm Trừ Gia Cảnh',
      message: `Bạn có chắc chắn muốn xóa giai đoạn "${target?.name || target?.fromMonth || 'này'}"?`,
      onConfirm: () => {
        const updated = syncEffectivePeriodsToSettings({
          ...formData,
          familyDeductionPeriods: (formData.familyDeductionPeriods || []).filter(p => p.id !== id)
        });
        setFormData(updated);
        onUpdateSettings(updated);
        setDeleteConfirmModal(prev => ({ ...prev, isOpen: false }));
      }
    });
  };

  // 3. Tax Bracket Periods (opens EditTaxBracketsModal in period mode)
  const handleOpenAddTaxBracketPeriod = () => {
    const baseBrackets = (effectiveTaxBrackets.brackets && effectiveTaxBrackets.brackets.length > 0)
      ? effectiveTaxBrackets.brackets
      : DEFAULT_TAX_BRACKETS;
    setEditingTaxBracketPeriod({
      id: null,
      fromMonth: defaultPeriodStartMonth,
      toMonth: '',
      isOngoing: true,
      name: `Biểu thuế lũy tiến từ ${defaultPeriodStartMonth}`,
      note: '',
      brackets: JSON.parse(JSON.stringify(baseBrackets))
    });
    setIsTaxBracketsModalOpen(true);
  };

  const handleOpenEditTaxBracketPeriod = (period: TaxBracketPeriod) => {
    setEditingTaxBracketPeriod({
      id: period.id,
      fromMonth: normalizeToMonthKey(period.fromMonth) || period.fromMonth,
      toMonth: period.toMonth ? (normalizeToMonthKey(period.toMonth) || period.toMonth) : '',
      isOngoing: !period.toMonth,
      name: period.name || '',
      note: period.note || '',
      brackets: JSON.parse(JSON.stringify(period.brackets || DEFAULT_TAX_BRACKETS))
    });
    setIsTaxBracketsModalOpen(true);
  };

  const handleSaveTaxBracketPeriod = (payload: Omit<TaxBracketPeriodEditPayload, 'isOngoing'>) => {
    const normFrom = normalizeToMonthKey(payload.fromMonth) || payload.fromMonth;
    const normTo = payload.toMonth ? (normalizeToMonthKey(payload.toMonth) || payload.toMonth) : '';
    const item: TaxBracketPeriod = {
      id: payload.id || `tbp-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      fromMonth: normFrom,
      toMonth: normTo,
      name: payload.name,
      brackets: payload.brackets,
      note: payload.note
    };
    const existing = formData.taxBracketPeriods || [];
    const nextList = (payload.id
      ? existing.map(p => (p.id === payload.id ? item : p))
      : [...existing, item]
    ).sort((a, b) => (b.fromMonth || '').localeCompare(a.fromMonth || ''));

    const updated = syncEffectivePeriodsToSettings({ ...formData, taxBracketPeriods: nextList });
    setFormData(updated);
    onUpdateSettings(updated);
    setEditingTaxBracketPeriod(null);
  };

  const handleDeleteTaxBracketPeriod = (id: string) => {
    const target = (formData.taxBracketPeriods || []).find(p => p.id === id);
    setDeleteConfirmModal({
      isOpen: true,
      title: 'Xác Nhận Xóa Giai Đoạn Biểu Thuế',
      message: `Bạn có chắc chắn muốn xóa giai đoạn biểu thuế "${target?.name || target?.fromMonth || 'này'}"?`,
      onConfirm: () => {
        const updated = syncEffectivePeriodsToSettings({
          ...formData,
          taxBracketPeriods: (formData.taxBracketPeriods || []).filter(p => p.id !== id)
        });
        setFormData(updated);
        onUpdateSettings(updated);
        setDeleteConfirmModal(prev => ({ ...prev, isOpen: false }));
      }
    });
  };

  // 4. Tax Withholding Periods
  const handleOpenAddTaxWithholdingPeriod = () => {
    setConfirmOverlapModalKey(null);
    setPeriodModalError(null);
    setTaxWithholdingPeriodModal({
      isOpen: true,
      id: null,
      name: `Khấu trừ thuế tại nguồn từ ${defaultPeriodStartMonth}`,
      fromMonth: defaultPeriodStartMonth,
      toMonth: '',
      isOngoing: true,
      taxWithholdingRateResident: effectiveTaxWithholding.taxWithholdingRateResident ?? 10,
      taxWithholdingThreshold: effectiveTaxWithholding.taxWithholdingThreshold ?? 5000000,
      taxWithholdingRateNonResident: effectiveTaxWithholding.taxWithholdingRateNonResident ?? 20,
      note: ''
    });
  };

  const handleOpenEditTaxWithholdingPeriod = (period: TaxWithholdingPeriod) => {
    setConfirmOverlapModalKey(null);
    setPeriodModalError(null);
    setTaxWithholdingPeriodModal({
      isOpen: true,
      id: period.id,
      name: period.name || '',
      fromMonth: normalizeToMonthKey(period.fromMonth) || period.fromMonth,
      toMonth: period.toMonth ? (normalizeToMonthKey(period.toMonth) || period.toMonth) : '',
      isOngoing: !period.toMonth,
      taxWithholdingRateResident: period.taxWithholdingRateResident,
      taxWithholdingThreshold: period.taxWithholdingThreshold,
      taxWithholdingRateNonResident: period.taxWithholdingRateNonResident,
      note: period.note || ''
    });
  };

  const commitSaveTaxWithholdingPeriod = () => {
    if (!taxWithholdingPeriodModal) return;
    const normFrom = normalizeToMonthKey(taxWithholdingPeriodModal.fromMonth) || taxWithholdingPeriodModal.fromMonth;
    const rawTo = taxWithholdingPeriodModal.isOngoing ? '' : taxWithholdingPeriodModal.toMonth;
    const normTo = rawTo ? (normalizeToMonthKey(rawTo) || rawTo) : '';

    const item: TaxWithholdingPeriod = {
      id: taxWithholdingPeriodModal.id || `twp-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      fromMonth: normFrom,
      toMonth: normTo,
      name: taxWithholdingPeriodModal.name.trim() || `Khấu trừ tại nguồn từ ${normFrom}`,
      taxWithholdingRateResident: Math.max(0, Number(taxWithholdingPeriodModal.taxWithholdingRateResident) || 0),
      taxWithholdingThreshold: Math.max(0, Number(taxWithholdingPeriodModal.taxWithholdingThreshold) || 0),
      taxWithholdingRateNonResident: Math.max(0, Number(taxWithholdingPeriodModal.taxWithholdingRateNonResident) || 0),
      note: taxWithholdingPeriodModal.note.trim()
    };

    const existing = formData.taxWithholdingPeriods || [];
    const nextList = (taxWithholdingPeriodModal.id
      ? existing.map(p => (p.id === taxWithholdingPeriodModal.id ? item : p))
      : [...existing, item]
    ).sort((a, b) => (b.fromMonth || '').localeCompare(a.fromMonth || ''));

    const updated = syncEffectivePeriodsToSettings({ ...formData, taxWithholdingPeriods: nextList });
    setFormData(updated);
    onUpdateSettings(updated);
    setConfirmOverlapModalKey(null);
    setPeriodModalError(null);
    setTaxWithholdingPeriodModal(null);
  };

  const handleSaveTaxWithholdingPeriod = (e: React.FormEvent) => {
    e.preventDefault();
    if (!taxWithholdingPeriodModal) return;
    const normFrom = normalizeToMonthKey(taxWithholdingPeriodModal.fromMonth) || taxWithholdingPeriodModal.fromMonth;
    if (!normFrom) {
      setPeriodModalError('Vui lòng chọn tháng bắt đầu áp dụng');
      return;
    }
    const rawTo = taxWithholdingPeriodModal.isOngoing ? '' : taxWithholdingPeriodModal.toMonth;
    const normTo = rawTo ? (normalizeToMonthKey(rawTo) || rawTo) : '';
    if (normTo && normTo < normFrom) {
      setPeriodModalError('Tháng kết thúc phải lớn hơn hoặc bằng tháng bắt đầu áp dụng');
      return;
    }
    setPeriodModalError(null);

    if (taxWithholdingCandidateOverlaps.hasOverlap && confirmOverlapModalKey !== 'withholding') {
      setConfirmOverlapModalKey('withholding');
      return;
    }
    commitSaveTaxWithholdingPeriod();
  };

  const handleDeleteTaxWithholdingPeriod = (id: string) => {
    const target = (formData.taxWithholdingPeriods || []).find(p => p.id === id);
    setDeleteConfirmModal({
      isOpen: true,
      title: 'Xác Nhận Xóa Giai Đoạn Khấu Trừ Tại Nguồn',
      message: `Bạn có chắc chắn muốn xóa giai đoạn "${target?.name || target?.fromMonth || 'này'}"?`,
      onConfirm: () => {
        const updated = syncEffectivePeriodsToSettings({
          ...formData,
          taxWithholdingPeriods: (formData.taxWithholdingPeriods || []).filter(p => p.id !== id)
        });
        setFormData(updated);
        onUpdateSettings(updated);
        setDeleteConfirmModal(prev => ({ ...prev, isOpen: false }));
      }
    });
  };

  // 5. Tax Exemption Periods (opens EditTaxExemptionModal in period mode)
  const handleOpenAddTaxExemptionPeriod = () => {
    const baseRules = effectiveTaxExemption.rules || DEFAULT_TAX_EXEMPTION_RULES;
    setEditingTaxExemptionPeriod({
      id: null,
      fromMonth: defaultPeriodStartMonth,
      toMonth: '',
      isOngoing: true,
      name: `Quy tắc miễn thuế TNCN từ ${defaultPeriodStartMonth}`,
      note: '',
      rules: JSON.parse(JSON.stringify(baseRules))
    });
    setIsTaxExemptionModalOpen(true);
  };

  const handleOpenEditTaxExemptionPeriod = (period: TaxExemptionPeriod) => {
    setEditingTaxExemptionPeriod({
      id: period.id,
      fromMonth: normalizeToMonthKey(period.fromMonth) || period.fromMonth,
      toMonth: period.toMonth ? (normalizeToMonthKey(period.toMonth) || period.toMonth) : '',
      isOngoing: !period.toMonth,
      name: period.name || '',
      note: period.note || '',
      rules: JSON.parse(JSON.stringify(period.rules || DEFAULT_TAX_EXEMPTION_RULES))
    });
    setIsTaxExemptionModalOpen(true);
  };

  const handleSaveTaxExemptionPeriod = (payload: Omit<TaxExemptionPeriodEditPayload, 'isOngoing'>) => {
    const normFrom = normalizeToMonthKey(payload.fromMonth) || payload.fromMonth;
    const normTo = payload.toMonth ? (normalizeToMonthKey(payload.toMonth) || payload.toMonth) : '';
    const item: TaxExemptionPeriod = {
      id: payload.id || `tep-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      fromMonth: normFrom,
      toMonth: normTo,
      name: payload.name,
      rules: payload.rules,
      note: payload.note
    };
    const existing = formData.taxExemptionPeriods || [];
    const nextList = (payload.id
      ? existing.map(p => (p.id === payload.id ? item : p))
      : [...existing, item]
    ).sort((a, b) => (b.fromMonth || '').localeCompare(a.fromMonth || ''));

    const updated = syncEffectivePeriodsToSettings({ ...formData, taxExemptionPeriods: nextList });
    setFormData(updated);
    onUpdateSettings(updated);
    setEditingTaxExemptionPeriod(null);
  };

  const handleDeleteTaxExemptionPeriod = (id: string) => {
    const target = (formData.taxExemptionPeriods || []).find(p => p.id === id);
    setDeleteConfirmModal({
      isOpen: true,
      title: 'Xác Nhận Xóa Giai Đoạn Miễn Thuế TNCN',
      message: `Bạn có chắc chắn muốn xóa giai đoạn miễn thuế "${target?.name || target?.fromMonth || 'này'}"?`,
      onConfirm: () => {
        const updated = syncEffectivePeriodsToSettings({
          ...formData,
          taxExemptionPeriods: (formData.taxExemptionPeriods || []).filter(p => p.id !== id)
        });
        setFormData(updated);
        onUpdateSettings(updated);
        setDeleteConfirmModal(prev => ({ ...prev, isOpen: false }));
      }
    });
  };

  // Editing states for departments, positions, holidays
  const [editingDepId, setEditingDepId] = useState<string | null>(null);
  const [editDepData, setEditDepData] = useState<Department | null>(null);

  const [editingPosId, setEditingPosId] = useState<string | null>(null);
  const [editPosData, setEditPosData] = useState<Position | null>(null);

  const [editingHolId, setEditingHolId] = useState<string | null>(null);
  const [editHolData, setEditHolData] = useState<Holiday | null>(null);

  // Department edit handlers
  const handleStartEditDepartment = (dep: Department) => {
    setEditingDepId(dep.id);
    setEditDepData({ ...dep, parentId: dep.parentId || '' });
  };

  const handleSaveEditDepartment = () => {
    if (!editDepData) return;
    if (!editDepData.code.trim() || !editDepData.name.trim()) {
      alert('Vui lòng nhập Mã và Tên phòng ban');
      return;
    }
    const invalidParentIds = getInvalidParentIdsForDepartment(formData.departments, editDepData.id);
    const requestedParentId = editDepData.parentId ? String(editDepData.parentId).trim() : '';
    const safeParentId =
      requestedParentId && !invalidParentIds.has(requestedParentId) ? requestedParentId : undefined;

    const updatedDep: Department = {
      ...editDepData,
      code: editDepData.code.toUpperCase().trim(),
      name: editDepData.name.trim(),
      parentId: safeParentId,
      managerName: editDepData.managerName?.trim() || '',
      description: editDepData.description?.trim() || ''
    };
    const nextDeps = normalizeDepartmentLevels(
      formData.departments.map(d => (d.id === updatedDep.id ? updatedDep : d))
    );
    const updated = { ...formData, departments: nextDeps };
    setFormData(updated);
    onUpdateSettings(updated);
    setEditingDepId(null);
    setEditDepData(null);
  };

  const handleCancelEditDepartment = () => {
    setEditingDepId(null);
    setEditDepData(null);
  };

  // Position edit handlers
  const handleStartEditPosition = (pos: Position) => {
    setEditingPosId(pos.id);
    setEditPosData({ ...pos });
  };

  const handleSaveEditPosition = () => {
    if (!editPosData) return;
    if (!editPosData.code.trim() || !editPosData.name.trim()) {
      alert('Vui lòng nhập Mã và Tên chức vụ');
      return;
    }
    const updatedPos: Position = {
      ...editPosData,
      code: editPosData.code.toUpperCase().trim(),
      name: editPosData.name.trim(),
      responsibilityAllowance: Number(editPosData.responsibilityAllowance) || 0
    };
    setFormData(prev => ({
      ...prev,
      positions: prev.positions.map(p => p.id === updatedPos.id ? updatedPos : p)
    }));
    setEditingPosId(null);
    setEditPosData(null);
  };

  const handleCancelEditPosition = () => {
    setEditingPosId(null);
    setEditPosData(null);
  };

  // Holiday edit handlers
  const handleStartEditHoliday = (hol: Holiday) => {
    setEditingHolId(hol.id);
    setEditHolData({ ...hol });
  };

  const handleSaveEditHoliday = () => {
    if (!editHolData) return;
    if (!editHolData.name.trim() || !editHolData.date.trim()) {
      setHolidayNotice({ type: 'error', message: 'Vui lòng nhập Ngày và Tên ngày nghỉ lễ.' });
      return;
    }
    const updatedHol: Holiday = {
      ...editHolData,
      name: editHolData.name.trim(),
      date: editHolData.date.trim()
    };
    const updated = recalculateStandardConfigsForHolidays(
      formData,
      formData.holidays.map(h => (h.id === updatedHol.id ? updatedHol : h))
    );
    setFormData(updated);
    onUpdateSettings(updated);
    setEditingHolId(null);
    setEditHolData(null);
  };

  const handleCancelEditHoliday = () => {
    setEditingHolId(null);
    setEditHolData(null);
  };

  return (
    <div className="space-y-6">
      {/* Top Header */}
      <div className="flex flex-col lg:flex-row items-start lg:items-center justify-between gap-4 bg-white p-5 rounded-2xl border border-slate-200 shadow-xs">
        <div>
          <div className="flex flex-wrap items-center gap-2.5">
            <h2 className="text-xl font-black text-slate-900 tracking-tight">Cài Đặt Hệ Thống & Quy Định Tính Lương</h2>
            {isConnectedToSheet && (
              <span className={`inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-bold ${
                legalMismatch.isMismatch 
                  ? 'bg-red-100 text-red-700 border border-red-300 animate-pulse'
                  : 'bg-emerald-100 text-emerald-800 border border-emerald-300'
              }`}>
                {legalMismatch.isMismatch ? (
                  <>
                    <AlertOctagon className="w-3.5 h-3.5 text-red-600" />
                    <span>Sheets: Lệch thông tin đơn vị</span>
                  </>
                ) : (
                  <>
                    <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600" />
                    <span>Sheets: Đã đồng bộ pháp nhân</span>
                  </>
                )}
              </span>
            )}
          </div>
          <p className="text-xs text-slate-500 mt-1">
            Quản lý thông tin doanh nghiệp, đại diện ký biểu, phòng ban, chức vụ, ngày nghỉ lễ và chính sách tiền lương
          </p>
        </div>

        {canEditSettings && (
          <div className="flex flex-wrap items-center gap-3">
            {/* Chức năng cho phép tự động lưu toàn bộ cấu hình khi có thay đổi */}
            <div className="flex items-center gap-3 px-3.5 py-2 bg-slate-50 border border-slate-200 rounded-xl shadow-2xs">
              <div className="flex flex-col">
                <span className="text-xs font-bold text-slate-800 flex items-center gap-1.5">
                  <Sparkles className="w-3.5 h-3.5 text-amber-500" />
                  <span>Tự động lưu khi thay đổi</span>
                </span>
                <span className="text-[10px] text-slate-500">
                  {autoSaveBlockedDueToMismatch ? (
                    <span className="text-red-600 font-bold flex items-center gap-1">
                      <AlertTriangle className="w-3 h-3 text-red-500" />
                      Tạm dừng (Lệch Tên/MST)
                    </span>
                  ) : autoSaveEnabled ? (
                    lastAutoSaveTime ? (
                      <span className="text-emerald-600 font-semibold flex items-center gap-1">
                        <Check className="w-3 h-3 text-emerald-600" />
                        Đã lưu lúc {lastAutoSaveTime}
                      </span>
                    ) : (
                      <span className="text-emerald-700 font-medium">Đang bật tự động lưu</span>
                    )
                  ) : (
                    'Chế độ lưu thủ công'
                  )}
                </span>
              </div>
              <button
                type="button"
                role="switch"
                aria-checked={autoSaveEnabled}
                onClick={() => handleToggleAutoSave(!autoSaveEnabled)}
                className={`relative inline-flex h-6 w-11 shrink-0 cursor-pointer rounded-full border-2 border-transparent transition-colors duration-200 ease-in-out focus:outline-none focus:ring-2 focus:ring-emerald-500 ${
                  autoSaveEnabled ? 'bg-emerald-600' : 'bg-slate-300'
                }`}
                title={autoSaveEnabled ? 'Nhấn để tắt tự động lưu' : 'Nhấn để bật tự động lưu toàn bộ cấu hình'}
              >
                <span
                  className={`pointer-events-none inline-block h-5 w-5 transform rounded-full bg-white shadow-sm ring-0 transition duration-200 ease-in-out ${
                    autoSaveEnabled ? 'translate-x-5' : 'translate-x-0'
                  }`}
                />
              </button>
            </div>

            {/* Nút Lưu Toàn Bộ Cấu Hình thủ công */}
            <button
              type="button"
              onClick={handleSave}
              className={`flex items-center gap-2 px-5 py-2.5 rounded-xl text-sm font-semibold shadow-xs transition-all cursor-pointer ${
                legalMismatch.isMismatch && isConnectedToSheet
                  ? 'bg-red-600 hover:bg-red-700 text-white ring-2 ring-red-300'
                  : 'bg-emerald-600 hover:bg-emerald-700 text-white'
              }`}
            >
              <Save className="w-4 h-4" />
              <span>{legalMismatch.isMismatch && isConnectedToSheet ? 'Lưu Cấu Hình (Cảnh Báo Lệch)' : 'Lưu Toàn Bộ Cấu Hình'}</span>
            </button>
          </div>
        )}
      </div>

      {saveSuccess && (
        <div className="p-4 bg-emerald-50 border border-emerald-200 text-emerald-800 rounded-xl text-xs font-semibold flex items-center gap-2 animate-in fade-in duration-200">
          <CheckCircle2 className="w-4 h-4 text-emerald-600" />
          <span>Cấu hình hệ thống và chính sách tiền lương đã được lưu trữ thành công!</span>
        </div>
      )}

      {/* CẢNH BÁO ĐỎ: DỮ LIỆU CẤU HÌNH SAI THÔNG TIN ĐƠN VỊ / MÃ SỐ THUẾ SO VỚI GOOGLE SHEETS */}
      {isConnectedToSheet && legalMismatch.isMismatch && (
        <div className="p-4 bg-red-50 border-2 border-red-500 rounded-2xl flex flex-col md:flex-row items-start md:items-center justify-between gap-4 text-xs text-red-900 shadow-sm animate-in fade-in">
          <div className="flex items-start gap-3">
            <div className="p-2.5 bg-red-600 text-white rounded-xl shrink-0 mt-0.5 shadow-xs">
              <AlertOctagon className="w-6 h-6 animate-pulse" />
            </div>
            <div className="space-y-1.5">
              <div className="font-black text-sm text-red-900 uppercase tracking-tight flex items-center gap-2">
                <span>CẢNH BÁO ĐỎ: DỮ LIỆU CẤU HÌNH SAI THÔNG TIN ĐƠN VỊ / MÃ SỐ THUẾ SO VỚI GOOGLE SHEETS!</span>
              </div>
              <p className="text-red-800 leading-relaxed">
                Thông tin pháp nhân đang cấu hình trên phần mềm không trùng khớp với bảng tính Google Sheets đang kết nối: <strong>{sheetLegalInfo?.title || 'Bảng tính Google Sheets'}</strong>.
                Hệ thống yêu cầu kiểm tra và cảnh báo trước khi lưu hoặc cập nhật cấu hình.
              </p>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2 bg-white/95 p-2.5 rounded-xl border border-red-200 mt-1 font-mono text-[11px]">
                <div className="space-y-0.5">
                  <div className="text-[10px] font-sans font-bold text-slate-500 uppercase tracking-wider">Cấu hình phần mềm hiện tại:</div>
                  <div className={`font-bold ${legalMismatch.nameMismatch ? 'text-red-700' : 'text-slate-800'}`}>
                    {formData.companyName || '(Chưa có tên đơn vị)'}
                  </div>
                  <div className={`${legalMismatch.taxMismatch ? 'text-red-700 font-bold' : 'text-slate-600'}`}>
                    MST: {formData.taxCode || '(Chưa có MST)'}
                  </div>
                </div>
                <div className="space-y-0.5 border-t sm:border-t-0 sm:border-l border-red-100 sm:pl-3 pt-1.5 sm:pt-0">
                  <div className="text-[10px] font-sans font-bold text-red-600 uppercase tracking-wider">Trên Google Sheets đang kết nối:</div>
                  <div className="font-bold text-red-900">
                    {sheetLegalInfo?.companyName || '(Không tìm thấy tên đơn vị)'}
                  </div>
                  <div className="text-red-800 font-bold">
                    MST: {sheetLegalInfo?.taxCode || '(Không tìm thấy MST)'}
                  </div>
                </div>
              </div>
            </div>
          </div>

          <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-2 shrink-0 self-stretch md:self-center">
            {sheetLegalInfo && (
              <button
                type="button"
                onClick={handleSyncLegalInfoFromSheet}
                className="px-3.5 py-2 bg-white border border-red-300 hover:bg-red-100 text-red-800 font-bold rounded-xl shadow-2xs transition-colors flex items-center justify-center gap-1.5 cursor-pointer text-xs"
                title="Lấy Tên đơn vị và MST từ Google Sheets cập nhật vào cấu hình rồi lưu"
              >
                <RotateCcw className="w-3.5 h-3.5 text-red-600" />
                <span>Sửa nhanh theo Sheets</span>
              </button>
            )}
            <button
              type="button"
              onClick={() => setShowLegalMismatchSaveModal(true)}
              className="px-4 py-2 bg-red-600 hover:bg-red-700 text-white font-bold rounded-xl shadow-xs transition-colors flex items-center justify-center gap-1.5 cursor-pointer text-xs"
            >
              <span>Xem & Lưu Cấu Hình</span>
            </button>
          </div>
        </div>
      )}

      {/* Tabs Menu */}
      <div className="flex border-b border-slate-200 bg-white px-4 rounded-t-2xl overflow-x-auto text-xs font-semibold">
        <button
          onClick={() => setActiveTab('general')}
          className={`py-3.5 px-4 border-b-2 transition-colors whitespace-nowrap cursor-pointer ${
            activeTab === 'general' ? 'border-emerald-600 text-emerald-700 font-bold' : 'border-transparent text-slate-500 hover:text-slate-800'
          }`}
        >
          1. Thông Tin Chung & Người Ký
        </button>
        <button
          onClick={() => setActiveTab('payroll_rules')}
          className={`py-3.5 px-4 border-b-2 transition-colors whitespace-nowrap cursor-pointer flex items-center gap-1.5 ${
            activeTab === 'payroll_rules' ? 'border-emerald-600 text-emerald-700 font-bold' : 'border-transparent text-slate-500 hover:text-slate-800'
          }`}
        >
          <span>2. Cơ Sở Tính Lương & Thuế</span>
          {payrollOverlapSections.length > 0 && (
            <span
              className="px-1.5 py-0.5 bg-amber-100 text-amber-800 border border-amber-300 rounded-full text-[9px] font-bold flex items-center gap-0.5"
              title={`Có trùng thời gian tại: ${payrollOverlapSections.join(', ')}`}
            >
              <AlertTriangle className="w-2.5 h-2.5" />
              <span>Trùng</span>
            </span>
          )}
        </button>
        <button
          onClick={() => setActiveTab('insurance_rules')}
          className={`py-3.5 px-4 border-b-2 transition-colors whitespace-nowrap cursor-pointer flex items-center gap-1.5 ${
            activeTab === 'insurance_rules' ? 'border-emerald-600 text-emerald-700 font-bold' : 'border-transparent text-slate-500 hover:text-slate-800'
          }`}
        >
          <span>3. Cơ Sở Tính BHXH</span>
          {insuranceRateOverlaps.hasOverlap && (
            <span
              className="px-1.5 py-0.5 bg-amber-100 text-amber-800 border border-amber-300 rounded-full text-[9px] font-bold flex items-center gap-0.5"
              title={insuranceRateOverlaps.summaryMessage}
            >
              <AlertTriangle className="w-2.5 h-2.5" />
              <span>Trùng</span>
            </span>
          )}
        </button>
        <button
          onClick={() => setActiveTab('departments')}
          className={`py-3.5 px-4 border-b-2 transition-colors whitespace-nowrap cursor-pointer ${
            activeTab === 'departments' ? 'border-emerald-600 text-emerald-700 font-bold' : 'border-transparent text-slate-500 hover:text-slate-800'
          }`}
        >
          4. Danh Mục Phòng Ban ({formData.departments.length})
        </button>
        <button
          onClick={() => setActiveTab('positions')}
          className={`py-3.5 px-4 border-b-2 transition-colors whitespace-nowrap cursor-pointer ${
            activeTab === 'positions' ? 'border-emerald-600 text-emerald-700 font-bold' : 'border-transparent text-slate-500 hover:text-slate-800'
          }`}
        >
          5. Danh Mục Chức Vụ ({formData.positions.length})
        </button>
        <button
          onClick={() => setActiveTab('holidays')}
          className={`py-3.5 px-4 border-b-2 transition-colors whitespace-nowrap cursor-pointer ${
            activeTab === 'holidays' ? 'border-emerald-600 text-emerald-700 font-bold' : 'border-transparent text-slate-500 hover:text-slate-800'
          }`}
        >
          6. Ngày Nghỉ Lễ Tết Trong Năm ({formData.holidays.length})
        </button>
      </div>

      {/* Tab 1: General Info */}
      {activeTab === 'general' && (
        <div className="bg-white p-6 rounded-b-2xl border border-t-0 border-slate-200 shadow-xs space-y-6">
          <div>
            <h3 className="text-sm font-bold uppercase text-slate-800 tracking-wider mb-4 flex items-center gap-2">
              <Building className="w-4 h-4 text-emerald-600" />
              <span>Thông Tin Pháp Nhân Đơn Vị</span>
            </h3>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 text-xs">
              <div className="md:col-span-2">
                <label className="block font-semibold text-slate-700 mb-1">Tên Đơn Vị / Doanh Nghiệp *</label>
                <input
                  type="text"
                  disabled={!canEditSettings}
                  value={formData.companyName}
                  onChange={e => setFormData({ ...formData, companyName: e.target.value })}
                  className={`w-full px-3 py-2 border rounded-lg font-bold focus:ring-2 focus:outline-none ${
                    isConnectedToSheet && legalMismatch.nameMismatch
                      ? 'border-red-400 bg-red-50/40 text-red-950 focus:ring-red-400'
                      : 'border-slate-300 text-slate-900 focus:ring-emerald-500'
                  }`}
                />
                {isConnectedToSheet && legalMismatch.nameMismatch && (
                  <div className="mt-1 flex items-center gap-1 text-[11px] font-semibold text-red-600">
                    <AlertTriangle className="w-3.5 h-3.5 text-red-500 shrink-0" />
                    <span>Khác trên Google Sheets: <strong>{sheetLegalInfo?.companyName || '(Trống)'}</strong></span>
                  </div>
                )}
              </div>
              <div>
                <label className="block font-semibold text-slate-700 mb-1">Mã Số Thuế (MST) *</label>
                <input
                  type="text"
                  disabled={!canEditSettings}
                  value={formData.taxCode}
                  onChange={e => setFormData({ ...formData, taxCode: e.target.value })}
                  className={`w-full px-3 py-2 border rounded-lg font-mono font-bold focus:ring-2 focus:outline-none ${
                    isConnectedToSheet && legalMismatch.taxMismatch
                      ? 'border-red-400 bg-red-50/40 text-red-950 focus:ring-red-400'
                      : 'border-slate-300 text-slate-900 focus:ring-emerald-500'
                  }`}
                />
                {isConnectedToSheet && legalMismatch.taxMismatch && (
                  <div className="mt-1 flex items-center gap-1 text-[11px] font-semibold text-red-600">
                    <AlertTriangle className="w-3.5 h-3.5 text-red-500 shrink-0" />
                    <span>Khác trên Google Sheets: <strong>{sheetLegalInfo?.taxCode || '(Trống)'}</strong></span>
                  </div>
                )}
              </div>
              <div className="md:col-span-2">
                <label className="block font-semibold text-slate-700 mb-1">Địa Chỉ Trụ Sở</label>
                <input
                  type="text"
                  disabled={!canEditSettings}
                  value={formData.address}
                  onChange={e => setFormData({ ...formData, address: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                />
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Số Điện Thoại Liên Hệ</label>
                <input
                  type="text"
                  disabled={!canEditSettings}
                  value={formData.phoneNumber}
                  onChange={e => setFormData({ ...formData, phoneNumber: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                />
              </div>
            </div>
          </div>

          <div className="pt-4 border-t border-slate-200">
            <h3 className="text-sm font-bold uppercase text-slate-800 tracking-wider mb-4 flex items-center gap-2">
              <UserCheck className="w-4 h-4 text-emerald-600" />
              <span>Cán Bộ Ký Duyệt Bảng Lương (Hiển Thị Trên Phiếu Lương & Báo Cáo)</span>
            </h3>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 text-xs">
              <div>
                <label className="block font-semibold text-slate-700 mb-1">Tên Giám Đốc (Người ký duyệt) *</label>
                <input
                  type="text"
                  disabled={!canEditSettings}
                  value={formData.directorName}
                  onChange={e => setFormData({ ...formData, directorName: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg font-semibold text-slate-900 focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                />
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Tên Kế Toán Trưởng (Kiểm soát) *</label>
                <input
                  type="text"
                  disabled={!canEditSettings}
                  value={formData.chiefAccountantName}
                  onChange={e => setFormData({ ...formData, chiefAccountantName: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg font-semibold text-slate-900 focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                />
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Tên Người Lập Biểu (Chuyên viên tính lương) *</label>
                <input
                  type="text"
                  disabled={!canEditSettings}
                  value={formData.reportPreparerName}
                  onChange={e => setFormData({ ...formData, reportPreparerName: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg font-semibold text-slate-900 focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                />
              </div>
            </div>
          </div>

          <div className="pt-4 border-t border-slate-200">
            <h3 className="text-sm font-bold uppercase text-slate-800 tracking-wider mb-4 flex items-center gap-2">
              <Calendar className="w-4 h-4 text-emerald-600" />
              <span>Kỳ Làm Việc & Năm Tài Chính Mặc Định Của Hệ Thống</span>
            </h3>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 text-xs">
              <div>
                <label className="block font-semibold text-slate-700 mb-1">Năm Làm Việc Mặc Định *</label>
                <select
                  disabled={!canEditSettings}
                  value={formData.currentYear}
                  onChange={e => {
                    if (e.target.value === 'custom') {
                      const input = window.prompt('Nhập năm làm việc mặc định:', String(formData.currentYear));
                      const yr = parseInt(input || '', 10);
                      if (yr >= 1990 && yr <= 2100) {
                        setFormData(prev => syncEffectivePeriodsToSettings({ ...prev, currentYear: yr }));
                        setStandardConfigYear(yr);
                      }
                      return;
                    }
                    const yr = Number(e.target.value);
                    setFormData(prev => syncEffectivePeriodsToSettings({ ...prev, currentYear: yr }));
                    setStandardConfigYear(yr);
                  }}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg font-bold text-slate-900 focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                >
                  {getAvailableYears(formData.currentYear).map(y => (
                    <option key={y} value={y}>Năm {y}</option>
                  ))}
                  <option value="custom">+ Năm khác...</option>
                </select>
                <span className="text-[11px] text-slate-400 mt-0.5 block">Dùng làm năm tài khóa mặc định trên toàn hệ thống</span>
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Tháng Làm Việc Mặc Định *</label>
                <select
                  disabled={!canEditSettings}
                  value={formData.currentMonth}
                  onChange={e => setFormData(prev => syncEffectivePeriodsToSettings({ ...prev, currentMonth: Number(e.target.value) }))}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg font-bold text-slate-900 focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                >
                  {Array.from({ length: 12 }, (_, i) => i + 1).map(m => (
                    <option key={m} value={m}>Tháng {m}</option>
                  ))}
                </select>
                <span className="text-[11px] text-slate-400 mt-0.5 block">Kỳ tính lương và chấm công mặc định khi khởi động</span>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Tab 2: Payroll Rules */}
      {activeTab === 'payroll_rules' && (
        <div className="bg-white p-6 rounded-b-2xl border border-t-0 border-slate-200 shadow-xs space-y-6">
          {payrollOverlapSections.length > 0 && (
            <PeriodOverlapAlert
              title="Phát hiện trùng thời gian trong cài đặt Cơ sở tính lương & thuế"
              message={`Có giai đoạn áp dụng bị trùng thời gian tại ${payrollOverlapSections.length} mục cấu hình. Vui lòng kiểm tra các dòng được đánh dấu bên dưới để tránh áp dụng nhầm giai đoạn:`}
              details={payrollOverlapSections}
            />
          )}
          {/* Working basis */}
          <div>
            <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-2 mb-4">
              <h3 className="text-sm font-bold uppercase text-slate-800 tracking-wider flex items-center gap-2">
                <Clock className="w-4 h-4 text-emerald-600" />
                <span>Cơ Sở Tính Lương & Quy Định Thời Gian Làm Việc Chuẩn</span>
              </h3>
              <span className="text-[11px] bg-emerald-50 text-emerald-700 px-2.5 py-1 rounded-full font-semibold border border-emerald-200">
                Tháng hiện tại: Tháng {formData.currentMonth}/{formData.currentYear}
              </span>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-4 gap-4 text-xs">
              <div>
                <label className="block font-semibold text-slate-700 mb-1">Chính Sách Ngày Nghỉ Cố Định Mặc Định *</label>
                <select
                  disabled={!canEditSettings}
                  value={formData.fixedDaysOffPolicy || 'sundays_and_half_saturdays'}
                  onChange={e => {
                    const policy = e.target.value as FixedDaysOffPolicy;
                    const oldPolicy = formData.fixedDaysOffPolicy || 'sundays_and_half_saturdays';
                    const newPolicies: Record<string, FixedDaysOffPolicy> = { ...(formData.monthlyPolicyConfigs || {}) };
                    const newConfigs: Record<string, number> = { ...(formData.monthlyStandardConfigs || {}) };
                    const yearsToSync = Array.from(new Set([standardConfigYear, formData.currentYear]));

                    yearsToSync.forEach(yr => {
                      for (let m = 1; m <= 12; m++) {
                        const mKey = `${yr}-${String(m).padStart(2, '0')}`;
                        const existingPol = newPolicies[mKey];
                        if (!existingPol || existingPol === oldPolicy) {
                          delete newPolicies[mKey];
                          if (policy !== 'custom') {
                            newConfigs[mKey] = calculateStandardDaysFromPolicy(yr, m, policy, formData.holidays);
                          }
                        }
                      }
                    });

                    const curKey = `${formData.currentYear}-${String(formData.currentMonth).padStart(2, '0')}`;
                    const curCalculated = calculateStandardDaysFromPolicy(formData.currentYear, formData.currentMonth, policy, formData.holidays);
                    const updated: SystemSettings = {
                      ...formData,
                      fixedDaysOffPolicy: policy,
                      monthlyPolicyConfigs: newPolicies,
                      monthlyStandardConfigs: newConfigs,
                      standardWorkDays: policy === 'custom' ? (newConfigs[curKey] || formData.standardWorkDays) : (newConfigs[curKey] ?? curCalculated)
                    };
                    setFormData(updated);
                    onUpdateSettings(updated);
                  }}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 focus:outline-none font-semibold text-slate-800"
                >
                  <option value="sundays_and_half_saturdays">Nghỉ tất cả CN + 2 Thứ 7 (~24 công)</option>
                  <option value="all_sundays">CN: Nghỉ tất cả ngày Chủ nhật (~26 công)</option>
                  <option value="half_sundays">1/2 CN: Nghỉ 2 Chủ nhật trong tháng (~28 công)</option>
                  <option value="all_weekends">T7 + CN: Nghỉ cả Thứ 7 và Chủ nhật (~20-22 công)</option>
                  <option value="custom">Tự thiết lập số ngày công chuẩn</option>
                </select>
                <span className="text-[11px] text-slate-400 mt-0.5 block">Áp dụng mặc định cho các tháng</span>
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Số Ngày Công Chuẩn Tháng Này *</label>
                <input
                  type="number"
                  min={0}
                  max={31}
                  disabled={!canEditSettings}
                  value={formData.standardWorkDays}
                  onChange={e => {
                    const days = Number(e.target.value);
                    const curKey = `${formData.currentYear}-${String(formData.currentMonth).padStart(2, '0')}`;
                    setFormData(prev => ({
                      ...prev,
                      standardWorkDays: days,
                      monthlyStandardConfigs: {
                        ...(prev.monthlyStandardConfigs || {}),
                        [curKey]: days
                      }
                    }));
                  }}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg font-bold text-slate-900 focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                />
                <span className="text-[11px] text-slate-400 mt-0.5 block">Ngày công chuẩn của T{formData.currentMonth}/{formData.currentYear}</span>
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Giờ Làm Tiêu Chuẩn / Ngày</label>
                <input
                  type="number"
                  min={4}
                  max={12}
                  disabled={!canEditSettings}
                  value={formData.standardWorkHoursPerDay}
                  onChange={e => setFormData({ ...formData, standardWorkHoursPerDay: Number(e.target.value) })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg font-bold text-slate-900 focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                />
                <span className="text-[11px] text-slate-400 mt-0.5 block">Quy định luật: 8 giờ/ngày</span>
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Cơ Sở Tính Lương Mặc Định</label>
                <select
                  disabled={!canEditSettings}
                  value={formData.defaultSalaryBasis}
                  onChange={e => setFormData({ ...formData, defaultSalaryBasis: e.target.value as SalaryCalculationBasis })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 focus:outline-none font-medium"
                >
                  <option value="monthly">Lương tháng cố định</option>
                  <option value="daily">Theo ngày công thực tế</option>
                  <option value="hourly">Theo giờ làm việc (Hourly)</option>
                  <option value="percent">Lương theo % hiệu quả (KPI)</option>
                  <option value="department">Lương theo bộ phận</option>
                </select>
                <span className="text-[11px] text-slate-400 mt-0.5 block">Hỗ trợ tính lương theo giờ</span>
              </div>
            </div>

            {/* Hourly info banner */}
            <div className="mt-4 p-3.5 bg-emerald-50/60 border border-emerald-200/80 rounded-xl text-xs flex items-start gap-3">
              <Sparkles className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5" />
              <div className="space-y-1">
                <p className="font-bold text-emerald-900">
                  Phương án tính lương theo giờ (Hourly Wage Calculation) & Ngày nghỉ cố định:
                </p>
                <p className="text-slate-700 leading-relaxed">
                  • <strong>Tính lương theo giờ:</strong> Công thức: <code className="bg-emerald-100 text-emerald-900 px-1 py-0.5 rounded font-mono font-bold">Lương chính = Số giờ làm việc thực tế × Đơn giá theo giờ</code>. Phù hợp cho lao động thời vụ, bán thời gian hoặc làm theo ca. Đơn giá OT cũng được tính trực tiếp từ đơn giá giờ này (150%, 200%, 300%).
                </p>
                <p className="text-slate-700 leading-relaxed">
                  • <strong>Chính sách ngày nghỉ cố định:</strong> Hỗ trợ lựa chọn <strong>CN</strong> (nghỉ tất cả các ngày Chủ nhật), <strong>1/2 CN</strong> (nghỉ 2 ngày Chủ nhật trong tháng, 2 ngày còn lại làm việc), <strong>T7 + CN</strong> (nghỉ cả thứ 7 và CN), hoặc <strong>CN + 2 Thứ 7</strong>.
                </p>
              </div>
            </div>
          </div>

          {/* Month-by-month standard days setup table */}
          <div className="pt-4 border-t border-slate-200">
            <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-3 mb-3">
              <div>
                <h3 className="text-sm font-bold uppercase text-slate-800 tracking-wider flex items-center gap-2">
                  <CalendarDays className="w-4 h-4 text-emerald-600" />
                  <span>Bảng Thiết Lập Ngày Công Chuẩn Từng Tháng Năm {standardConfigYear}</span>
                </h3>
                <p className="text-[11px] text-slate-500 mt-0.5">
                  Tùy chỉnh số ngày công chuẩn và chính sách ngày nghỉ cố định cho từng tháng của năm {standardConfigYear} (tính theo số ngày trong tháng, số ngày nghỉ CN/T7 và ngày lễ)
                </p>
              </div>

              <div className="flex items-center gap-2 flex-wrap">
                {/* Year selector for standard days table */}
                <div className="flex items-center gap-1.5 bg-slate-100 px-2.5 py-1.5 rounded-lg border border-slate-300 text-xs">
                  <Calendar className="w-3.5 h-3.5 text-slate-500" />
                  <span className="font-semibold text-slate-700">Xem/Cấu hình năm:</span>
                  <select
                    value={standardConfigYear}
                    onChange={e => {
                      if (e.target.value === 'custom') {
                        const input = window.prompt('Nhập năm cần thiết lập ngày công chuẩn:', String(standardConfigYear));
                        const yr = parseInt(input || '', 10);
                        if (yr >= 1990 && yr <= 2100) {
                          setStandardConfigYear(yr);
                        }
                        return;
                      }
                      setStandardConfigYear(Number(e.target.value));
                    }}
                    className="bg-transparent font-bold text-emerald-800 focus:outline-none cursor-pointer"
                  >
                    {getAvailableYears(standardConfigYear).map(y => (
                      <option key={y} value={y}>{y}</option>
                    ))}
                    <option value="custom">+ Năm khác...</option>
                  </select>
                </div>

                {canEditSettings && (
                  <div className="flex items-center gap-2 flex-wrap">
                    <button
                      type="button"
                      onClick={() => {
                        const newConfigs: Record<string, number> = { ...(formData.monthlyStandardConfigs || {}) };
                        const newPolicies: Record<string, FixedDaysOffPolicy> = { ...(formData.monthlyPolicyConfigs || {}) };
                        const defaultPolicy = formData.fixedDaysOffPolicy || 'sundays_and_half_saturdays';

                        for (let m = 1; m <= 12; m++) {
                          const key = `${standardConfigYear}-${String(m).padStart(2, '0')}`;
                          const pol = newPolicies[key] || defaultPolicy;
                          if (pol !== 'custom') {
                            newConfigs[key] = calculateStandardDaysFromPolicy(standardConfigYear, m, pol, formData.holidays);
                          }
                          if (pol === defaultPolicy) {
                            delete newPolicies[key];
                          } else {
                            newPolicies[key] = pol;
                          }
                        }

                        const curKey = `${formData.currentYear}-${String(formData.currentMonth).padStart(2, '0')}`;
                        const updated: SystemSettings = {
                          ...formData,
                          monthlyStandardConfigs: newConfigs,
                          monthlyPolicyConfigs: newPolicies,
                          standardWorkDays: newConfigs[curKey] || formData.standardWorkDays
                        };
                        setFormData(updated);
                        onUpdateSettings(updated);
                      }}
                      className="flex items-center gap-1.5 px-3 py-1.5 bg-emerald-100 hover:bg-emerald-200 text-emerald-800 rounded-lg text-xs font-semibold transition-colors cursor-pointer"
                    >
                      <Sparkles className="w-3.5 h-3.5" />
                      <span>Tự Động Tính Chuẩn 12 Tháng Năm {standardConfigYear}</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        const newConfigs: Record<string, number> = { ...(formData.monthlyStandardConfigs || {}) };
                        const newPolicies: Record<string, FixedDaysOffPolicy> = { ...(formData.monthlyPolicyConfigs || {}) };
                        const defaultPolicy = formData.fixedDaysOffPolicy || 'sundays_and_half_saturdays';

                        for (let m = 1; m <= 12; m++) {
                          const key = `${standardConfigYear}-${String(m).padStart(2, '0')}`;
                          delete newPolicies[key];
                          if (defaultPolicy !== 'custom') {
                            newConfigs[key] = calculateStandardDaysFromPolicy(standardConfigYear, m, defaultPolicy, formData.holidays);
                          }
                        }

                        const curKey = `${formData.currentYear}-${String(formData.currentMonth).padStart(2, '0')}`;
                        const updated: SystemSettings = {
                          ...formData,
                          monthlyStandardConfigs: newConfigs,
                          monthlyPolicyConfigs: newPolicies,
                          standardWorkDays: newConfigs[curKey] || formData.standardWorkDays
                        };
                        setFormData(updated);
                        onUpdateSettings(updated);
                      }}
                      className="flex items-center gap-1.5 px-3 py-1.5 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-lg text-xs font-semibold transition-colors cursor-pointer border border-slate-300"
                      title="Xóa tùy chỉnh riêng của 12 tháng trong năm và đưa về chính sách mặc định"
                    >
                      <RotateCcw className="w-3.5 h-3.5" />
                      <span>Đưa 12 tháng về mặc định</span>
                    </button>
                  </div>
                )}
              </div>
            </div>

            <div className="overflow-x-auto border border-slate-200 rounded-xl">
              <table className="w-full text-left text-xs border-collapse">
                <thead>
                  <tr className="bg-slate-100/80 text-slate-700 font-bold uppercase border-b border-slate-200 text-[11px]">
                    <th className="py-2.5 px-3">Tháng</th>
                    <th className="py-2.5 px-3 text-center">Số Ngày Lịch</th>
                    <th className="py-2.5 px-3 text-center">Số Ngày Lễ</th>
                    <th className="py-2.5 px-3">Chính Sách Ngày Nghỉ Cố Định</th>
                    <th className="py-2.5 px-3 text-center">Ngày Công Chuẩn</th>
                    <th className="py-2.5 px-3 text-center">Hành Động</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {Array.from({ length: 12 }, (_, i) => i + 1).map(month => {
                    const monthKey = `${standardConfigYear}-${String(month).padStart(2, '0')}`;
                    const daysInMonth = new Date(standardConfigYear, month, 0).getDate();
                    const isCurrent = standardConfigYear === formData.currentYear && month === formData.currentMonth;
                    
                    // Count holidays in this month
                    const holidayCount = (formData.holidays || []).filter(h => {
                      const hMonth = parseInt(h.date.split('-')[1], 10);
                      const hYear = parseInt(h.date.split('-')[0], 10);
                      return hYear === standardConfigYear && hMonth === month;
                    }).length;

                    const currentPolicy = formData.monthlyPolicyConfigs?.[monthKey] || formData.fixedDaysOffPolicy || 'sundays_and_half_saturdays';
                    const currentStandardDays = formData.monthlyStandardConfigs?.[monthKey] ?? (
                      currentPolicy !== 'custom' 
                        ? calculateStandardDaysFromPolicy(standardConfigYear, month, currentPolicy, formData.holidays)
                        : (isCurrent ? formData.standardWorkDays : 0)
                    );

                    return (
                      <tr 
                        key={month} 
                        className={`hover:bg-slate-50/80 transition-colors ${
                          isCurrent ? 'bg-emerald-50/40 font-semibold' : ''
                        }`}
                      >
                        <td className="py-2 px-3">
                          <div className="flex items-center gap-2">
                            <span className="font-bold text-slate-900">Tháng {String(month).padStart(2, '0')}/{standardConfigYear}</span>
                            {isCurrent && (
                              <span className="px-2 py-0.5 bg-emerald-600 text-white rounded text-[10px] font-bold">
                                Đang tính lương
                              </span>
                            )}
                          </div>
                        </td>
                        <td className="py-2 px-3 text-center font-mono text-slate-600">
                          {daysInMonth} ngày
                        </td>
                        <td className="py-2 px-3 text-center font-mono">
                          {holidayCount > 0 ? (
                            <span className="px-2 py-0.5 bg-amber-100 text-amber-800 rounded-full font-bold text-[10px]">
                              {holidayCount} ngày lễ
                            </span>
                          ) : (
                            <span className="text-slate-400">0</span>
                          )}
                        </td>
                        <td className="py-2 px-3">
                          <select
                            disabled={!canEditSettings}
                            value={currentPolicy}
                            onChange={e => {
                              const pol = e.target.value as FixedDaysOffPolicy;
                              const defaultPolicy = formData.fixedDaysOffPolicy || 'sundays_and_half_saturdays';
                              const calculated = calculateStandardDaysFromPolicy(standardConfigYear, month, pol, formData.holidays);
                              const newPolicies: Record<string, FixedDaysOffPolicy> = { ...(formData.monthlyPolicyConfigs || {}) };
                              if (pol === defaultPolicy) {
                                delete newPolicies[monthKey];
                              } else {
                                newPolicies[monthKey] = pol;
                              }
                              const newConfigs: Record<string, number> = {
                                ...(formData.monthlyStandardConfigs || {}),
                                [monthKey]: pol === 'custom' ? (formData.monthlyStandardConfigs?.[monthKey] || 24) : calculated
                              };
                              const updated: SystemSettings = {
                                ...formData,
                                monthlyPolicyConfigs: newPolicies,
                                monthlyStandardConfigs: newConfigs,
                                ...(isCurrent ? { standardWorkDays: newConfigs[monthKey] } : {})
                              };
                              setFormData(updated);
                              onUpdateSettings(updated);
                            }}
                            className="px-2.5 py-1.5 border border-slate-300 rounded-lg text-xs bg-white focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                          >
                            <option value="sundays_and_half_saturdays">Nghỉ tất cả CN + 2 T7</option>
                            <option value="all_sundays">CN: Nghỉ tất cả Chủ nhật</option>
                            <option value="half_sundays">1/2 CN: Nghỉ 2 Chủ nhật trong tháng</option>
                            <option value="all_weekends">T7 + CN: Nghỉ cả Thứ 7 và CN</option>
                            <option value="custom">Tùy chỉnh số ngày</option>
                          </select>
                        </td>
                        <td className="py-2 px-3 text-center">
                          <input
                            type="number"
                            min={10}
                            max={31}
                            disabled={!canEditSettings}
                            value={currentStandardDays}
                            onChange={e => {
                              const val = Number(e.target.value);
                              const newConfigs = { ...(formData.monthlyStandardConfigs || {}), [monthKey]: val };
                              const updated: SystemSettings = {
                                ...formData,
                                monthlyStandardConfigs: newConfigs,
                                ...(isCurrent ? { standardWorkDays: val } : {})
                              };
                              setFormData(updated);
                              onUpdateSettings(updated);
                            }}
                            className="w-20 text-center px-2 py-1 border-2 border-slate-300 focus:border-emerald-500 rounded-lg font-mono font-bold text-slate-900 bg-white"
                          />
                        </td>
                        <td className="py-2 px-3 text-center">
                          {canEditSettings && (
                            <button
                              type="button"
                              onClick={() => {
                                const calculated = calculateStandardDaysFromPolicy(standardConfigYear, month, currentPolicy, formData.holidays);
                                const newConfigs = { ...(formData.monthlyStandardConfigs || {}), [monthKey]: calculated };
                                const updated: SystemSettings = {
                                  ...formData,
                                  monthlyStandardConfigs: newConfigs,
                                  ...(isCurrent ? { standardWorkDays: calculated } : {})
                                };
                                setFormData(updated);
                                onUpdateSettings(updated);
                              }}
                              className="px-2.5 py-1 text-[11px] text-emerald-700 hover:text-emerald-900 hover:bg-emerald-100 rounded font-semibold transition-colors cursor-pointer"
                              title="Tính lại ngày công chuẩn dựa trên lịch tháng và chính sách nghỉ"
                            >
                              Tính lại
                            </button>
                          )}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>

          {/* OT Rates */}
          <div className="pt-4 border-t border-slate-200 space-y-4">
            <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-2">
              <h3 className="text-sm font-bold uppercase text-slate-800 tracking-wider flex items-center gap-2">
                <Percent className="w-4 h-4 text-emerald-600" />
                <span>Hệ Số Tính Tiền Làm Thêm Giờ (Overtime) Theo Luật Lao Động</span>
              </h3>
              <span className="text-[11px] bg-emerald-50 text-emerald-800 px-2.5 py-0.5 rounded-full font-semibold border border-emerald-200">
                Hiện hành T{formData.currentMonth}/{formData.currentYear}: {effectiveOtRates.periodName}
              </span>
            </div>
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4 text-xs">
              <div>
                <label className="block font-semibold text-slate-700 mb-1">Làm thêm ngày thường</label>
                <div className="flex items-center gap-1">
                  <input
                    type="text"
                    readOnly
                    tabIndex={-1}
                    value={Math.round((effectiveOtRates.otWeekdayRate ?? 1.5) * 1000) / 10}
                    className="w-full px-3 py-2 border border-slate-200 bg-slate-100 rounded-lg font-mono font-bold text-slate-900 cursor-default focus:outline-none"
                  />
                  <span className="font-bold text-slate-600">%</span>
                </div>
                <span className="text-[10px] text-slate-500">100% chịu thuế, 50% miễn thuế</span>
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Làm thêm ngày nghỉ tuần (CN)</label>
                <div className="flex items-center gap-1">
                  <input
                    type="text"
                    readOnly
                    tabIndex={-1}
                    value={Math.round((effectiveOtRates.otWeekendRate ?? 2.0) * 1000) / 10}
                    className="w-full px-3 py-2 border border-slate-200 bg-slate-100 rounded-lg font-mono font-bold text-slate-900 cursor-default focus:outline-none"
                  />
                  <span className="font-bold text-slate-600">%</span>
                </div>
                <span className="text-[10px] text-slate-500">100% chịu thuế, 100% miễn thuế</span>
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Làm thêm ngày Lễ, Tết</label>
                <div className="flex items-center gap-1">
                  <input
                    type="text"
                    readOnly
                    tabIndex={-1}
                    value={Math.round((effectiveOtRates.otHolidayRate ?? 3.0) * 1000) / 10}
                    className="w-full px-3 py-2 border border-slate-200 bg-slate-100 rounded-lg font-mono font-bold text-slate-900 cursor-default focus:outline-none"
                  />
                  <span className="font-bold text-slate-600">%</span>
                </div>
                <span className="text-[10px] text-slate-500">100% chịu thuế, 200% miễn thuế</span>
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Phụ cấp làm thêm ban đêm</label>
                <div className="flex items-center gap-1">
                  <input
                    type="text"
                    readOnly
                    tabIndex={-1}
                    value={Math.round((effectiveOtRates.otNightBonusRate ?? 0.3) * 1000) / 10}
                    className="w-full px-3 py-2 border border-slate-200 bg-slate-100 rounded-lg font-mono font-bold text-slate-900 cursor-default focus:outline-none"
                  />
                  <span className="font-bold text-slate-600">%</span>
                </div>
                <span className="text-[10px] text-slate-500">Tối thiểu 30% lương giờ</span>
              </div>
            </div>

            {/* Cấu hình Hệ Số OT Theo Từng Thời Điểm */}
            <div className="p-3.5 bg-slate-50/80 rounded-xl border border-slate-200 space-y-2.5">
              <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-2">
                <div className="flex items-center gap-2 flex-wrap">
                  <CalendarRange className="w-4 h-4 text-emerald-700" />
                  <span className="font-bold text-slate-800 text-xs">
                    Cấu Hình Hệ Số OT Theo Từng Thời Điểm (Từ Tháng → Đến Tháng)
                  </span>
                  <span className="px-2 py-0.5 bg-emerald-100 text-emerald-800 rounded-full font-bold text-[10px] border border-emerald-200">
                    {(formData.otRatePeriods?.length || 0)} giai đoạn
                  </span>
                </div>
                {canEditSettings && (
                  <button
                    type="button"
                    onClick={handleOpenAddOtPeriod}
                    className="flex items-center gap-1 px-2.5 py-1 bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-[11px] rounded-lg transition-colors cursor-pointer"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    <span>Thêm Giai Đoạn OT</span>
                  </button>
                )}
              </div>
              {otOverlaps.hasOverlap && (
                <PeriodOverlapAlert
                  title="Cảnh báo trùng thời gian trong Cấu hình Hệ số OT"
                  message="Một số giai đoạn hệ số OT đang bị trùng khoảng thời gian áp dụng (Từ tháng → Đến tháng):"
                  details={otOverlaps.pairs.map(p => `${p.first.name || p.first.fromMonth} ↔ ${p.second.name || p.second.fromMonth}: trùng ${p.rangeLabel}`)}
                />
              )}
              <div className="overflow-x-auto bg-white rounded-lg border border-slate-200">
                <table className="w-full text-[11px] text-left border-collapse">
                  <thead className="bg-slate-100 text-slate-700 font-bold border-b border-slate-200">
                    <tr>
                      <th className="p-2">Tên Giai Đoạn</th>
                      <th className="p-2 text-center">Thời Gian Áp Dụng</th>
                      <th className="p-2 text-center">Ngày Thường</th>
                      <th className="p-2 text-center">Nghỉ Tuần</th>
                      <th className="p-2 text-center">Lễ / Tết</th>
                      <th className="p-2 text-center">Phụ Cấp Đêm</th>
                      <th className="p-2">Ghi Chú</th>
                      <th className="p-2 text-center w-20">Thao Tác</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {(!formData.otRatePeriods || formData.otRatePeriods.length === 0) ? (
                      <tr>
                        <td colSpan={8} className="p-3 text-center text-slate-500 italic">
                          Chưa có giai đoạn riêng lẻ. Đang áp dụng hệ số OT mặc định phía trên cho toàn bộ các tháng.
                        </td>
                      </tr>
                    ) : (
                      formData.otRatePeriods.map((period, idx) => {
                        const curKey = `${formData.currentYear}-${String(formData.currentMonth).padStart(2, '0')}`;
                        const isActive = curKey >= period.fromMonth && (!period.toMonth || curKey <= period.toMonth);
                        const isOverlap = otOverlaps.overlappingIndices.has(idx);
                        const overlapHints = otOverlaps.conflictMessagesByKey.get(period.id || `idx-${idx}`) || [];
                        return (
                          <tr key={period.id} className={isOverlap ? 'bg-amber-50/80 hover:bg-amber-100/70' : 'hover:bg-slate-50'}>
                            <td className="p-2 font-bold text-slate-900">
                              <div className="flex items-center gap-1.5 flex-wrap">
                                <span>{period.name || 'Giai đoạn OT'}</span>
                                {isActive && (
                                  <span className="px-1.5 py-0.5 bg-emerald-100 text-emerald-800 rounded text-[9px] font-bold">Tháng hiện tại</span>
                                )}
                                {isOverlap && (
                                  <span
                                    className="px-1.5 py-0.5 bg-amber-200 text-amber-950 rounded text-[9px] font-bold flex items-center gap-0.5"
                                    title={overlapHints.join(' | ')}
                                  >
                                    <AlertTriangle className="w-2.5 h-2.5" />
                                    <span>Trùng thời gian</span>
                                  </span>
                                )}
                              </div>
                            </td>
                            <td className="p-2 font-mono text-center">
                              <span className="font-bold">{period.fromMonth}</span>
                              <span className="mx-1 text-slate-400">→</span>
                              {period.toMonth ? <span className="font-bold">{period.toMonth}</span> : <span className="text-emerald-700 font-semibold">Đang áp dụng</span>}
                            </td>
                            <td className="p-2 text-center font-mono font-bold text-slate-800">{Math.round((period.otWeekdayRate || 0) * 1000) / 10}%</td>
                            <td className="p-2 text-center font-mono font-bold text-slate-800">{Math.round((period.otWeekendRate || 0) * 1000) / 10}%</td>
                            <td className="p-2 text-center font-mono font-bold text-slate-800">{Math.round((period.otHolidayRate || 0) * 1000) / 10}%</td>
                            <td className="p-2 text-center font-mono font-bold text-slate-800">{Math.round((period.otNightBonusRate || 0) * 1000) / 10}%</td>
                            <td className="p-2 text-slate-600 max-w-[160px] truncate" title={period.note}>{period.note || '—'}</td>
                            <td className="p-2 text-center">
                              {canEditSettings && (
                                <div className="flex items-center justify-center gap-1">
                                  <button type="button" onClick={() => handleOpenEditOtPeriod(period)} className="p-1 text-blue-600 hover:bg-blue-50 rounded cursor-pointer" title="Chỉnh sửa"><Pencil className="w-3.5 h-3.5" /></button>
                                  <button type="button" onClick={() => handleDeleteOtPeriod(period.id)} className="p-1 text-red-500 hover:bg-red-50 rounded cursor-pointer" title="Xóa"><Trash2 className="w-3.5 h-3.5" /></button>
                                </div>
                              )}
                            </td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          </div>

          {/* Tax & Deductions */}
          <div className="pt-4 border-t border-slate-200 space-y-6">
            <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-2">
              <h3 className="text-sm font-bold uppercase text-slate-800 tracking-wider flex items-center gap-2">
                <ShieldCheck className="w-4 h-4 text-emerald-600" />
                <span>Mức Giảm Trừ Gia Cảnh & Định Mức Ăn Ca</span>
              </h3>
              <span className="text-[11px] bg-teal-50 text-teal-800 px-2.5 py-0.5 rounded-full font-semibold border border-teal-200">
                Hiện hành T{formData.currentMonth}/{formData.currentYear}: {effectiveFamilyDeductions.periodName}
              </span>
            </div>

            {/* Giảm trừ gia cảnh & Định mức tiền ăn ca (Hiển thị hiện hành theo cấu hình từng thời điểm) */}
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 text-xs">
              <div>
                <label className="block font-semibold text-slate-700 mb-1">Giảm Trừ Bản Thân (VNĐ/tháng) *</label>
                <input
                  type="text"
                  readOnly
                  tabIndex={-1}
                  value={formatVND(effectiveFamilyDeductions.personalDeduction)}
                  className="w-full px-3 py-2 border border-slate-200 bg-slate-100 rounded-lg font-mono font-bold text-emerald-700 cursor-default focus:outline-none"
                />
                <span className="text-[10px] text-slate-500 mt-0.5 block">Theo cấu hình giai đoạn hiện hành T{formData.currentMonth}/{formData.currentYear}</span>
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Giảm Trừ 1 Người Phụ Thuộc (VNĐ/tháng) *</label>
                <input
                  type="text"
                  readOnly
                  tabIndex={-1}
                  value={formatVND(effectiveFamilyDeductions.dependentDeduction)}
                  className="w-full px-3 py-2 border border-slate-200 bg-slate-100 rounded-lg font-mono font-bold text-emerald-700 cursor-default focus:outline-none"
                />
                <span className="text-[10px] text-slate-500 mt-0.5 block">Theo cấu hình giai đoạn hiện hành T{formData.currentMonth}/{formData.currentYear}</span>
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Định Mức Tiền Ăn Ca Miễn Thuế (VNĐ/tháng) *</label>
                <input
                  type="text"
                  readOnly
                  tabIndex={-1}
                  value={formatVND(effectiveFamilyDeductions.monthlyMealFlatRate)}
                  className="w-full px-3 py-2 border border-slate-200 bg-slate-100 rounded-lg font-mono font-bold text-amber-700 cursor-default focus:outline-none"
                />
                <span className="text-[10px] text-slate-500 mt-0.5 block">Theo cấu hình giai đoạn hiện hành T{formData.currentMonth}/{formData.currentYear}</span>
              </div>
            </div>

            {/* Cấu hình Mức Giảm Trừ Gia Cảnh Theo Từng Thời Điểm */}
            <div className="p-3.5 bg-teal-50/50 rounded-xl border border-teal-200 space-y-2.5">
              <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-2">
                <div className="flex items-center gap-2 flex-wrap">
                  <CalendarRange className="w-4 h-4 text-teal-700" />
                  <span className="font-bold text-slate-800 text-xs">
                    Cấu Hình Mức Giảm Trừ Gia Cảnh Theo Từng Thời Điểm (Từ Tháng → Đến Tháng)
                  </span>
                  <span className="px-2 py-0.5 bg-teal-100 text-teal-800 rounded-full font-bold text-[10px] border border-teal-200">
                    {(formData.familyDeductionPeriods?.length || 0)} giai đoạn
                  </span>
                </div>
                {canEditSettings && (
                  <button
                    type="button"
                    onClick={handleOpenAddFamilyDedPeriod}
                    className="flex items-center gap-1 px-2.5 py-1 bg-teal-600 hover:bg-teal-700 text-white font-bold text-[11px] rounded-lg transition-colors cursor-pointer"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    <span>Thêm Giai Đoạn Gia Cảnh</span>
                  </button>
                )}
              </div>
              {familyDedOverlaps.hasOverlap && (
                <PeriodOverlapAlert
                  title="Cảnh báo trùng thời gian trong Cấu hình Mức Giảm Trừ Gia Cảnh"
                  message="Một số giai đoạn giảm trừ gia cảnh đang bị trùng khoảng thời gian áp dụng:"
                  details={familyDedOverlaps.pairs.map(p => `${p.first.name || p.first.fromMonth} ↔ ${p.second.name || p.second.fromMonth}: trùng ${p.rangeLabel}`)}
                />
              )}
              <div className="overflow-x-auto bg-white rounded-lg border border-teal-200">
                <table className="w-full text-[11px] text-left border-collapse">
                  <thead className="bg-teal-100/70 text-teal-950 font-bold border-b border-teal-200">
                    <tr>
                      <th className="p-2">Tên Giai Đoạn</th>
                      <th className="p-2 text-center">Thời Gian Áp Dụng</th>
                      <th className="p-2 text-right">Giảm Trừ Bản Thân</th>
                      <th className="p-2 text-right">Giảm Trừ NPT</th>
                      <th className="p-2 text-right">Định Mức Ăn Ca</th>
                      <th className="p-2">Ghi Chú</th>
                      <th className="p-2 text-center w-20">Thao Tác</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-teal-100">
                    {(!formData.familyDeductionPeriods || formData.familyDeductionPeriods.length === 0) ? (
                      <tr>
                        <td colSpan={7} className="p-3 text-center text-slate-500 italic">
                          Chưa có giai đoạn riêng lẻ. Đang áp dụng mức giảm trừ gia cảnh mặc định phía trên cho toàn bộ các tháng.
                        </td>
                      </tr>
                    ) : (
                      formData.familyDeductionPeriods.map((period, idx) => {
                        const curKey = `${formData.currentYear}-${String(formData.currentMonth).padStart(2, '0')}`;
                        const isActive = curKey >= period.fromMonth && (!period.toMonth || curKey <= period.toMonth);
                        const isOverlap = familyDedOverlaps.overlappingIndices.has(idx);
                        const overlapHints = familyDedOverlaps.conflictMessagesByKey.get(period.id || `idx-${idx}`) || [];
                        return (
                          <tr key={period.id} className={isOverlap ? 'bg-amber-50/80 hover:bg-amber-100/70' : 'hover:bg-teal-50/40'}>
                            <td className="p-2 font-bold text-slate-900">
                              <div className="flex items-center gap-1.5 flex-wrap">
                                <span>{period.name || 'Giai đoạn gia cảnh'}</span>
                                {isActive && (
                                  <span className="px-1.5 py-0.5 bg-emerald-100 text-emerald-800 rounded text-[9px] font-bold">Tháng hiện tại</span>
                                )}
                                {isOverlap && (
                                  <span
                                    className="px-1.5 py-0.5 bg-amber-200 text-amber-950 rounded text-[9px] font-bold flex items-center gap-0.5"
                                    title={overlapHints.join(' | ')}
                                  >
                                    <AlertTriangle className="w-2.5 h-2.5" />
                                    <span>Trùng thời gian</span>
                                  </span>
                                )}
                              </div>
                            </td>
                            <td className="p-2 font-mono text-center">
                              <span className="font-bold">{period.fromMonth}</span>
                              <span className="mx-1 text-slate-400">→</span>
                              {period.toMonth ? <span className="font-bold">{period.toMonth}</span> : <span className="text-emerald-700 font-semibold">Đang áp dụng</span>}
                            </td>
                            <td className="p-2 text-right font-mono font-bold text-emerald-700">{formatVND(period.personalDeduction)}</td>
                            <td className="p-2 text-right font-mono font-bold text-emerald-700">{formatVND(period.dependentDeduction)}</td>
                            <td className="p-2 text-right font-mono font-bold text-amber-700">{formatVND(period.monthlyMealFlatRate ?? formData.monthlyMealFlatRate ?? 1200000)}</td>
                            <td className="p-2 text-slate-600 max-w-[160px] truncate" title={period.note}>{period.note || '—'}</td>
                            <td className="p-2 text-center">
                              {canEditSettings && (
                                <div className="flex items-center justify-center gap-1">
                                  <button type="button" onClick={() => handleOpenEditFamilyDedPeriod(period)} className="p-1 text-blue-600 hover:bg-blue-50 rounded cursor-pointer" title="Chỉnh sửa"><Pencil className="w-3.5 h-3.5" /></button>
                                  <button type="button" onClick={() => handleDeleteFamilyDedPeriod(period.id)} className="p-1 text-red-500 hover:bg-red-50 rounded cursor-pointer" title="Xóa"><Trash2 className="w-3.5 h-3.5" /></button>
                                </div>
                              )}
                            </td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </div>

            {/* Biểu thuế lũy tiến từng phần */}
            <div className="p-4 bg-indigo-50/50 rounded-xl border border-indigo-200/80 space-y-3">
              <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-2 pb-2 border-b border-indigo-200">
                <div>
                  <span className="font-bold text-slate-900 block text-xs flex items-center gap-1.5">
                    <Sliders className="w-4 h-4 text-indigo-600" />
                    Biểu Thuế Lũy Tiến Từng Phần (Thu nhập từ tiền lương, tiền công)
                  </span>
                  <span className="text-[11px] text-slate-600 flex items-center gap-1.5 flex-wrap mt-0.5">
                    <span>
                      Đang áp dụng hiện hành (T{formData.currentMonth}/{formData.currentYear}):{' '}
                      <strong className="text-indigo-800">{effectiveTaxBrackets.brackets.length} bậc thuế</strong>
                    </span>
                    <span className="px-2 py-0.5 bg-indigo-100 text-indigo-800 rounded-full font-bold text-[10px] border border-indigo-200">
                      {effectiveTaxBrackets.periodName}
                    </span>
                  </span>
                </div>
                {canEditSettings && (
                  <div className="flex items-center gap-2 flex-wrap">
                    <button
                      type="button"
                      onClick={handleOpenAddTaxBracketPeriod}
                      className="flex items-center gap-1.5 px-3 py-1.5 bg-indigo-600 hover:bg-indigo-700 text-white font-bold text-xs rounded-lg transition-colors cursor-pointer shadow-xs"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      <span>Thêm Giai Đoạn Biểu Thuế</span>
                    </button>
                  </div>
                )}
              </div>

              {/* Grid of current brackets preview */}
              <div className={`grid grid-cols-2 sm:grid-cols-3 ${effectiveTaxBrackets.brackets.length >= 7 ? 'lg:grid-cols-7' : 'lg:grid-cols-5'} gap-2 pt-1 text-xs`}>
                {effectiveTaxBrackets.brackets.map(b => (
                  <div key={b.bracket} className="bg-white p-2.5 rounded-lg border border-indigo-100 text-center shadow-2xs">
                    <div className="font-bold text-slate-800 text-[11px]">{b.name}</div>
                    <div className="text-indigo-700 font-black text-xs mt-0.5">
                      {b.rate > 1 ? b.rate : Math.round(b.rate * 100)}%
                    </div>
                    <div className="text-[10px] text-slate-500 mt-1 truncate" title={b.description}>
                      {b.description}
                    </div>
                  </div>
                ))}
              </div>

              {/* Giai đoạn biểu thuế lũy tiến theo thời gian */}
              <div className="pt-2 space-y-2">
                <div className="flex items-center gap-2 text-xs font-bold text-indigo-950">
                  <CalendarRange className="w-4 h-4 text-indigo-600" />
                  <span>Cấu Hình Biểu Thuế Lũy Tiến Theo Từng Thời Điểm (Từ Tháng → Đến Tháng)</span>
                  <span className="px-2 py-0.5 bg-indigo-100 text-indigo-800 rounded-full font-bold text-[10px] border border-indigo-200">
                    {(formData.taxBracketPeriods?.length || 0)} giai đoạn
                  </span>
                </div>
                {taxBracketOverlaps.hasOverlap && (
                  <PeriodOverlapAlert
                    title="Cảnh báo trùng thời gian trong Cấu hình Biểu Thuế Lũy Tiến"
                    message="Một số giai đoạn biểu thuế lũy tiến đang bị trùng khoảng thời gian áp dụng:"
                    details={taxBracketOverlaps.pairs.map(p => `${p.first.name || p.first.fromMonth} ↔ ${p.second.name || p.second.fromMonth}: trùng ${p.rangeLabel}`)}
                  />
                )}
                <div className="overflow-x-auto bg-white rounded-lg border border-indigo-200">
                  <table className="w-full text-[11px] text-left border-collapse">
                    <thead className="bg-indigo-100/70 text-indigo-950 font-bold border-b border-indigo-200">
                      <tr>
                        <th className="p-2">Tên Giai Đoạn</th>
                        <th className="p-2 text-center">Thời Gian Áp Dụng</th>
                        <th className="p-2 text-center">Số Bậc Thuế</th>
                        <th className="p-2">Tóm Tắt Thuế Suất</th>
                        <th className="p-2">Ghi Chú</th>
                        <th className="p-2 text-center w-20">Thao Tác</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-indigo-100">
                      {(!formData.taxBracketPeriods || formData.taxBracketPeriods.length === 0) ? (
                        <tr>
                          <td colSpan={6} className="p-3 text-center text-slate-500 italic">
                            Chưa có giai đoạn riêng lẻ. Đang áp dụng biểu thuế mặc định phía trên cho toàn bộ các tháng.
                          </td>
                        </tr>
                      ) : (
                        formData.taxBracketPeriods.map((period, idx) => {
                          const curKey = `${formData.currentYear}-${String(formData.currentMonth).padStart(2, '0')}`;
                          const isActive = curKey >= period.fromMonth && (!period.toMonth || curKey <= period.toMonth);
                          const isOverlap = taxBracketOverlaps.overlappingIndices.has(idx);
                          const overlapHints = taxBracketOverlaps.conflictMessagesByKey.get(period.id || `idx-${idx}`) || [];
                          const ratesSummary = (period.brackets || []).map(b => `${b.rate > 1 ? b.rate : Math.round(b.rate * 100)}%`).join(' → ');
                          return (
                            <tr key={period.id} className={isOverlap ? 'bg-amber-50/80 hover:bg-amber-100/70' : 'hover:bg-indigo-50/40'}>
                              <td className="p-2 font-bold text-slate-900">
                                <div className="flex items-center gap-1.5 flex-wrap">
                                  <span>{period.name || 'Giai đoạn biểu thuế'}</span>
                                  {isActive && (
                                    <span className="px-1.5 py-0.5 bg-emerald-100 text-emerald-800 rounded text-[9px] font-bold">Tháng hiện tại</span>
                                  )}
                                  {isOverlap && (
                                    <span
                                      className="px-1.5 py-0.5 bg-amber-200 text-amber-950 rounded text-[9px] font-bold flex items-center gap-0.5"
                                      title={overlapHints.join(' | ')}
                                    >
                                      <AlertTriangle className="w-2.5 h-2.5" />
                                      <span>Trùng thời gian</span>
                                    </span>
                                  )}
                                </div>
                              </td>
                              <td className="p-2 font-mono text-center">
                                <span className="font-bold">{period.fromMonth}</span>
                                <span className="mx-1 text-slate-400">→</span>
                                {period.toMonth ? <span className="font-bold">{period.toMonth}</span> : <span className="text-emerald-700 font-semibold">Đang áp dụng</span>}
                              </td>
                              <td className="p-2 text-center font-bold text-indigo-800">{period.brackets?.length || 0} bậc</td>
                              <td className="p-2 font-mono text-indigo-900">{ratesSummary}</td>
                              <td className="p-2 text-slate-600 max-w-[160px] truncate" title={period.note}>{period.note || '—'}</td>
                              <td className="p-2 text-center">
                                {canEditSettings && (
                                  <div className="flex items-center justify-center gap-1">
                                    <button type="button" onClick={() => handleOpenEditTaxBracketPeriod(period)} className="p-1 text-blue-600 hover:bg-blue-50 rounded cursor-pointer" title="Chỉnh sửa"><Pencil className="w-3.5 h-3.5" /></button>
                                    <button type="button" onClick={() => handleDeleteTaxBracketPeriod(period.id)} className="p-1 text-red-500 hover:bg-red-50 rounded cursor-pointer" title="Xóa"><Trash2 className="w-3.5 h-3.5" /></button>
                                  </div>
                                )}
                              </td>
                            </tr>
                          );
                        })
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>

            {/* Cấu hình Phương thức khấu trừ % thuế tại nguồn */}
            <div className="p-4 bg-amber-50/50 rounded-xl border border-amber-200/80 space-y-3">
              <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-2 pb-2 border-b border-amber-200">
                <div>
                  <span className="font-bold text-slate-900 block text-xs flex items-center gap-1.5">
                    <Percent className="w-4 h-4 text-amber-600" />
                    Cấu Hình Phương Thức Khấu Trừ % Thuế Tại Nguồn (Theo Pháp Luật Hiện Hành)
                  </span>
                  <span className="text-[11px] text-slate-500">
                    Áp dụng cho hợp đồng dưới 3 tháng, vãng lai, yêu cầu khấu trừ hoặc cá nhân không cư trú
                  </span>
                </div>
                <div className="flex items-center gap-2 flex-wrap">
                  <span className="px-2.5 py-0.5 bg-amber-100 text-amber-800 rounded-full font-bold text-[10px] border border-amber-300">
                    Hiện hành T{formData.currentMonth}/{formData.currentYear}: {effectiveTaxWithholding.taxWithholdingRateResident}% ({effectiveTaxWithholding.periodName})
                  </span>
                  {canEditSettings && (
                    <button
                      type="button"
                      onClick={handleOpenAddTaxWithholdingPeriod}
                      className="flex items-center gap-1 px-2.5 py-1 bg-amber-600 hover:bg-amber-700 text-white font-bold text-[11px] rounded-lg transition-colors cursor-pointer"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      <span>Thêm Giai Đoạn Khấu Trừ</span>
                    </button>
                  )}
                </div>
              </div>

              {/* Hiển thị thông số khấu trừ tại nguồn hiện hành theo cấu hình từng thời điểm */}
              <div className="grid grid-cols-1 md:grid-cols-3 gap-4 text-xs pt-1">
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">
                    Tỷ Lệ Khấu Trừ Tại Nguồn (%) *
                  </label>
                  <div className="flex items-center gap-1.5">
                    <input
                      type="text"
                      readOnly
                      tabIndex={-1}
                      value={effectiveTaxWithholding.taxWithholdingRateResident ?? 10}
                      className="w-full px-3 py-2 border border-amber-200 rounded-lg font-mono font-bold text-amber-900 bg-amber-100/50 cursor-default outline-none"
                    />
                    <span className="font-bold text-slate-600">%</span>
                  </div>
                  <span className="text-[10px] text-slate-500 mt-0.5 block">
                    Theo cấu hình giai đoạn hiện hành T{formData.currentMonth}/{formData.currentYear}
                  </span>
                </div>

                <div>
                  <label className="block font-semibold text-slate-700 mb-1">
                    Mức Chi Trả Áp Dụng Khấu Trừ (VNĐ/lần) *
                  </label>
                  <input
                    type="text"
                    readOnly
                    tabIndex={-1}
                    value={formatVND(effectiveTaxWithholding.taxWithholdingThreshold ?? 5000000)}
                    className="w-full px-3 py-2 border border-amber-200 rounded-lg font-mono font-bold text-amber-900 bg-amber-100/50 cursor-default outline-none"
                  />
                  <span className="text-[10px] text-slate-500 mt-0.5 block">
                    Theo cấu hình giai đoạn hiện hành T{formData.currentMonth}/{formData.currentYear}
                  </span>
                </div>

                <div>
                  <label className="block font-semibold text-slate-700 mb-1">
                    Thuế Suất Cá Nhân Không Cư Trú (%) *
                  </label>
                  <div className="flex items-center gap-1.5">
                    <input
                      type="text"
                      readOnly
                      tabIndex={-1}
                      value={effectiveTaxWithholding.taxWithholdingRateNonResident ?? 20}
                      className="w-full px-3 py-2 border border-rose-200 rounded-lg font-mono font-bold text-rose-800 bg-rose-50/70 cursor-default outline-none"
                    />
                    <span className="font-bold text-slate-600">%</span>
                  </div>
                  <span className="text-[10px] text-slate-500 mt-0.5 block">
                    Theo cấu hình giai đoạn hiện hành T{formData.currentMonth}/{formData.currentYear}
                  </span>
                </div>
              </div>

              {/* Khấu Trừ % Thuế Tại Nguồn Theo Từng Thời Điểm */}
              <div className="pt-1 space-y-2">
                <div className="flex items-center gap-2 text-xs font-bold text-amber-950">
                  <CalendarRange className="w-4 h-4 text-amber-700" />
                  <span>Khấu Trừ % Thuế Tại Nguồn Theo Từng Thời Điểm (Từ Tháng → Đến Tháng)</span>
                  <span className="px-2 py-0.5 bg-amber-100 text-amber-800 rounded-full font-bold text-[10px] border border-amber-200">
                    {(formData.taxWithholdingPeriods?.length || 0)} giai đoạn
                  </span>
                </div>
                {taxWithholdingOverlaps.hasOverlap && (
                  <PeriodOverlapAlert
                    title="Cảnh báo trùng thời gian trong Cấu hình Khấu Trừ % Thuế Tại Nguồn"
                    message="Một số giai đoạn khấu trừ tại nguồn đang bị trùng khoảng thời gian áp dụng:"
                    details={taxWithholdingOverlaps.pairs.map(p => `${p.first.name || p.first.fromMonth} ↔ ${p.second.name || p.second.fromMonth}: trùng ${p.rangeLabel}`)}
                  />
                )}
                <div className="overflow-x-auto bg-white rounded-lg border border-amber-200">
                  <table className="w-full text-[11px] text-left border-collapse">
                    <thead className="bg-amber-100/70 text-amber-950 font-bold border-b border-amber-200">
                      <tr>
                        <th className="p-2">Tên Giai Đoạn</th>
                        <th className="p-2 text-center">Thời Gian Áp Dụng</th>
                        <th className="p-2 text-center">Khấu Trừ Cư Trú</th>
                        <th className="p-2 text-right">Ngưỡng Chi Trả</th>
                        <th className="p-2 text-center">Không Cư Trú</th>
                        <th className="p-2">Ghi Chú</th>
                        <th className="p-2 text-center w-20">Thao Tác</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-amber-100">
                      {(!formData.taxWithholdingPeriods || formData.taxWithholdingPeriods.length === 0) ? (
                        <tr>
                          <td colSpan={7} className="p-3 text-center text-slate-500 italic">
                            Chưa có giai đoạn riêng lẻ. Đang áp dụng cấu hình khấu trừ tại nguồn mặc định phía trên.
                          </td>
                        </tr>
                      ) : (
                        formData.taxWithholdingPeriods.map((period, idx) => {
                          const curKey = `${formData.currentYear}-${String(formData.currentMonth).padStart(2, '0')}`;
                          const isActive = curKey >= period.fromMonth && (!period.toMonth || curKey <= period.toMonth);
                          const isOverlap = taxWithholdingOverlaps.overlappingIndices.has(idx);
                          const overlapHints = taxWithholdingOverlaps.conflictMessagesByKey.get(period.id || `idx-${idx}`) || [];
                          return (
                            <tr key={period.id} className={isOverlap ? 'bg-amber-50/80 hover:bg-amber-100/70' : 'hover:bg-amber-50/40'}>
                              <td className="p-2 font-bold text-slate-900">
                                <div className="flex items-center gap-1.5 flex-wrap">
                                  <span>{period.name || 'Giai đoạn khấu trừ'}</span>
                                  {isActive && (
                                    <span className="px-1.5 py-0.5 bg-emerald-100 text-emerald-800 rounded text-[9px] font-bold">Tháng hiện tại</span>
                                  )}
                                  {isOverlap && (
                                    <span
                                      className="px-1.5 py-0.5 bg-amber-200 text-amber-950 rounded text-[9px] font-bold flex items-center gap-0.5"
                                      title={overlapHints.join(' | ')}
                                    >
                                      <AlertTriangle className="w-2.5 h-2.5" />
                                      <span>Trùng thời gian</span>
                                    </span>
                                  )}
                                </div>
                              </td>
                              <td className="p-2 font-mono text-center">
                                <span className="font-bold">{period.fromMonth}</span>
                                <span className="mx-1 text-slate-400">→</span>
                                {period.toMonth ? <span className="font-bold">{period.toMonth}</span> : <span className="text-emerald-700 font-semibold">Đang áp dụng</span>}
                              </td>
                              <td className="p-2 text-center font-mono font-bold text-amber-800">{period.taxWithholdingRateResident}%</td>
                              <td className="p-2 text-right font-mono font-bold text-slate-800">{formatVND(period.taxWithholdingThreshold)}</td>
                              <td className="p-2 text-center font-mono font-bold text-rose-700">{period.taxWithholdingRateNonResident}%</td>
                              <td className="p-2 text-slate-600 max-w-[160px] truncate" title={period.note}>{period.note || '—'}</td>
                              <td className="p-2 text-center">
                                {canEditSettings && (
                                  <div className="flex items-center justify-center gap-1">
                                    <button type="button" onClick={() => handleOpenEditTaxWithholdingPeriod(period)} className="p-1 text-blue-600 hover:bg-blue-50 rounded cursor-pointer" title="Chỉnh sửa"><Pencil className="w-3.5 h-3.5" /></button>
                                    <button type="button" onClick={() => handleDeleteTaxWithholdingPeriod(period.id)} className="p-1 text-red-500 hover:bg-red-50 rounded cursor-pointer" title="Xóa"><Trash2 className="w-3.5 h-3.5" /></button>
                                  </div>
                                )}
                              </td>
                            </tr>
                          );
                        })
                      )}
                    </tbody>
                  </table>
                </div>
              </div>

              {/* Hướng dẫn pháp lý */}
              <div className="p-3 bg-white/80 rounded-lg border border-amber-200 text-[11px] text-amber-950 space-y-1">
                <div className="font-bold text-amber-900 flex items-center gap-1.5">
                  <ShieldCheck className="w-3.5 h-3.5 text-amber-600" />
                  <span>Căn Cứ Pháp Luật Thuế TNCN Hiện Hành:</span>
                </div>
                <div className="leading-relaxed text-slate-700 space-y-0.5 pl-1">
                  <p>• <strong>Không ký HĐLĐ hoặc ký dưới 03 tháng:</strong> Mức chi trả từ <strong>5.000.000 đồng/lần trở lên</strong>: Khấu trừ theo tỷ lệ <strong>10%</strong> trước khi trả thu nhập.</p>
                  <p>• <strong>Mức chi trả dưới 5.000.000 đồng/lần:</strong> Chỉ khấu trừ 10% khi cá nhân có yêu cầu.</p>
                  <p>• <strong>Cá nhân không cư trú:</strong> Áp dụng mức thuế suất cố định <strong>20%</strong> trên thu nhập từ tiền lương, tiền công.</p>
                  <p>• Trong <strong>Bảng kê khai thuế TNCN từng tháng</strong>, bạn có thể chuyển đổi phương thức tính thuế cho từng nhân sự; bảng lương và kê khai thuế sẽ tự động tính toán lại tức thì.</p>
                </div>
              </div>
            </div>

            {/* Cấu hình miễn thuế TNCN */}
            <div className="p-4 bg-emerald-50/50 rounded-xl border border-emerald-200/80 space-y-3">
              <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-2 pb-2 border-b border-emerald-200">
                <div>
                  <span className="font-bold text-slate-900 block text-xs flex items-center gap-1.5">
                    <ShieldCheck className="w-4 h-4 text-emerald-600" />
                    Thiết Lập Thu Nhập Miễn Thuế TNCN (Tăng ca trần 40h/tháng & 200h/năm, Ăn ca 1.200.000 đ...)
                  </span>
                  <span className="text-[11px] text-slate-600 flex items-center gap-1.5 flex-wrap mt-0.5">
                    <span>Đang hiển thị quy tắc hiện hành T{formData.currentMonth}/{formData.currentYear}:</span>
                    <span className="px-2 py-0.5 bg-emerald-100 text-emerald-800 rounded-full font-bold text-[10px] border border-emerald-200">
                      {effectiveTaxExemption.periodName}
                    </span>
                  </span>
                </div>
                {canEditSettings && (
                  <div className="flex items-center gap-2 flex-wrap">
                    <button
                      type="button"
                      onClick={handleOpenAddTaxExemptionPeriod}
                      className="flex items-center gap-1.5 px-3 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-xs rounded-lg transition-colors cursor-pointer shadow-xs"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      <span>Thêm Giai Đoạn Miễn Thuế</span>
                    </button>
                  </div>
                )}
              </div>

              {/* Grid of current rules preview (tự động lấy từ cấu hình theo từng thời điểm) */}
              {(() => {
                const exRules = effectiveTaxExemption.rules || DEFAULT_TAX_EXEMPTION_RULES;
                return (
                  <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5 pt-1 text-xs">
                    <div className="bg-white p-2.5 rounded-lg border border-emerald-100 shadow-2xs">
                      <div className="font-bold text-slate-700 text-[11px]">1. Làm thêm giờ (Tăng ca)</div>
                      <div className="text-emerald-700 font-bold text-xs mt-0.5">
                        {exRules.otExemptMode === 'differential_only' && 'Miễn phần vượt mức'}
                        {exRules.otExemptMode === 'fully_exempt' && 'Miễn 100% tiền OT'}
                        {exRules.otExemptMode === 'fully_taxable' && 'Tính thuế toàn bộ'}
                        {exRules.otExemptMode === 'custom_rate' && `Miễn ${exRules.otCustomExemptRate}%`}
                      </div>
                      <div className="text-[10px] text-slate-500 mt-0.5">
                        Trần: {exRules.otMonthlyHoursCap ?? 40}h/tháng & {exRules.otYearlyHoursCap ?? 200}h/năm. Vượt trần tính thuế 100%.
                      </div>
                    </div>

                    <div className="bg-white p-2.5 rounded-lg border border-emerald-100 shadow-2xs">
                      <div className="font-bold text-slate-700 text-[11px]">2. Ăn ca tiền mặt</div>
                      <div className="text-emerald-700 font-bold text-xs mt-0.5">
                        {exRules.mealExemptMode === 'capped' && `Trần: ${formatVND(exRules.mealExemptMonthlyCap ?? 0)}`}
                        {exRules.mealExemptMode === 'fully_exempt' && 'Miễn toàn bộ tiền mặt'}
                        {exRules.mealExemptMode === 'fully_taxable' && 'Tính thuế toàn bộ'}
                      </div>
                      <div className="text-[10px] text-slate-400 mt-0.5">
                        {exRules.mealExemptMode === 'capped' ? `Vượt ${formatVND(exRules.mealExemptMonthlyCap ?? 0)} sẽ tính thuế` : 'Theo quy chế'}
                      </div>
                    </div>

                    <div className="bg-white p-2.5 rounded-lg border border-emerald-100 shadow-2xs">
                      <div className="font-bold text-slate-700 text-[11px]">3. Trang phục tiền mặt</div>
                      <div className="text-emerald-700 font-bold text-xs mt-0.5">
                        {exRules.uniformExemptMode === 'capped' && `Trần: ${formatVND(exRules.uniformExemptMonthlyCap ?? 0)}`}
                        {exRules.uniformExemptMode === 'fully_exempt' && 'Miễn toàn bộ'}
                        {exRules.uniformExemptMode === 'fully_taxable' && 'Tính thuế toàn bộ'}
                      </div>
                      <div className="text-[10px] text-slate-400 mt-0.5">
                        {exRules.uniformExemptMode === 'capped'
                          ? `Tối đa ${formatVND(Math.round((exRules.uniformExemptMonthlyCap ?? 0) * 12))}/năm`
                          : 'Theo quy chế'}
                      </div>
                    </div>

                    <div className="bg-white p-2.5 rounded-lg border border-emerald-100 shadow-2xs">
                      <div className="font-bold text-slate-700 text-[11px]">4. Điện thoại & Xăng xe</div>
                      <div className="text-emerald-700 font-bold text-xs mt-0.5">
                        {exRules.phoneExemptMode === 'company_policy' ? 'Theo quy chế khoán chi' : exRules.phoneExemptMode === 'capped' ? `Trần: ${formatVND(exRules.phoneExemptMonthlyCap ?? 0)}` : 'Tính thuế'}
                      </div>
                      <div className="text-[10px] text-slate-400 mt-0.5 truncate" title={exRules.legalNote}>
                        {exRules.legalNote || 'Chưa thiết lập ghi chú'}
                      </div>
                    </div>
                  </div>
                );
              })()}

              {/* Thu Nhập Miễn Thuế TNCN Theo Từng Thời Điểm */}
              <div className="pt-2 space-y-2">
                <div className="flex items-center gap-2 text-xs font-bold text-emerald-950">
                  <CalendarRange className="w-4 h-4 text-emerald-700" />
                  <span>Thu Nhập Miễn Thuế TNCN Theo Từng Thời Điểm (Từ Tháng → Đến Tháng)</span>
                  <span className="px-2 py-0.5 bg-emerald-100 text-emerald-800 rounded-full font-bold text-[10px] border border-emerald-200">
                    {(formData.taxExemptionPeriods?.length || 0)} giai đoạn
                  </span>
                </div>
                {taxExemptionOverlaps.hasOverlap && (
                  <PeriodOverlapAlert
                    title="Cảnh báo trùng thời gian trong Cấu hình Thu Nhập Miễn Thuế TNCN"
                    message="Một số giai đoạn miễn thuế TNCN đang bị trùng khoảng thời gian áp dụng:"
                    details={taxExemptionOverlaps.pairs.map(p => `${p.first.name || p.first.fromMonth} ↔ ${p.second.name || p.second.fromMonth}: trùng ${p.rangeLabel}`)}
                  />
                )}
                <div className="overflow-x-auto bg-white rounded-lg border border-emerald-200">
                  <table className="w-full text-[11px] text-left border-collapse">
                    <thead className="bg-emerald-100/70 text-emerald-950 font-bold border-b border-emerald-200">
                      <tr>
                        <th className="p-2">Tên Giai Đoạn</th>
                        <th className="p-2 text-center">Thời Gian Áp Dụng</th>
                        <th className="p-2 text-center">Trần OT (Tháng / Năm)</th>
                        <th className="p-2 text-right">Trần Ăn Ca</th>
                        <th className="p-2 text-right">Trần Trang Phục</th>
                        <th className="p-2">Ghi Chú</th>
                        <th className="p-2 text-center w-20">Thao Tác</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-emerald-100">
                      {(!formData.taxExemptionPeriods || formData.taxExemptionPeriods.length === 0) ? (
                        <tr>
                          <td colSpan={7} className="p-3 text-center text-slate-500 italic">
                            Chưa có giai đoạn riêng lẻ. Đang áp dụng thiết lập miễn thuế TNCN mặc định phía trên.
                          </td>
                        </tr>
                      ) : (
                        formData.taxExemptionPeriods.map((period, idx) => {
                          const curKey = `${formData.currentYear}-${String(formData.currentMonth).padStart(2, '0')}`;
                          const isActive = curKey >= period.fromMonth && (!period.toMonth || curKey <= period.toMonth);
                          const isOverlap = taxExemptionOverlaps.overlappingIndices.has(idx);
                          const overlapHints = taxExemptionOverlaps.conflictMessagesByKey.get(period.id || `idx-${idx}`) || [];
                          const r = period.rules || DEFAULT_TAX_EXEMPTION_RULES;
                          return (
                            <tr key={period.id} className={isOverlap ? 'bg-amber-50/80 hover:bg-amber-100/70' : 'hover:bg-emerald-50/40'}>
                              <td className="p-2 font-bold text-slate-900">
                                <div className="flex items-center gap-1.5 flex-wrap">
                                  <span>{period.name || 'Giai đoạn miễn thuế'}</span>
                                  {isActive && (
                                    <span className="px-1.5 py-0.5 bg-emerald-100 text-emerald-800 rounded text-[9px] font-bold">Tháng hiện tại</span>
                                  )}
                                  {isOverlap && (
                                    <span
                                      className="px-1.5 py-0.5 bg-amber-200 text-amber-950 rounded text-[9px] font-bold flex items-center gap-0.5"
                                      title={overlapHints.join(' | ')}
                                    >
                                      <AlertTriangle className="w-2.5 h-2.5" />
                                      <span>Trùng thời gian</span>
                                    </span>
                                  )}
                                </div>
                              </td>
                              <td className="p-2 font-mono text-center">
                                <span className="font-bold">{period.fromMonth}</span>
                                <span className="mx-1 text-slate-400">→</span>
                                {period.toMonth ? <span className="font-bold">{period.toMonth}</span> : <span className="text-emerald-700 font-semibold">Đang áp dụng</span>}
                              </td>
                              <td className="p-2 text-center font-mono font-bold text-slate-800">
                                {r.otMonthlyHoursCap ?? 40}h / {r.otYearlyHoursCap ?? 200}h
                              </td>
                              <td className="p-2 text-right font-mono font-bold text-emerald-700">
                                {r.mealExemptMode === 'capped' ? formatVND(r.mealExemptMonthlyCap || 0) : r.mealExemptMode === 'fully_exempt' ? 'Miễn 100%' : 'Tính thuế'}
                              </td>
                              <td className="p-2 text-right font-mono font-bold text-slate-800">
                                {r.uniformExemptMode === 'capped' ? formatVND(r.uniformExemptMonthlyCap || 0) : r.uniformExemptMode === 'fully_exempt' ? 'Miễn 100%' : 'Tính thuế'}
                              </td>
                              <td className="p-2 text-slate-600 max-w-[160px] truncate" title={period.note}>{period.note || '—'}</td>
                              <td className="p-2 text-center">
                                {canEditSettings && (
                                  <div className="flex items-center justify-center gap-1">
                                    <button type="button" onClick={() => handleOpenEditTaxExemptionPeriod(period)} className="p-1 text-blue-600 hover:bg-blue-50 rounded cursor-pointer" title="Chỉnh sửa"><Pencil className="w-3.5 h-3.5" /></button>
                                    <button type="button" onClick={() => handleDeleteTaxExemptionPeriod(period.id)} className="p-1 text-red-500 hover:bg-red-50 rounded cursor-pointer" title="Xóa"><Trash2 className="w-3.5 h-3.5" /></button>
                                  </div>
                                )}
                              </td>
                            </tr>
                          );
                        })
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Tab 3: Insurance Rules (Cơ sở tính BHXH) */}
      {activeTab === 'insurance_rules' && (
        <div className="bg-white p-6 rounded-b-2xl border border-t-0 border-slate-200 shadow-xs space-y-6">
          {insuranceRateOverlaps.hasOverlap && (
            <PeriodOverlapAlert
              title="Phát hiện trùng thời gian trong Cấu hình Tỷ Lệ Đóng BHXH"
              message="Một số giai đoạn áp dụng tỷ lệ BHXH đang bị trùng khoảng thời gian. Vui lòng kiểm tra các dòng được đánh dấu bên dưới:"
              details={insuranceRateOverlaps.pairs.map(p => `${p.first.name || p.first.fromMonth} ↔ ${p.second.name || p.second.fromMonth}: trùng ${p.rangeLabel}`)}
            />
          )}
          <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-2 pb-3 border-b border-slate-200">
            <div>
              <h3 className="text-sm font-bold uppercase text-slate-800 tracking-wider flex items-center gap-2">
                <ShieldCheck className="w-4 h-4 text-emerald-600" />
                <span>Cơ Sở Tính & Tỷ Lệ Trích Đóng Bảo Hiểm Xã Hội (BHXH, BHYT, BHTN, KPCĐ)</span>
              </h3>
              <p className="text-[11px] text-slate-500 mt-0.5">
                Hiển thị tỷ lệ trích đóng hiện hành được lấy từ Cấu Hình Tỷ Lệ Đóng BHXH Theo Từng Thời Điểm (đồng bộ hai chiều lên Google Sheets)
              </p>
            </div>
            <div className="flex items-center gap-2 flex-wrap text-xs">
              <span className="text-[11px] bg-emerald-50 text-emerald-700 px-2.5 py-1 rounded-full font-semibold border border-emerald-200">
                Tháng hiện tại: Tháng {formData.currentMonth}/{formData.currentYear}
              </span>
              <span className="text-[11px] bg-purple-50 text-purple-800 px-2.5 py-1 rounded-full font-bold border border-purple-200">
                Đang áp dụng: {effectiveInsuranceRates.periodName}
              </span>
            </div>
          </div>

          {/* Read-only Current Effective Insurance Rates Grids */}
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-5 text-xs">
            {/* Tỷ lệ NLĐ */}
            <div className="p-4 bg-orange-50/50 rounded-xl border border-orange-200/80 space-y-3">
              <div className="flex items-center justify-between pb-2 border-b border-orange-200">
                <div>
                  <span className="font-bold text-slate-900 block text-xs">1. Tỷ Lệ Trích Đóng Người Lao Động (NLĐ)</span>
                  <span className="text-[11px] text-slate-500">Khấu trừ trực tiếp vào thu nhập của nhân viên</span>
                </div>
                <span className="px-2.5 py-1 bg-red-100 text-red-700 rounded-lg font-mono font-black text-xs">
                  Tổng: {effectiveInsuranceRates.totalEmpRate.toFixed(1).replace(/\.0$/, '')}%
                </span>
              </div>

              <div className="grid grid-cols-3 gap-3">
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">BHXH NLĐ (%)</label>
                  <div className="flex items-center gap-1">
                    <input
                      type="text"
                      readOnly
                      tabIndex={-1}
                      value={effectiveInsuranceRates.socialInsRateEmployee}
                      className="w-full px-2.5 py-1.5 border border-orange-200 rounded-lg font-mono font-bold text-slate-900 bg-orange-100/40 cursor-default focus:outline-none"
                    />
                    <span className="font-bold text-slate-500">%</span>
                  </div>
                  <span className="text-[10px] text-slate-400 mt-0.5 block">Theo giai đoạn T{formData.currentMonth}/{formData.currentYear}</span>
                </div>

                <div>
                  <label className="block font-semibold text-slate-700 mb-1">BHYT NLĐ (%)</label>
                  <div className="flex items-center gap-1">
                    <input
                      type="text"
                      readOnly
                      tabIndex={-1}
                      value={effectiveInsuranceRates.healthInsRateEmployee}
                      className="w-full px-2.5 py-1.5 border border-orange-200 rounded-lg font-mono font-bold text-slate-900 bg-orange-100/40 cursor-default focus:outline-none"
                    />
                    <span className="font-bold text-slate-500">%</span>
                  </div>
                  <span className="text-[10px] text-slate-400 mt-0.5 block">Theo giai đoạn T{formData.currentMonth}/{formData.currentYear}</span>
                </div>

                <div>
                  <label className="block font-semibold text-slate-700 mb-1">BHTN NLĐ (%)</label>
                  <div className="flex items-center gap-1">
                    <input
                      type="text"
                      readOnly
                      tabIndex={-1}
                      value={effectiveInsuranceRates.unemploymentInsRateEmployee}
                      className="w-full px-2.5 py-1.5 border border-orange-200 rounded-lg font-mono font-bold text-slate-900 bg-orange-100/40 cursor-default focus:outline-none"
                    />
                    <span className="font-bold text-slate-500">%</span>
                  </div>
                  <span className="text-[10px] text-slate-400 mt-0.5 block">Theo giai đoạn T{formData.currentMonth}/{formData.currentYear}</span>
                </div>
              </div>
            </div>

            {/* Tỷ lệ NSDLĐ */}
            <div className="p-4 bg-blue-50/50 rounded-xl border border-blue-200/80 space-y-3">
              <div className="flex items-center justify-between pb-2 border-b border-blue-200">
                <div>
                  <span className="font-bold text-slate-900 block text-xs">2. Tỷ Lệ Trích Đóng Doanh Nghiệp (NSDLĐ)</span>
                  <span className="text-[11px] text-slate-500">Chi phí bảo hiểm và kinh phí công đoàn DN chi trả</span>
                </div>
                <span className="px-2.5 py-1 bg-blue-100 text-blue-800 rounded-lg font-mono font-black text-xs">
                  Tổng: {effectiveInsuranceRates.totalErRate.toFixed(1).replace(/\.0$/, '')}%
                </span>
              </div>

              <div className="grid grid-cols-4 gap-2.5">
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">BHXH DN</label>
                  <div className="flex items-center gap-1">
                    <input
                      type="text"
                      readOnly
                      tabIndex={-1}
                      value={effectiveInsuranceRates.socialInsRateEmployer}
                      className="w-full px-2 py-1.5 border border-blue-200 rounded-lg font-mono font-bold text-slate-900 bg-blue-100/40 cursor-default focus:outline-none"
                    />
                    <span className="font-bold text-slate-500 text-[11px]">%</span>
                  </div>
                  <span className="text-[10px] text-slate-400 mt-0.5 block">Hiện hành</span>
                </div>

                <div>
                  <label className="block font-semibold text-slate-700 mb-1">BHYT DN</label>
                  <div className="flex items-center gap-1">
                    <input
                      type="text"
                      readOnly
                      tabIndex={-1}
                      value={effectiveInsuranceRates.healthInsRateEmployer}
                      className="w-full px-2 py-1.5 border border-blue-200 rounded-lg font-mono font-bold text-slate-900 bg-blue-100/40 cursor-default focus:outline-none"
                    />
                    <span className="font-bold text-slate-500 text-[11px]">%</span>
                  </div>
                  <span className="text-[10px] text-slate-400 mt-0.5 block">Hiện hành</span>
                </div>

                <div>
                  <label className="block font-semibold text-slate-700 mb-1">BHTN DN</label>
                  <div className="flex items-center gap-1">
                    <input
                      type="text"
                      readOnly
                      tabIndex={-1}
                      value={effectiveInsuranceRates.unemploymentInsRateEmployer}
                      className="w-full px-2 py-1.5 border border-blue-200 rounded-lg font-mono font-bold text-slate-900 bg-blue-100/40 cursor-default focus:outline-none"
                    />
                    <span className="font-bold text-slate-500 text-[11px]">%</span>
                  </div>
                  <span className="text-[10px] text-slate-400 mt-0.5 block">Hiện hành</span>
                </div>

                <div>
                  <label className="block font-semibold text-slate-700 mb-1">KPCĐ DN</label>
                  <div className="flex items-center gap-1">
                    <input
                      type="text"
                      readOnly
                      tabIndex={-1}
                      value={effectiveInsuranceRates.tradeUnionRateEmployer}
                      className="w-full px-2 py-1.5 border border-blue-200 rounded-lg font-mono font-bold text-slate-900 bg-blue-100/40 cursor-default focus:outline-none"
                    />
                    <span className="font-bold text-slate-500 text-[11px]">%</span>
                  </div>
                  <span className="text-[10px] text-slate-400 mt-0.5 block">Hiện hành</span>
                </div>
              </div>
            </div>
          </div>

          {/* Total Summary Callout */}
          <div className="p-3 bg-emerald-50 rounded-xl border border-emerald-200 flex flex-col sm:flex-row sm:items-center justify-between gap-2 text-xs text-emerald-900">
            <div className="flex items-center gap-2">
              <Sparkles className="w-4 h-4 text-emerald-700 shrink-0" />
              <span>
                <strong>Tổng Tỷ Lệ Toàn Đơn Vị (NLĐ + DN):</strong>{' '}
                {effectiveInsuranceRates.totalRate.toFixed(1).replace(/\.0$/, '')}% quỹ lương đóng bảo hiểm
              </span>
            </div>
            <span className="text-[11px] text-emerald-700 font-semibold italic">
              Nguồn: {effectiveInsuranceRates.periodName} (T{formData.currentMonth}/{formData.currentYear})
            </span>
          </div>

          {/* Giai đoạn áp dụng tỷ lệ đóng BHXH theo từng thời điểm (Từ tháng... đến tháng...) */}
          <div className="p-4 bg-purple-50/50 rounded-xl border border-purple-200/80 space-y-4">
            <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-3 pb-3 border-b border-purple-200">
              <div className="space-y-1">
                <div className="flex items-center gap-2">
                  <CalendarRange className="w-4 h-4 text-purple-700" />
                  <span className="font-bold text-slate-900 text-xs">
                    Cấu Hình Tỷ Lệ Đóng BHXH Theo Từng Thời Điểm (Từ Tháng Đến Tháng)
                  </span>
                  <span className="px-2 py-0.5 bg-purple-100 text-purple-800 rounded-full font-bold text-[10px] border border-purple-300">
                    {(formData.insuranceRatePeriods?.length || 0)} giai đoạn
                  </span>
                </div>
                <p className="text-[11px] text-slate-600">
                  Khi quy định pháp luật hoặc tỷ lệ đóng thay đổi theo từng thời kỳ (ví dụ chính sách hỗ trợ giảm BHTN, điều chỉnh Luật BHXH mới...), hệ thống tự động áp dụng đúng tỷ lệ của từng tháng khi tính <strong>Bảng lương</strong> và <strong>Báo cáo BHXH cả năm</strong>.
                </p>
              </div>

              {canEditSettings && (
                <button
                  type="button"
                  onClick={handleOpenAddPeriod}
                  className="flex items-center gap-1.5 px-3 py-1.5 bg-purple-600 hover:bg-purple-700 text-white font-bold text-xs rounded-lg shadow-xs transition-colors cursor-pointer shrink-0"
                >
                  <Plus className="w-4 h-4" />
                  <span>Thêm Giai Đoạn Mới</span>
                </button>
              )}
            </div>

            {insuranceRateOverlaps.hasOverlap && (
              <PeriodOverlapAlert
                title="Cảnh báo trùng thời gian trong Cấu hình Tỷ Lệ Đóng BHXH"
                message="Có giai đoạn áp dụng tỷ lệ BHXH bị trùng khoảng thời gian (Từ tháng → Đến tháng):"
                details={insuranceRateOverlaps.pairs.map(p => `${p.first.name || p.first.fromMonth} ↔ ${p.second.name || p.second.fromMonth}: trùng ${p.rangeLabel}`)}
              />
            )}

            {/* Table of periods */}
            <div className="overflow-x-auto bg-white rounded-lg border border-purple-200 shadow-2xs">
              <table className="w-full text-xs text-left border-collapse">
                <thead className="bg-purple-100/70 text-purple-950 font-bold border-b border-purple-200 text-[11px]">
                  <tr>
                    <th className="p-2.5">Tên Giai Đoạn / Căn Cứ</th>
                    <th className="p-2.5 text-center min-w-[150px]">Thời Gian Áp Dụng</th>
                    <th className="p-2.5 text-center min-w-[120px] bg-red-50 text-red-950">NLĐ Đóng (%)</th>
                    <th className="p-2.5 text-center min-w-[140px] bg-blue-50 text-blue-950">DN Đóng (%)</th>
                    <th className="p-2.5 text-center min-w-[100px] bg-purple-200/80 font-black">Tổng Nộp (%)</th>
                    <th className="p-2.5">Ghi Chú</th>
                    <th className="p-2.5 text-center w-24">Thao Tác</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-purple-100 text-[11px]">
                  {(!formData.insuranceRatePeriods || formData.insuranceRatePeriods.length === 0) ? (
                    <tr>
                      <td colSpan={7} className="p-6 text-center text-slate-500 italic">
                        Chưa thiết lập giai đoạn riêng lẻ. Hệ thống hiện đang áp dụng tỷ lệ chuẩn chung phía trên cho toàn bộ các tháng.
                      </td>
                    </tr>
                  ) : (
                    formData.insuranceRatePeriods.map((period, idx) => {
                      const empSum = Number(((period.socialInsRateEmployee || 0) + (period.healthInsRateEmployee || 0) + (period.unemploymentInsRateEmployee || 0)).toFixed(2));
                      const erSum = Number(((period.socialInsRateEmployer || 0) + (period.healthInsRateEmployer || 0) + (period.unemploymentInsRateEmployer || 0) + (period.tradeUnionRateEmployer || 0)).toFixed(2));
                      const totalSum = Number((empSum + erSum).toFixed(2));
                      const currentMonthKey = `${formData.currentYear}-${String(formData.currentMonth).padStart(2, '0')}`;
                      const isCurrentActive = (!period.toMonth || currentMonthKey <= period.toMonth) && (currentMonthKey >= period.fromMonth);
                      const isOverlap = insuranceRateOverlaps.overlappingIndices.has(idx);
                      const overlapHints = insuranceRateOverlaps.conflictMessagesByKey.get(period.id || `idx-${idx}`) || [];

                      return (
                        <tr key={period.id} className={isOverlap ? 'bg-amber-50/80 hover:bg-amber-100/70 transition-colors' : 'hover:bg-purple-50/40 transition-colors'}>
                          <td className="p-2.5 font-bold text-slate-900">
                            <div className="flex items-center gap-1.5 flex-wrap">
                              <span>{period.name || 'Giai đoạn áp dụng'}</span>
                              {isCurrentActive && (
                                <span className="px-1.5 py-0.5 rounded text-[9px] font-bold bg-emerald-100 text-emerald-800 border border-emerald-300">
                                  Tháng hiện tại
                                </span>
                              )}
                              {isOverlap && (
                                <span
                                  className="px-1.5 py-0.5 bg-amber-200 text-amber-950 rounded text-[9px] font-bold flex items-center gap-0.5"
                                  title={overlapHints.join(' | ')}
                                >
                                  <AlertTriangle className="w-2.5 h-2.5" />
                                  <span>Trùng thời gian</span>
                                </span>
                              )}
                            </div>
                          </td>
                          <td className="p-2.5 font-mono text-center">
                            <span className="font-bold text-purple-900">{period.fromMonth}</span>
                            <span className="text-slate-400 mx-1">→</span>
                            {period.toMonth ? (
                              <span className="font-bold text-purple-900">{period.toMonth}</span>
                            ) : (
                              <span className="inline-block px-1.5 py-0.5 bg-emerald-50 text-emerald-700 rounded font-semibold text-[10px]">
                                Đang áp dụng
                              </span>
                            )}
                          </td>
                          <td className="p-2.5 text-center bg-red-50/30">
                            <div className="font-black text-red-700 font-mono text-xs">{empSum}%</div>
                            <div className="text-[10px] text-slate-500">
                              BHXH {period.socialInsRateEmployee}% • BHYT {period.healthInsRateEmployee}% • BHTN {period.unemploymentInsRateEmployee}%
                            </div>
                          </td>
                          <td className="p-2.5 text-center bg-blue-50/30">
                            <div className="font-black text-blue-700 font-mono text-xs">{erSum}%</div>
                            <div className="text-[10px] text-slate-500">
                              BHXH {period.socialInsRateEmployer}% • BHYT {period.healthInsRateEmployer}% • BHTN {period.unemploymentInsRateEmployer}% • KPCĐ {period.tradeUnionRateEmployer}%
                            </div>
                          </td>
                          <td className="p-2.5 text-center font-black font-mono text-purple-950 text-xs bg-purple-50/50">
                            {totalSum}%
                          </td>
                          <td className="p-2.5 text-slate-600 max-w-xs truncate" title={period.note}>
                            {period.note || '—'}
                          </td>
                          <td className="p-2.5 text-center">
                            {canEditSettings && (
                              <div className="flex items-center justify-center gap-1">
                                <button
                                  type="button"
                                  onClick={() => handleOpenEditPeriod(period)}
                                  className="p-1 text-blue-600 hover:bg-blue-50 rounded transition-colors cursor-pointer"
                                  title="Chỉnh sửa giai đoạn"
                                >
                                  <Pencil className="w-3.5 h-3.5" />
                                </button>
                                <button
                                  type="button"
                                  onClick={() => handleDeletePeriod(period.id)}
                                  className="p-1 text-red-500 hover:bg-red-50 rounded transition-colors cursor-pointer"
                                  title="Xóa giai đoạn"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                </button>
                              </div>
                            )}
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* Tab 3: Departments (Phân Cấp Cấp 1 -> Cấp 2 -> Cấp 3...) */}
      {activeTab === 'departments' && (
        <div className="bg-white p-6 rounded-b-2xl border border-t-0 border-slate-200 shadow-xs space-y-6">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 pb-3 border-b border-slate-200">
            <div>
              <h3 className="text-sm font-bold text-slate-900">
                Cơ Cấu Danh Mục Phòng Ban Phân Cấp (Khối · Bộ Phận · Tổ / Nhóm)
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                Hỗ trợ nhiều cấp tổ chức (VD: Cấp 1 Khối sản xuất → Cấp 2 Bộ phận máy, Sửa chữa, Vận hành → Cấp 3 Tổ 1, Tổ 2, Tổ 3...). Khi lọc theo cấp trên, hệ thống tự động bao gồm toàn bộ các cấp trực thuộc bên dưới.
              </p>
            </div>
            <div className="text-xs text-slate-500 shrink-0 tabular-nums">
              Tổng: <strong className="text-slate-900">{formData.departments.length}</strong> đơn vị
            </div>
          </div>

          {canEditSettings && (
            <div className="p-4 bg-slate-50 rounded-xl border border-slate-200 text-xs space-y-3">
              <div className="flex items-center justify-between gap-2 flex-wrap">
                <span className="font-bold text-slate-900">
                  Thêm Mới Phòng Ban / Bộ Phận / Tổ
                </span>
                <span className="font-semibold text-emerald-700 tabular-nums">
                  Sẽ tạo ở: Cấp {selectedNewDepLevel}
                </span>
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-6 gap-3">
                <select
                  value={newDep.parentId}
                  onChange={e => setNewDep({ ...newDep, parentId: e.target.value })}
                  className="lg:col-span-2 px-3 py-2 bg-white border border-slate-300 rounded-lg font-medium text-slate-800"
                  title="Chọn đơn vị cấp trên (để trống nếu là Cấp 1)"
                >
                  <option value="">— Không có cấp trên (Cấp 1 - Khối / Phòng gốc) —</option>
                  {depHierarchy.map(item => (
                    <option key={item.department.id} value={item.department.id}>
                      {getDepartmentOptionLabel(item)}
                    </option>
                  ))}
                </select>
                <input
                  type="text"
                  placeholder="Mã đơn vị (vd: KSX, BPM, TO1)"
                  value={newDep.code}
                  onChange={e => setNewDep({ ...newDep, code: e.target.value })}
                  className="px-3 py-2 bg-white border border-slate-300 rounded-lg uppercase font-bold"
                />
                <input
                  ref={newDepNameInputRef}
                  type="text"
                  placeholder="Tên khối / bộ phận / tổ *"
                  value={newDep.name}
                  onChange={e => setNewDep({ ...newDep, name: e.target.value })}
                  className="px-3 py-2 bg-white border border-slate-300 rounded-lg"
                />
                <input
                  type="text"
                  placeholder="Trưởng đơn vị / Tổ trưởng"
                  value={newDep.managerName}
                  onChange={e => setNewDep({ ...newDep, managerName: e.target.value })}
                  className="px-3 py-2 bg-white border border-slate-300 rounded-lg"
                />
                <button
                  type="button"
                  onClick={handleAddDepartment}
                  className="flex items-center justify-center gap-1.5 px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white font-semibold rounded-lg shadow-xs cursor-pointer transition-colors whitespace-nowrap shrink-0"
                >
                  <Plus className="w-4 h-4" />
                  <span>Thêm Đơn Vị</span>
                </button>
              </div>
              <input
                type="text"
                placeholder="Mô tả chức năng / nhiệm vụ (không bắt buộc)"
                value={newDep.description}
                onChange={e => setNewDep({ ...newDep, description: e.target.value })}
                className="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-xs"
              />
            </div>
          )}

          <div className="overflow-x-auto border border-slate-200 rounded-xl">
            <table className="w-full text-xs text-left">
              <thead className="bg-slate-50 text-slate-600 font-semibold border-b border-slate-200">
                <tr>
                  <th className="px-4 py-3 w-20">Cấp</th>
                  <th className="px-4 py-3 w-32">Mã Đơn Vị</th>
                  <th className="px-4 py-3 min-w-[260px]">Tên Phòng Ban / Bộ Phận / Tổ</th>
                  <th className="px-4 py-3">Đơn Vị Cấp Trên</th>
                  <th className="px-4 py-3">Trưởng Đơn Vị</th>
                  <th className="px-4 py-3">Mô Tả Chức Năng</th>
                  <th className="px-4 py-3 text-right min-w-[210px]">Thao Tác</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {depHierarchy.length === 0 ? (
                  <tr>
                    <td colSpan={7} className="px-4 py-10 text-center text-slate-400">
                      Chưa có phòng ban nào trong danh mục. Hãy thêm đơn vị Cấp 1 đầu tiên ở phía trên.
                    </td>
                  </tr>
                ) : (
                  depHierarchy.map(item => {
                    const d = item.department;
                    const isEditing = editingDepId === d.id && editDepData;
                    const invalidParentSet = isEditing
                      ? getInvalidParentIdsForDepartment(formData.departments, d.id)
                      : new Set<string>();

                    return (
                      <tr
                        key={d.id}
                        className={
                          isEditing
                            ? 'bg-amber-50/60'
                            : item.level === 1
                              ? 'bg-slate-50/50 hover:bg-slate-100/60 transition-colors'
                              : 'hover:bg-slate-50 transition-colors'
                        }
                      >
                        <td className="px-4 py-3 whitespace-nowrap tabular-nums">
                          <span
                            className={`font-mono font-bold text-[11px] ${
                              item.level === 1
                                ? 'text-emerald-700'
                                : item.level === 2
                                  ? 'text-blue-700'
                                  : 'text-slate-600'
                            }`}
                          >
                            Cấp {item.level}
                          </span>
                        </td>
                        <td className="px-4 py-3">
                          {isEditing ? (
                            <input
                              type="text"
                              value={editDepData.code}
                              onChange={e => setEditDepData({ ...editDepData, code: e.target.value })}
                              className="w-full px-2.5 py-1.5 border border-amber-300 rounded font-mono font-bold uppercase text-slate-900 bg-white focus:ring-2 focus:ring-amber-500 focus:outline-none"
                              placeholder="Mã PB"
                            />
                          ) : (
                            <span className="font-mono font-bold text-slate-900">{d.code}</span>
                          )}
                        </td>
                        <td className="px-4 py-3">
                          {isEditing ? (
                            <input
                              type="text"
                              value={editDepData.name}
                              onChange={e => setEditDepData({ ...editDepData, name: e.target.value })}
                              className="w-full px-2.5 py-1.5 border border-amber-300 rounded font-semibold text-slate-900 bg-white focus:ring-2 focus:ring-amber-500 focus:outline-none"
                              placeholder="Tên phòng ban / bộ phận / tổ"
                            />
                          ) : (
                            <div
                              style={{ paddingLeft: `${(item.level - 1) * 20}px` }}
                              className="flex flex-col"
                            >
                              <div className="flex items-center gap-1.5">
                                {item.level > 1 && (
                                  <span className="text-slate-400 font-mono select-none" aria-hidden="true">
                                    └─
                                  </span>
                                )}
                                <span
                                  className={
                                    item.level === 1
                                      ? 'font-bold text-slate-900'
                                      : item.level === 2
                                        ? 'font-semibold text-slate-800'
                                        : 'font-medium text-slate-700'
                                  }
                                >
                                  {d.name}
                                </span>
                                {item.childrenCount > 0 && (
                                  <span className="text-[11px] text-slate-400 tabular-nums">
                                    ({item.childrenCount} đơn vị con)
                                  </span>
                                )}
                              </div>
                              {item.level > 1 && (
                                <span className="text-[11px] text-slate-400 pl-5">
                                  {item.pathNames.slice(0, -1).join(' › ')}
                                </span>
                              )}
                            </div>
                          )}
                        </td>
                        <td className="px-4 py-3">
                          {isEditing ? (
                            <select
                              value={editDepData.parentId || ''}
                              onChange={e => setEditDepData({ ...editDepData, parentId: e.target.value })}
                              className="w-full px-2.5 py-1.5 border border-amber-300 rounded bg-white text-slate-800 text-xs focus:ring-2 focus:ring-amber-500 focus:outline-none"
                            >
                              <option value="">— Cấp 1 (Không có cấp trên) —</option>
                              {depHierarchy
                                .filter(cand => !invalidParentSet.has(cand.department.id))
                                .map(cand => (
                                  <option key={cand.department.id} value={cand.department.id}>
                                    {getDepartmentOptionLabel(cand)}
                                  </option>
                                ))}
                            </select>
                          ) : (
                            <span className="text-slate-600">
                              {item.parentName || '—'}
                            </span>
                          )}
                        </td>
                        <td className="px-4 py-3">
                          {isEditing ? (
                            <input
                              type="text"
                              value={editDepData.managerName || ''}
                              onChange={e => setEditDepData({ ...editDepData, managerName: e.target.value })}
                              className="w-full px-2.5 py-1.5 border border-amber-300 rounded text-slate-700 bg-white focus:ring-2 focus:ring-amber-500 focus:outline-none"
                              placeholder="Trưởng đơn vị"
                            />
                          ) : (
                            <span className="text-slate-600">{d.managerName || '-'}</span>
                          )}
                        </td>
                        <td className="px-4 py-3">
                          {isEditing ? (
                            <input
                              type="text"
                              value={editDepData.description || ''}
                              onChange={e => setEditDepData({ ...editDepData, description: e.target.value })}
                              className="w-full px-2.5 py-1.5 border border-amber-300 rounded text-slate-700 bg-white focus:ring-2 focus:ring-amber-500 focus:outline-none"
                              placeholder="Mô tả chức năng"
                            />
                          ) : (
                            <span className="text-slate-500">{d.description || '-'}</span>
                          )}
                        </td>
                        <td className="px-4 py-3 text-right whitespace-nowrap">
                          {canEditSettings && (
                            <div className="flex items-center justify-end gap-1">
                              {isEditing ? (
                                <>
                                  <button
                                    type="button"
                                    onClick={handleSaveEditDepartment}
                                    className="flex items-center gap-1 px-2.5 py-1 bg-emerald-600 hover:bg-emerald-700 text-white rounded font-semibold text-[11px] shadow-xs cursor-pointer transition-colors"
                                    title="Lưu thay đổi"
                                  >
                                    <Check className="w-3.5 h-3.5" />
                                    <span>Lưu</span>
                                  </button>
                                  <button
                                    type="button"
                                    onClick={handleCancelEditDepartment}
                                    className="flex items-center gap-1 px-2.5 py-1 bg-slate-200 hover:bg-slate-300 text-slate-700 rounded font-semibold text-[11px] cursor-pointer transition-colors"
                                    title="Hủy chỉnh sửa"
                                  >
                                    <X className="w-3.5 h-3.5" />
                                    <span>Hủy</span>
                                  </button>
                                </>
                              ) : (
                                <>
                                  <button
                                    type="button"
                                    onClick={() => handleQuickAddChildDepartment(d)}
                                    className="flex items-center gap-1 px-2 py-1 text-emerald-700 hover:bg-emerald-50 rounded font-semibold text-[11px] transition-colors cursor-pointer"
                                    title={`Thêm đơn vị cấp ${item.level + 1} trực thuộc "${d.name}"`}
                                  >
                                    <Plus className="w-3.5 h-3.5" />
                                    <span>Thêm con</span>
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => handleStartEditDepartment(d)}
                                    className="flex items-center gap-1 px-2 py-1 text-blue-600 hover:bg-blue-50 rounded font-semibold text-[11px] transition-colors cursor-pointer"
                                    title="Chỉnh sửa phòng ban"
                                  >
                                    <Pencil className="w-3.5 h-3.5" />
                                    <span>Sửa</span>
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => handleDeleteDepartment(d.id)}
                                    className="flex items-center gap-1 px-2 py-1 text-red-500 hover:bg-red-50 rounded font-semibold text-[11px] transition-colors cursor-pointer"
                                    title="Xóa phòng ban"
                                  >
                                    <Trash2 className="w-3.5 h-3.5" />
                                    <span>Xóa</span>
                                  </button>
                                </>
                              )}
                            </div>
                          )}
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Tab 4: Positions */}
      {activeTab === 'positions' && (
        <div className="bg-white p-6 rounded-b-2xl border border-t-0 border-slate-200 shadow-xs space-y-6">
          {canEditSettings && (
            <div className="p-4 bg-slate-50 rounded-xl border border-slate-200 text-xs space-y-3">
              <span className="font-bold text-slate-900 block">Thêm Mới Chức Vụ / Chức Danh</span>
              <div className="grid grid-cols-1 md:grid-cols-4 gap-3">
                <input
                  type="text"
                  placeholder="Mã chức vụ (vd: GD, TP, DEV)"
                  value={newPos.code}
                  onChange={e => setNewPos({ ...newPos, code: e.target.value })}
                  className="px-3 py-2 border border-slate-300 rounded-lg uppercase font-bold"
                />
                <input
                  type="text"
                  placeholder="Tên chức vụ"
                  value={newPos.name}
                  onChange={e => setNewPos({ ...newPos, name: e.target.value })}
                  className="px-3 py-2 border border-slate-300 rounded-lg"
                />
                <input
                  type="number"
                  placeholder="Phụ cấp trách nhiệm (VNĐ)"
                  value={newPos.responsibilityAllowance}
                  onChange={e => setNewPos({ ...newPos, responsibilityAllowance: Number(e.target.value) })}
                  className="px-3 py-2 border border-slate-300 rounded-lg font-mono"
                />
                <button
                  type="button"
                  onClick={handleAddPosition}
                  className="flex items-center justify-center gap-1.5 px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white font-semibold rounded-lg shadow-xs cursor-pointer transition-colors"
                >
                  <Plus className="w-4 h-4" />
                  <span>Thêm Chức Vụ</span>
                </button>
              </div>
            </div>
          )}

          <div className="overflow-x-auto">
            <table className="w-full text-xs text-left">
              <thead className="bg-slate-50 text-slate-600 font-semibold uppercase border-b border-slate-200">
                <tr>
                  <th className="px-4 py-3">Mã Chức Vụ</th>
                  <th className="px-4 py-3">Tên Chức Vụ</th>
                  <th className="px-4 py-3 text-right">Phụ Cấp Trách Nhiệm Định Mức</th>
                  <th className="px-4 py-3 text-right">Thao Tác</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {formData.positions.map(p => {
                  const isEditing = editingPosId === p.id && editPosData;
                  return (
                    <tr key={p.id} className={isEditing ? "bg-amber-50/60" : "hover:bg-slate-50 transition-colors"}>
                      <td className="px-4 py-3">
                        {isEditing ? (
                          <input
                            type="text"
                            value={editPosData.code}
                            onChange={e => setEditPosData({ ...editPosData, code: e.target.value })}
                            className="w-full px-2.5 py-1.5 border border-amber-300 rounded font-mono font-bold uppercase text-slate-900 bg-white focus:ring-2 focus:ring-amber-500 focus:outline-none"
                            placeholder="Mã CV"
                          />
                        ) : (
                          <span className="font-mono font-bold text-slate-900">{p.code}</span>
                        )}
                      </td>
                      <td className="px-4 py-3">
                        {isEditing ? (
                          <input
                            type="text"
                            value={editPosData.name}
                            onChange={e => setEditPosData({ ...editPosData, name: e.target.value })}
                            className="w-full px-2.5 py-1.5 border border-amber-300 rounded font-semibold text-slate-900 bg-white focus:ring-2 focus:ring-amber-500 focus:outline-none"
                            placeholder="Tên chức vụ"
                          />
                        ) : (
                          <span className="font-semibold text-slate-800">{p.name}</span>
                        )}
                      </td>
                      <td className="px-4 py-3 text-right">
                        {isEditing ? (
                          <input
                            type="number"
                            value={editPosData.responsibilityAllowance}
                            onChange={e => setEditPosData({ ...editPosData, responsibilityAllowance: Number(e.target.value) })}
                            className="w-36 ml-auto px-2.5 py-1.5 border border-amber-300 rounded font-mono font-bold text-right text-emerald-700 bg-white focus:ring-2 focus:ring-amber-500 focus:outline-none"
                          />
                        ) : (
                          <span className="font-mono font-bold text-emerald-700">
                            {formatVND(p.responsibilityAllowance)}
                          </span>
                        )}
                      </td>
                      <td className="px-4 py-3 text-right">
                        {canEditSettings && (
                          <div className="flex items-center justify-end gap-1">
                            {isEditing ? (
                              <>
                                <button
                                  type="button"
                                  onClick={handleSaveEditPosition}
                                  className="flex items-center gap-1 px-2.5 py-1 bg-emerald-600 hover:bg-emerald-700 text-white rounded font-semibold text-[11px] shadow-xs cursor-pointer transition-colors"
                                  title="Lưu thay đổi"
                                >
                                  <Check className="w-3.5 h-3.5" />
                                  <span>Lưu</span>
                                </button>
                                <button
                                  type="button"
                                  onClick={handleCancelEditPosition}
                                  className="flex items-center gap-1 px-2.5 py-1 bg-slate-200 hover:bg-slate-300 text-slate-700 rounded font-semibold text-[11px] cursor-pointer transition-colors"
                                  title="Hủy chỉnh sửa"
                                >
                                  <X className="w-3.5 h-3.5" />
                                  <span>Hủy</span>
                                </button>
                              </>
                            ) : (
                              <>
                                <button
                                  type="button"
                                  onClick={() => handleStartEditPosition(p)}
                                  className="flex items-center gap-1 px-2 py-1 text-blue-600 hover:bg-blue-50 rounded font-semibold text-[11px] transition-colors cursor-pointer"
                                  title="Chỉnh sửa chức vụ"
                                >
                                  <Pencil className="w-3.5 h-3.5" />
                                  <span>Sửa</span>
                                </button>
                                <button
                                  type="button"
                                  onClick={() => handleDeletePosition(p.id)}
                                  className="flex items-center gap-1 px-2 py-1 text-red-500 hover:bg-red-50 rounded font-semibold text-[11px] transition-colors cursor-pointer"
                                  title="Xóa chức vụ"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                  <span>Xóa</span>
                                </button>
                              </>
                            )}
                          </div>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Tab 5: Holidays */}
      {activeTab === 'holidays' && (
        <div className="bg-white p-6 rounded-b-2xl border border-t-0 border-slate-200 shadow-xs space-y-6">
          {/* Notification Alert Banner */}
          {holidayNotice && (
            <div className={`p-4 rounded-xl border flex items-center justify-between gap-3 text-xs animate-in fade-in duration-200 ${
              holidayNotice.type === 'success'
                ? 'bg-emerald-50 border-emerald-300 text-emerald-900'
                : holidayNotice.type === 'error'
                  ? 'bg-rose-50 border-rose-300 text-rose-900'
                  : 'bg-blue-50 border-blue-300 text-blue-900'
            }`}>
              <div className="flex items-center gap-2">
                {holidayNotice.type === 'success' ? (
                  <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
                ) : holidayNotice.type === 'error' ? (
                  <X className="w-4 h-4 text-rose-600 shrink-0" />
                ) : (
                  <Info className="w-4 h-4 text-blue-600 shrink-0" />
                )}
                <span className="font-medium">{holidayNotice.message}</span>
              </div>
              <button
                type="button"
                onClick={() => setHolidayNotice(null)}
                className="text-slate-400 hover:text-slate-600 p-1 cursor-pointer"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            </div>
          )}

          {/* Add Holiday Form */}
          {canEditSettings && (
            <div className="p-4 bg-slate-50 rounded-xl border border-slate-200 text-xs space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <span className="font-bold text-slate-900">Thêm Ngày Nghỉ Lễ Trong Năm</span>
                <button
                  type="button"
                  onClick={() => setShowHolidayDatePicker(prev => !prev)}
                  className={`flex items-center gap-1.5 px-3 py-1.5 rounded-lg font-bold text-xs border transition-colors cursor-pointer ${
                    showHolidayDatePicker
                      ? 'bg-emerald-600 text-white border-emerald-700 shadow-xs'
                      : 'bg-white hover:bg-emerald-50 text-emerald-800 border-emerald-300'
                  }`}
                  title="Hiển thị bộ chọn ngày có Lịch Âm và ghi chú các ngày sự kiện của Việt Nam"
                >
                  <Moon className="w-3.5 h-3.5" />
                  <span>{showHolidayDatePicker ? 'Ẩn Bộ Chọn Ngày (Lịch Âm / Sự Kiện VN)' : 'Hiển Thị Bộ Chọn Ngày (Lịch Âm / Sự Kiện VN)'}</span>
                  {showHolidayDatePicker ? <ChevronUp className="w-3.5 h-3.5" /> : <ChevronDown className="w-3.5 h-3.5" />}
                </button>
              </div>

              <div className="grid grid-cols-1 lg:grid-cols-12 gap-3 items-stretch">
                <div className="lg:col-span-3 flex items-center gap-1.5">
                  <input
                    type="date"
                    value={newHol.date}
                    onChange={e => setNewHol({ ...newHol, date: e.target.value })}
                    className="w-full px-3 py-2 border border-slate-300 rounded-lg bg-white font-mono font-semibold text-slate-900 focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                  />
                  <button
                    type="button"
                    onClick={() => setShowHolidayDatePicker(prev => !prev)}
                    className={`p-2 rounded-lg border shrink-0 transition-colors cursor-pointer ${
                      showHolidayDatePicker
                        ? 'bg-emerald-600 text-white border-emerald-700'
                        : 'bg-white hover:bg-emerald-50 text-emerald-700 border-slate-300'
                    }`}
                    title="Mở bộ chọn ngày Âm lịch & Sự kiện Việt Nam"
                  >
                    <CalendarDays className="w-4 h-4" />
                  </button>
                </div>

                <input
                  type="text"
                  placeholder="Tên ngày nghỉ (vd: Tết Dương Lịch, Giỗ Tổ Hùng Vương...)"
                  value={newHol.name}
                  onChange={e => setNewHol({ ...newHol, name: e.target.value })}
                  className="px-3 py-2 border border-slate-300 rounded-lg lg:col-span-5 bg-white focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                />

                <select
                  value={newHol.isPaid ? 'true' : 'false'}
                  onChange={e => setNewHol({ ...newHol, isPaid: e.target.value === 'true' })}
                  className="px-3 py-2 border border-slate-300 rounded-lg lg:col-span-2 bg-white font-semibold text-slate-800 cursor-pointer"
                >
                  <option value="true">Hưởng 100% Lương</option>
                  <option value="false">Không hưởng lương</option>
                </select>

                <button
                  type="button"
                  onClick={handleAddHoliday}
                  className="lg:col-span-2 flex items-center justify-center gap-1.5 px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white font-semibold rounded-lg shadow-xs cursor-pointer transition-colors"
                >
                  <Plus className="w-4 h-4" />
                  <span>Thêm Ngày Lễ</span>
                </button>
              </div>

              {/* Thông tin Âm lịch & Ghi chú sự kiện Việt Nam cho ngày đang chọn */}
              {newHolLunarInfo && (
                <div className="p-2.5 bg-white rounded-xl border border-slate-200 flex flex-wrap items-center justify-between gap-2 text-[11px]">
                  <div className="flex flex-wrap items-center gap-2">
                    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-slate-100 text-slate-800 font-bold">
                      <Sun className="w-3 h-3 text-amber-500" />
                      <span>{newHolWeekday.label}, {newHol.date}</span>
                    </span>
                    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-emerald-50 text-emerald-800 border border-emerald-200 font-semibold">
                      <Moon className="w-3 h-3 text-emerald-600" />
                      <span>Âm lịch: {formatLunarFull(newHolLunarInfo)}</span>
                    </span>
                    {newHolVietnamEvents.map((ev, i) => (
                      <span
                        key={`${ev.title}-${i}`}
                        className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-md font-semibold border ${
                          ev.category === 'statutory'
                            ? 'bg-rose-50 text-rose-800 border-rose-200'
                            : 'bg-amber-50 text-amber-800 border-amber-200'
                        }`}
                        title={ev.description}
                      >
                        <Sparkles className="w-3 h-3 shrink-0" />
                        <span>{ev.title}</span>
                      </span>
                    ))}
                  </div>

                  {newHolVietnamEvents.length > 0 && newHol.name.trim() !== newHolVietnamEvents[0].title && (
                    <button
                      type="button"
                      onClick={() =>
                        setNewHol(prev => ({
                          ...prev,
                          name: newHolVietnamEvents[0].title,
                          isPaid: newHolVietnamEvents[0].defaultPaid ?? prev.isPaid
                        }))
                      }
                      className="px-2.5 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 border border-emerald-300 rounded-lg font-bold cursor-pointer transition-colors"
                    >
                      Điền tên "{newHolVietnamEvents[0].title}"
                    </button>
                  )}
                </div>
              )}

              {/* Bộ chọn ngày Lịch Âm - Dương & Ghi chú sự kiện Việt Nam */}
              {showHolidayDatePicker && (
                <VietnameseDatePicker
                  selectedDate={newHol.date}
                  existingHolidayDates={existingHolidayDateSet}
                  onSelectDate={(isoDate, suggestedEv) => {
                    setNewHol(prev => ({
                      ...prev,
                      date: isoDate,
                      name: !prev.name.trim() && suggestedEv ? suggestedEv.title : prev.name,
                      isPaid: !prev.name.trim() && suggestedEv && suggestedEv.defaultPaid !== undefined
                        ? suggestedEv.defaultPaid
                        : prev.isPaid
                    }));
                  }}
                  onFillEventName={(eventName, isPaid) => {
                    setNewHol(prev => ({
                      ...prev,
                      name: eventName,
                      isPaid: isPaid ?? prev.isPaid
                    }));
                  }}
                  onClose={() => setShowHolidayDatePicker(false)}
                />
              )}
            </div>
          )}

          {/* Gợi ý Ngày Nghỉ Lễ Trong Năm theo từng năm dương lịch để chọn nhanh */}
          {canEditSettings && (
            <div className="bg-indigo-50/40 rounded-xl border border-indigo-200 overflow-hidden text-xs">
              <div className="p-3.5 bg-gradient-to-r from-indigo-50 to-slate-50 border-b border-indigo-200/80 flex flex-wrap items-center justify-between gap-3">
                <div className="flex items-center gap-2 flex-wrap">
                  <button
                    type="button"
                    onClick={() => setShowSuggestionsPanel(prev => !prev)}
                    className="flex items-center gap-1.5 font-black text-indigo-950 text-sm cursor-pointer"
                  >
                    <Sparkles className="w-4 h-4 text-indigo-600 shrink-0" />
                    <span>Gợi Ý Ngày Nghỉ Lễ Trong Năm Theo Năm Dương Lịch</span>
                    {showSuggestionsPanel ? (
                      <ChevronUp className="w-4 h-4 text-indigo-600" />
                    ) : (
                      <ChevronDown className="w-4 h-4 text-indigo-600" />
                    )}
                  </button>

                  <div className="flex items-center gap-1.5 bg-white px-2.5 py-1 rounded-lg border border-indigo-200">
                    <Calendar className="w-3.5 h-3.5 text-indigo-600" />
                    <span className="font-bold text-slate-600">Năm dương lịch:</span>
                    <select
                      value={suggestionYear}
                      onChange={e => {
                        setSuggestionYear(Number(e.target.value));
                        setSelectedSuggestionIds([]);
                      }}
                      className="font-black text-indigo-900 bg-transparent cursor-pointer focus:outline-none"
                    >
                      {getAvailableYears(suggestionYear).map(y => (
                        <option key={y} value={y}>
                          Năm {y}
                        </option>
                      ))}
                    </select>
                  </div>

                  <div className="flex items-center bg-white border border-indigo-200 rounded-lg p-0.5">
                    <button
                      type="button"
                      onClick={() => setSuggestionFilterMode('all')}
                      className={`px-2.5 py-1 rounded-md text-[11px] font-bold cursor-pointer transition-colors ${
                        suggestionFilterMode === 'all'
                          ? 'bg-indigo-600 text-white'
                          : 'text-slate-600 hover:bg-slate-100'
                      }`}
                    >
                      Tất cả gợi ý
                    </button>
                    <button
                      type="button"
                      onClick={() => setSuggestionFilterMode('statutory')}
                      className={`px-2.5 py-1 rounded-md text-[11px] font-bold cursor-pointer transition-colors ${
                        suggestionFilterMode === 'statutory'
                          ? 'bg-indigo-600 text-white'
                          : 'text-slate-600 hover:bg-slate-100'
                      }`}
                    >
                      Chỉ lễ Luật Lao động
                    </button>
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  {selectedSuggestionIds.length > 0 && (
                    <button
                      type="button"
                      onClick={() => {
                        const picked = yearSuggestedHolidays.filter(s => selectedSuggestionIds.includes(s.id));
                        handleBatchAddSuggestedHolidays(picked, `Chọn nhanh năm ${suggestionYear}`);
                      }}
                      className="flex items-center gap-1.5 px-3 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white font-bold rounded-lg shadow-xs cursor-pointer transition-colors"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      <span>Thêm {selectedSuggestionIds.length} ngày đã chọn</span>
                    </button>
                  )}

                  <button
                    type="button"
                    onClick={() =>
                      handleBatchAddSuggestedHolidays(
                        getSuggestedHolidaysForYear(suggestionYear).filter(i => i.isStatutory),
                        `Nghỉ lễ Luật LĐ năm ${suggestionYear}`
                      )
                    }
                    disabled={statutoryPendingForYear.length === 0}
                    className={`flex items-center gap-1.5 px-3 py-1.5 rounded-lg font-bold shadow-2xs transition-colors ${
                      statutoryPendingForYear.length > 0
                        ? 'bg-indigo-600 hover:bg-indigo-700 text-white cursor-pointer'
                        : 'bg-slate-200 text-slate-500 cursor-not-allowed'
                    }`}
                    title="Tự động thêm toàn bộ các ngày nghỉ lễ hưởng nguyên lương theo Điều 112 BLLĐ của năm đang chọn"
                  >
                    <CheckCircle2 className="w-3.5 h-3.5" />
                    <span>
                      {statutoryPendingForYear.length > 0
                        ? `Chọn Nhanh Tất Cả Lễ Luật LĐ ${suggestionYear} (+${statutoryPendingForYear.length})`
                        : `Đã có đủ lễ Luật LĐ năm ${suggestionYear}`}
                    </span>
                  </button>
                </div>
              </div>

              {showSuggestionsPanel && (
                <div className="overflow-x-auto bg-white">
                  <table className="w-full text-xs text-left">
                    <thead className="bg-slate-50 text-slate-600 uppercase font-semibold border-b border-slate-200 text-[11px]">
                      <tr>
                        <th className="px-3 py-2.5 w-10 text-center">
                          <input
                            type="checkbox"
                            checked={
                              yearSuggestedHolidays.some(s => !existingHolidayDateSet.has(s.date)) &&
                              yearSuggestedHolidays
                                .filter(s => !existingHolidayDateSet.has(s.date))
                                .every(s => selectedSuggestionIds.includes(s.id))
                            }
                            onChange={e => {
                              const addable = yearSuggestedHolidays.filter(s => !existingHolidayDateSet.has(s.date));
                              if (e.target.checked) {
                                setSelectedSuggestionIds(addable.map(s => s.id));
                              } else {
                                setSelectedSuggestionIds([]);
                              }
                            }}
                            className="w-4 h-4 accent-indigo-600 rounded cursor-pointer"
                            title="Chọn tất cả các ngày gợi ý chưa thêm"
                          />
                        </th>
                        <th className="px-3 py-2.5">Ngày Dương Lịch</th>
                        <th className="px-3 py-2.5">Ngày Âm Lịch</th>
                        <th className="px-3 py-2.5">Tên Ngày Nghỉ Lễ / Sự Kiện Việt Nam</th>
                        <th className="px-3 py-2.5 text-center">Phân Loại</th>
                        <th className="px-3 py-2.5 text-right">Chọn Nhanh</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {yearSuggestedHolidays.map(sug => {
                        const alreadyExists = existingHolidayDateSet.has(sug.date);
                        const isChecked = selectedSuggestionIds.includes(sug.id);

                        return (
                          <tr
                            key={sug.id}
                            className={`transition-colors ${
                              alreadyExists
                                ? 'bg-emerald-50/40 text-slate-500'
                                : isChecked
                                ? 'bg-indigo-50/60'
                                : 'hover:bg-slate-50'
                            }`}
                          >
                            <td className="px-3 py-2.5 text-center">
                              <input
                                type="checkbox"
                                disabled={alreadyExists}
                                checked={isChecked}
                                onChange={e => {
                                  if (e.target.checked) {
                                    setSelectedSuggestionIds(prev => [...prev, sug.id]);
                                  } else {
                                    setSelectedSuggestionIds(prev => prev.filter(id => id !== sug.id));
                                  }
                                }}
                                className="w-4 h-4 accent-indigo-600 rounded cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed"
                              />
                            </td>
                            <td className="px-3 py-2.5 whitespace-nowrap">
                              <div className="font-mono font-bold text-slate-900">{sug.date}</div>
                              <div className={`text-[10px] font-semibold ${sug.isWeekend ? 'text-amber-700' : 'text-slate-500'}`}>
                                {sug.weekdayLabel}
                              </div>
                            </td>
                            <td className="px-3 py-2.5 whitespace-nowrap font-mono text-[11px] text-emerald-700 font-semibold">
                              {sug.lunarLabel}
                            </td>
                            <td className="px-3 py-2.5">
                              <div className="font-bold text-slate-800">{sug.name}</div>
                              <div className="text-[11px] text-slate-500 mt-0.5">{sug.note}</div>
                            </td>
                            <td className="px-3 py-2.5 text-center whitespace-nowrap">
                              <span
                                className={`px-2 py-0.5 rounded-md font-bold text-[10px] ${
                                  sug.isStatutory
                                    ? 'bg-rose-100 text-rose-800'
                                    : 'bg-slate-100 text-slate-700'
                                }`}
                              >
                                {sug.isStatutory ? 'Nghỉ lễ Luật LĐ' : 'Tham khảo VN'}
                              </span>
                            </td>
                            <td className="px-3 py-2.5 text-right whitespace-nowrap">
                              {alreadyExists ? (
                                <span className="inline-flex items-center gap-1 px-2 py-1 rounded-md bg-emerald-100 text-emerald-800 font-bold text-[10px]">
                                  <Check className="w-3 h-3" />
                                  <span>Đã có</span>
                                </span>
                              ) : (
                                <div className="inline-flex items-center gap-1.5">
                                  <button
                                    type="button"
                                    onClick={() => {
                                      setNewHol({ date: sug.date, name: sug.name, isPaid: sug.isPaid });
                                      setShowHolidayDatePicker(true);
                                    }}
                                    className="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-md font-semibold text-[11px] cursor-pointer transition-colors"
                                    title="Điền vào ô thêm ngày nghỉ lễ phía trên để xem/sửa trước khi lưu"
                                  >
                                    Điền form
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => handleBatchAddSuggestedHolidays([sug], 'Thêm ngày lễ gợi ý')}
                                    className="px-2.5 py-1 bg-emerald-600 hover:bg-emerald-700 text-white rounded-md font-bold text-[11px] cursor-pointer transition-colors inline-flex items-center gap-1"
                                    title="Thêm ngay vào danh sách ngày nghỉ lễ"
                                  >
                                    <Plus className="w-3 h-3" />
                                    <span>Thêm nhanh</span>
                                  </button>
                                </div>
                              )}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              )}
            </div>
          )}

          {/* Action Toolbar: Sắp xếp theo ngày nghỉ, Kết xuất Excel, Nhập từ Excel */}
          <div className="flex flex-wrap items-center justify-between gap-3 p-3 bg-slate-50/80 border border-slate-200 rounded-xl text-xs">
            <div className="flex items-center gap-2 flex-wrap">
              <span className="font-bold text-slate-700 flex items-center gap-1.5">
                <Calendar className="w-4 h-4 text-emerald-600" />
                <span>Danh Sách Ngày Nghỉ Lễ Tết ({formData.holidays.length} ngày):</span>
              </span>

              {/* Sắp xếp theo ngày nghỉ */}
              <button
                type="button"
                onClick={() => setHolidaySortOrder(prev => prev === 'asc' ? 'desc' : 'asc')}
                className="flex items-center gap-1.5 px-3 py-1.5 bg-white hover:bg-slate-100 text-slate-700 border border-slate-300 rounded-lg font-semibold shadow-2xs transition-colors cursor-pointer"
                title="Thay đổi thứ tự sắp xếp theo ngày nghỉ"
              >
                <ArrowUpDown className="w-3.5 h-3.5 text-blue-600" />
                <span>Sắp xếp ngày: <strong className="text-blue-700">{holidaySortOrder === 'asc' ? 'Tăng dần (từ đầu năm)' : 'Giảm dần (từ cuối năm)'}</strong></span>
                {holidaySortOrder === 'asc' ? (
                  <ArrowUp className="w-3 h-3 text-emerald-600" />
                ) : (
                  <ArrowDown className="w-3 h-3 text-emerald-600" />
                )}
              </button>
            </div>

            {/* Excel Actions: Kết xuất & Nhập từ Excel */}
            <div className="flex items-center gap-2 flex-wrap">
              {/* Hidden file input for Excel import */}
              <input
                type="file"
                ref={holidayFileInputRef}
                onChange={handleImportHolidaysExcel}
                accept=".xlsx,.xls,.csv"
                className="hidden"
              />

              <button
                type="button"
                onClick={handleExportHolidaysExcel}
                className="flex items-center gap-1.5 px-3.5 py-1.5 bg-white hover:bg-emerald-50 text-emerald-800 border border-emerald-300 rounded-lg font-semibold shadow-2xs transition-colors cursor-pointer"
                title="Kết xuất danh sách ngày nghỉ lễ ra file Excel chuẩn"
              >
                <Download className="w-3.5 h-3.5 text-emerald-600" />
                <span>Kết Xuất Excel</span>
              </button>

              {canEditSettings && (
                <button
                  type="button"
                  onClick={() => holidayFileInputRef.current?.click()}
                  className="flex items-center gap-1.5 px-3.5 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg font-bold shadow-xs transition-colors cursor-pointer"
                  title="Nhập danh sách ngày nghỉ lễ từ file Excel (tự động bỏ ngày trùng đã có)"
                >
                  <Upload className="w-3.5 h-3.5" />
                  <span>Nhập Từ Excel</span>
                </button>
              )}
            </div>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full text-xs text-left">
              <thead className="bg-slate-50 text-slate-600 font-semibold uppercase border-b border-slate-200">
                <tr>
                  <th 
                    className="px-4 py-3 cursor-pointer hover:bg-slate-100 transition-colors select-none"
                    onClick={() => setHolidaySortOrder(prev => prev === 'asc' ? 'desc' : 'asc')}
                    title="Bấm để đảo chiều sắp xếp theo ngày nghỉ"
                  >
                    <div className="flex items-center gap-1.5">
                      <span>Ngày Nghỉ (YYYY-MM-DD)</span>
                      {holidaySortOrder === 'asc' ? (
                        <ArrowUp className="w-3.5 h-3.5 text-blue-600 font-bold" />
                      ) : (
                        <ArrowDown className="w-3.5 h-3.5 text-blue-600 font-bold" />
                      )}
                    </div>
                  </th>
                  <th className="px-4 py-3">Tên Ngày Nghỉ Lễ / Tết</th>
                  <th className="px-4 py-3 text-center">Hưởng Nguyên Lương</th>
                  <th className="px-4 py-3 text-right">Thao Tác</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {sortedHolidays.length === 0 ? (
                  <tr>
                    <td colSpan={4} className="px-4 py-8 text-center text-slate-400">
                      Chưa có ngày nghỉ lễ nào trong danh sách. Bạn có thể thêm mới hoặc nhập từ file Excel.
                    </td>
                  </tr>
                ) : (
                  sortedHolidays.map(h => {
                    const isEditing = editingHolId === h.id && editHolData;
                    const rowLunar = getSolar2LunarFromIso(h.date);
                    const rowWeekday = getWeekdayVN(h.date);
                    const rowEvents = getVietnameseEventsForDate(h.date);
                    return (
                      <tr key={h.id} className={isEditing ? "bg-amber-50/60" : "hover:bg-slate-50 transition-colors"}>
                        <td className="px-4 py-3">
                          {isEditing ? (
                            <input
                              type="date"
                              value={editHolData.date}
                              onChange={e => setEditHolData({ ...editHolData, date: e.target.value })}
                              className="px-2.5 py-1.5 border border-amber-300 rounded font-mono font-bold text-slate-900 bg-white focus:ring-2 focus:ring-amber-500 focus:outline-none"
                            />
                          ) : (
                            <div>
                              <span className="font-mono font-bold text-slate-900">{h.date}</span>
                              <div className="flex flex-wrap items-center gap-1.5 mt-0.5 text-[10px]">
                                {rowWeekday.label && (
                                  <span className={`font-semibold ${rowWeekday.isWeekend ? 'text-amber-700' : 'text-slate-500'}`}>
                                    {rowWeekday.label}
                                  </span>
                                )}
                                {rowLunar && (
                                  <span className="font-mono text-emerald-700 bg-emerald-50 border border-emerald-200 px-1.5 py-0.2 rounded font-semibold">
                                    {formatLunarShort(rowLunar)} ÂL
                                  </span>
                                )}
                              </div>
                            </div>
                          )}
                        </td>
                        <td className="px-4 py-3">
                          {isEditing ? (
                            <input
                              type="text"
                              value={editHolData.name}
                              onChange={e => setEditHolData({ ...editHolData, name: e.target.value })}
                              className="w-full px-2.5 py-1.5 border border-amber-300 rounded font-semibold text-slate-900 bg-white focus:ring-2 focus:ring-amber-500 focus:outline-none"
                            />
                          ) : (
                            <div>
                              <span className="font-semibold text-slate-800">{h.name}</span>
                              {rowEvents.length > 0 && (
                                <div className="text-[10px] text-slate-500 mt-0.5">
                                  Sự kiện VN: {rowEvents.map(ev => ev.title).join(' • ')}
                                </div>
                              )}
                            </div>
                          )}
                        </td>
                        <td className="px-4 py-3 text-center">
                          {isEditing ? (
                            <select
                              value={editHolData.isPaid ? 'true' : 'false'}
                              onChange={e => setEditHolData({ ...editHolData, isPaid: e.target.value === 'true' })}
                              className="px-2 py-1.5 border border-amber-300 rounded text-xs font-semibold bg-white"
                            >
                              <option value="true">Hưởng 100% Lương</option>
                              <option value="false">Không hưởng lương</option>
                            </select>
                          ) : (
                            <span className="px-2 py-0.5 bg-emerald-100 text-emerald-800 font-bold rounded text-[11px]">
                              {h.isPaid ? 'Hưởng 100% Lương' : 'Không hưởng lương'}
                            </span>
                          )}
                        </td>
                        <td className="px-4 py-3 text-right">
                          {canEditSettings && (
                            <div className="flex items-center justify-end gap-1">
                              {isEditing ? (
                                <>
                                  <button
                                    type="button"
                                    onClick={handleSaveEditHoliday}
                                    className="flex items-center gap-1 px-2.5 py-1 bg-emerald-600 hover:bg-emerald-700 text-white rounded font-semibold text-[11px] shadow-xs cursor-pointer transition-colors"
                                    title="Lưu thay đổi"
                                  >
                                    <Check className="w-3.5 h-3.5" />
                                    <span>Lưu</span>
                                  </button>
                                  <button
                                    type="button"
                                    onClick={handleCancelEditHoliday}
                                    className="flex items-center gap-1 px-2.5 py-1 bg-slate-200 hover:bg-slate-300 text-slate-700 rounded font-semibold text-[11px] cursor-pointer transition-colors"
                                    title="Hủy chỉnh sửa"
                                  >
                                    <X className="w-3.5 h-3.5" />
                                    <span>Hủy</span>
                                  </button>
                                </>
                              ) : (
                                <>
                                  <button
                                    type="button"
                                    onClick={() => handleStartEditHoliday(h)}
                                    className="flex items-center gap-1 px-2 py-1 text-blue-600 hover:bg-blue-50 rounded font-semibold text-[11px] transition-colors cursor-pointer"
                                    title="Chỉnh sửa ngày lễ"
                                  >
                                    <Pencil className="w-3.5 h-3.5" />
                                    <span>Sửa</span>
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => handleDeleteHoliday(h.id)}
                                    className="flex items-center gap-1 px-2 py-1 text-red-500 hover:bg-red-50 rounded font-semibold text-[11px] transition-colors cursor-pointer"
                                    title="Xóa ngày lễ"
                                  >
                                    <Trash2 className="w-3.5 h-3.5" />
                                    <span>Xóa</span>
                                  </button>
                                </>
                              )}
                            </div>
                          )}
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Edit Tax Brackets Modal */}
      <EditTaxBracketsModal
        key={`settings-tb-${isTaxBracketsModalOpen}-${editingTaxBracketPeriod?.id || 'default'}`}
        isOpen={isTaxBracketsModalOpen}
        onClose={() => {
          setIsTaxBracketsModalOpen(false);
          setEditingTaxBracketPeriod(null);
        }}
        settings={formData}
        payrolls={[]}
        periodConfig={editingTaxBracketPeriod}
        onSavePeriod={handleSaveTaxBracketPeriod}
        onSave={(updatedBrackets) => {
          const updated = {
            ...formData,
            taxBrackets: updatedBrackets
          };
          setFormData(updated);
          onUpdateSettings(updated);
        }}
      />

      {/* Edit Tax Exemption Modal */}
      <EditTaxExemptionModal
        key={`settings-te-${isTaxExemptionModalOpen}-${editingTaxExemptionPeriod?.id || 'default'}`}
        isOpen={isTaxExemptionModalOpen}
        onClose={() => {
          setIsTaxExemptionModalOpen(false);
          setEditingTaxExemptionPeriod(null);
        }}
        settings={formData}
        periodConfig={editingTaxExemptionPeriod}
        onSavePeriod={handleSaveTaxExemptionPeriod}
        onSave={(updatedRules) => {
          const updated = {
            ...formData,
            taxExemptionRules: updatedRules
          };
          setFormData(updated);
          onUpdateSettings(updated);
        }}
      />

      {/* Modal Thêm Mới / Chỉnh Sửa Giai Đoạn Hệ Số OT */}
      {otPeriodModal?.isOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4 backdrop-blur-xs">
          <div className="bg-white rounded-2xl max-w-xl w-full p-6 shadow-2xl border border-slate-200 animate-in fade-in zoom-in-95 duration-150 max-h-[92vh] overflow-y-auto">
            <div className="flex items-center justify-between pb-3 border-b border-slate-100">
              <div className="flex items-center gap-2.5">
                <div className="p-2 bg-emerald-100 text-emerald-700 rounded-xl">
                  <CalendarRange className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="text-base font-bold text-slate-900">
                    {otPeriodModal.id ? 'Chỉnh Sửa Giai Đoạn Hệ Số OT' : 'Thêm Giai Đoạn Hệ Số OT Mới'}
                  </h3>
                  <p className="text-xs text-slate-500">Áp dụng hệ số làm thêm giờ theo từng thời điểm</p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setOtPeriodModal(null)}
                className="p-1.5 text-slate-400 hover:text-slate-600 rounded-lg hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <form onSubmit={handleSaveOtPeriod} className="mt-4 space-y-4 text-xs">
              <div>
                <label className="block font-semibold text-slate-700 mb-1">Tên Giai Đoạn *</label>
                <input
                  type="text"
                  required
                  value={otPeriodModal.name}
                  onChange={e => setOtPeriodModal({ ...otPeriodModal, name: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                />
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 bg-emerald-50/40 p-3.5 rounded-xl border border-emerald-200">
                <div>
                  <label className="block font-bold text-slate-800 mb-1">Từ Tháng *</label>
                  <input
                    type="month"
                    required
                    value={otPeriodModal.fromMonth}
                    onChange={e => {
                      setConfirmOverlapModalKey(null);
                      setPeriodModalError(null);
                      setOtPeriodModal({ ...otPeriodModal, fromMonth: e.target.value });
                    }}
                    className="w-full px-3 py-1.5 border border-slate-300 rounded-lg font-mono bg-white"
                  />
                </div>
                <div>
                  <label className="block font-bold text-slate-800 mb-1">Đến Tháng</label>
                  <input
                    type="month"
                    disabled={otPeriodModal.isOngoing}
                    value={otPeriodModal.toMonth}
                    onChange={e => {
                      setConfirmOverlapModalKey(null);
                      setPeriodModalError(null);
                      setOtPeriodModal({ ...otPeriodModal, toMonth: e.target.value });
                    }}
                    className={`w-full px-3 py-1.5 border border-slate-300 rounded-lg font-mono ${otPeriodModal.isOngoing ? 'bg-slate-100 text-slate-400' : 'bg-white'}`}
                  />
                  <label className="flex items-center gap-1.5 text-[11px] text-slate-700 mt-1.5 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={otPeriodModal.isOngoing}
                      onChange={e => {
                        setConfirmOverlapModalKey(null);
                        setPeriodModalError(null);
                        setOtPeriodModal({ ...otPeriodModal, isOngoing: e.target.checked });
                      }}
                      className="rounded text-emerald-600 cursor-pointer"
                    />
                    <span className="font-semibold text-emerald-900">Đang áp dụng đến nay</span>
                  </label>
                </div>
              </div>

              {periodModalError && (
                <div className="p-2.5 bg-red-50 border border-red-200 text-red-700 rounded-lg font-semibold">
                  {periodModalError}
                </div>
              )}

              {otCandidateOverlaps.hasOverlap && (
                <PeriodOverlapAlert
                  title="Cảnh báo trùng thời gian áp dụng Hệ số OT"
                  message="Khoảng thời gian đang nhập bị trùng với giai đoạn đã cấu hình:"
                  details={otCandidateOverlaps.conflicts.map(c => `${c.itemLabel} (trùng ${c.rangeLabel})`)}
                  showConfirmPrompt={confirmOverlapModalKey === 'ot'}
                  onConfirmSave={commitSaveOtPeriod}
                  onCancelConfirm={() => setConfirmOverlapModalKey(null)}
                />
              )}

              <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Ngày thường (%)</label>
                  <input
                    type="number"
                    step={0.1}
                    value={otPeriodModal.otWeekdayRatePercent}
                    onChange={e => setOtPeriodModal({ ...otPeriodModal, otWeekdayRatePercent: Number(e.target.value) })}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Nghỉ tuần (%)</label>
                  <input
                    type="number"
                    step={0.1}
                    value={otPeriodModal.otWeekendRatePercent}
                    onChange={e => setOtPeriodModal({ ...otPeriodModal, otWeekendRatePercent: Number(e.target.value) })}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Lễ / Tết (%)</label>
                  <input
                    type="number"
                    step={0.1}
                    value={otPeriodModal.otHolidayRatePercent}
                    onChange={e => setOtPeriodModal({ ...otPeriodModal, otHolidayRatePercent: Number(e.target.value) })}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Ban đêm (+%)</label>
                  <input
                    type="number"
                    step={0.1}
                    value={otPeriodModal.otNightBonusRatePercent}
                    onChange={e => setOtPeriodModal({ ...otPeriodModal, otNightBonusRatePercent: Number(e.target.value) })}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold"
                  />
                </div>
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Ghi Chú</label>
                <input
                  type="text"
                  value={otPeriodModal.note}
                  onChange={e => setOtPeriodModal({ ...otPeriodModal, note: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg"
                />
              </div>

              <div className="flex justify-end gap-2 pt-3 border-t border-slate-100">
                <button type="button" onClick={() => setOtPeriodModal(null)} className="px-4 py-2 border border-slate-300 rounded-xl font-semibold text-slate-700 hover:bg-slate-50 cursor-pointer">Hủy Bỏ</button>
                <button type="submit" className="px-5 py-2 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl font-bold flex items-center gap-1.5 cursor-pointer">
                  <Save className="w-4 h-4" />
                  <span>{otPeriodModal.id ? 'Cập Nhật' : 'Lưu Giai Đoạn'}</span>
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Modal Thêm Mới / Chỉnh Sửa Giai Đoạn Giảm Trừ Gia Cảnh */}
      {familyDedPeriodModal?.isOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4 backdrop-blur-xs">
          <div className="bg-white rounded-2xl max-w-xl w-full p-6 shadow-2xl border border-slate-200 animate-in fade-in zoom-in-95 duration-150 max-h-[92vh] overflow-y-auto">
            <div className="flex items-center justify-between pb-3 border-b border-slate-100">
              <div className="flex items-center gap-2.5">
                <div className="p-2 bg-teal-100 text-teal-700 rounded-xl">
                  <CalendarRange className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="text-base font-bold text-slate-900">
                    {familyDedPeriodModal.id ? 'Chỉnh Sửa Giai Đoạn Giảm Trừ Gia Cảnh' : 'Thêm Giai Đoạn Giảm Trừ Gia Cảnh'}
                  </h3>
                  <p className="text-xs text-slate-500">Thiết lập mức giảm trừ bản thân, người phụ thuộc & ăn ca theo thời điểm</p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setFamilyDedPeriodModal(null)}
                className="p-1.5 text-slate-400 hover:text-slate-600 rounded-lg hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <form onSubmit={handleSaveFamilyDedPeriod} className="mt-4 space-y-4 text-xs">
              <div className="flex items-center gap-2 flex-wrap pb-2 border-b border-slate-100">
                <span className="font-semibold text-slate-600 text-[11px]">Mẫu chọn nhanh:</span>
                <button
                  type="button"
                  onClick={() => setFamilyDedPeriodModal(prev => prev ? { ...prev, name: 'Mức giảm trừ mới (15.5tr / 6.2tr)', personalDeduction: 15500000, dependentDeduction: 6200000, monthlyMealFlatRate: 1200000 } : prev)}
                  className="px-2 py-1 bg-teal-50 hover:bg-teal-100 text-teal-800 rounded-lg font-semibold border border-teal-200 cursor-pointer"
                >
                  15.5tr / 6.2tr (Hiện hành)
                </button>
                <button
                  type="button"
                  onClick={() => setFamilyDedPeriodModal(prev => prev ? { ...prev, name: 'NQ 954/2020 (11tr / 4.4tr)', personalDeduction: 11000000, dependentDeduction: 4400000, monthlyMealFlatRate: 730000 } : prev)}
                  className="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-lg font-semibold border border-slate-300 cursor-pointer"
                >
                  11tr / 4.4tr (Trước 2026)
                </button>
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Tên Giai Đoạn *</label>
                <input
                  type="text"
                  required
                  value={familyDedPeriodModal.name}
                  onChange={e => setFamilyDedPeriodModal({ ...familyDedPeriodModal, name: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-teal-500 focus:outline-none"
                />
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 bg-teal-50/40 p-3.5 rounded-xl border border-teal-200">
                <div>
                  <label className="block font-bold text-slate-800 mb-1">Từ Tháng *</label>
                  <input
                    type="month"
                    required
                    value={familyDedPeriodModal.fromMonth}
                    onChange={e => {
                      setConfirmOverlapModalKey(null);
                      setPeriodModalError(null);
                      setFamilyDedPeriodModal({ ...familyDedPeriodModal, fromMonth: e.target.value });
                    }}
                    className="w-full px-3 py-1.5 border border-slate-300 rounded-lg font-mono bg-white"
                  />
                </div>
                <div>
                  <label className="block font-bold text-slate-800 mb-1">Đến Tháng</label>
                  <input
                    type="month"
                    disabled={familyDedPeriodModal.isOngoing}
                    value={familyDedPeriodModal.toMonth}
                    onChange={e => {
                      setConfirmOverlapModalKey(null);
                      setPeriodModalError(null);
                      setFamilyDedPeriodModal({ ...familyDedPeriodModal, toMonth: e.target.value });
                    }}
                    className={`w-full px-3 py-1.5 border border-slate-300 rounded-lg font-mono ${familyDedPeriodModal.isOngoing ? 'bg-slate-100 text-slate-400' : 'bg-white'}`}
                  />
                  <label className="flex items-center gap-1.5 text-[11px] text-slate-700 mt-1.5 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={familyDedPeriodModal.isOngoing}
                      onChange={e => {
                        setConfirmOverlapModalKey(null);
                        setPeriodModalError(null);
                        setFamilyDedPeriodModal({ ...familyDedPeriodModal, isOngoing: e.target.checked });
                      }}
                      className="rounded text-teal-600 cursor-pointer"
                    />
                    <span className="font-semibold text-teal-900">Đang áp dụng đến nay</span>
                  </label>
                </div>
              </div>

              {periodModalError && (
                <div className="p-2.5 bg-red-50 border border-red-200 text-red-700 rounded-lg font-semibold">
                  {periodModalError}
                </div>
              )}

              {familyDedCandidateOverlaps.hasOverlap && (
                <PeriodOverlapAlert
                  title="Cảnh báo trùng thời gian áp dụng Giảm trừ gia cảnh"
                  message="Khoảng thời gian đang nhập bị trùng với giai đoạn đã cấu hình:"
                  details={familyDedCandidateOverlaps.conflicts.map(c => `${c.itemLabel} (trùng ${c.rangeLabel})`)}
                  showConfirmPrompt={confirmOverlapModalKey === 'family'}
                  onConfirmSave={commitSaveFamilyDedPeriod}
                  onCancelConfirm={() => setConfirmOverlapModalKey(null)}
                />
              )}

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Giảm Trừ Bản Thân (VNĐ)</label>
                  <input
                    type="number"
                    step={500000}
                    min={0}
                    value={familyDedPeriodModal.personalDeduction}
                    onChange={e => setFamilyDedPeriodModal({ ...familyDedPeriodModal, personalDeduction: Number(e.target.value) })}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-emerald-700"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Giảm Trừ NPT (VNĐ)</label>
                  <input
                    type="number"
                    step={100000}
                    min={0}
                    value={familyDedPeriodModal.dependentDeduction}
                    onChange={e => setFamilyDedPeriodModal({ ...familyDedPeriodModal, dependentDeduction: Number(e.target.value) })}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-emerald-700"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Ăn Ca Miễn Thuế (VNĐ)</label>
                  <input
                    type="number"
                    step={50000}
                    min={0}
                    value={familyDedPeriodModal.monthlyMealFlatRate}
                    onChange={e => setFamilyDedPeriodModal({ ...familyDedPeriodModal, monthlyMealFlatRate: Number(e.target.value) })}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-amber-700"
                  />
                </div>
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Ghi Chú</label>
                <input
                  type="text"
                  value={familyDedPeriodModal.note}
                  onChange={e => setFamilyDedPeriodModal({ ...familyDedPeriodModal, note: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg"
                />
              </div>

              <div className="flex justify-end gap-2 pt-3 border-t border-slate-100">
                <button type="button" onClick={() => setFamilyDedPeriodModal(null)} className="px-4 py-2 border border-slate-300 rounded-xl font-semibold text-slate-700 hover:bg-slate-50 cursor-pointer">Hủy Bỏ</button>
                <button type="submit" className="px-5 py-2 bg-teal-600 hover:bg-teal-700 text-white rounded-xl font-bold flex items-center gap-1.5 cursor-pointer">
                  <Save className="w-4 h-4" />
                  <span>{familyDedPeriodModal.id ? 'Cập Nhật' : 'Lưu Giai Đoạn'}</span>
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Modal Thêm Mới / Chỉnh Sửa Giai Đoạn Khấu Trừ % Thuế Tại Nguồn */}
      {taxWithholdingPeriodModal?.isOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4 backdrop-blur-xs">
          <div className="bg-white rounded-2xl max-w-xl w-full p-6 shadow-2xl border border-slate-200 animate-in fade-in zoom-in-95 duration-150 max-h-[92vh] overflow-y-auto">
            <div className="flex items-center justify-between pb-3 border-b border-slate-100">
              <div className="flex items-center gap-2.5">
                <div className="p-2 bg-amber-100 text-amber-700 rounded-xl">
                  <CalendarRange className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="text-base font-bold text-slate-900">
                    {taxWithholdingPeriodModal.id ? 'Chỉnh Sửa Giai Đoạn Khấu Trừ Tại Nguồn' : 'Thêm Giai Đoạn Khấu Trừ Tại Nguồn'}
                  </h3>
                  <p className="text-xs text-slate-500">Thiết lập % khấu trừ thuế và ngưỡng chi trả theo từng thời điểm</p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setTaxWithholdingPeriodModal(null)}
                className="p-1.5 text-slate-400 hover:text-slate-600 rounded-lg hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <form onSubmit={handleSaveTaxWithholdingPeriod} className="mt-4 space-y-4 text-xs">
              <div>
                <label className="block font-semibold text-slate-700 mb-1">Tên Giai Đoạn *</label>
                <input
                  type="text"
                  required
                  value={taxWithholdingPeriodModal.name}
                  onChange={e => setTaxWithholdingPeriodModal({ ...taxWithholdingPeriodModal, name: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-amber-500 focus:outline-none"
                />
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 bg-amber-50/40 p-3.5 rounded-xl border border-amber-200">
                <div>
                  <label className="block font-bold text-slate-800 mb-1">Từ Tháng *</label>
                  <input
                    type="month"
                    required
                    value={taxWithholdingPeriodModal.fromMonth}
                    onChange={e => {
                      setConfirmOverlapModalKey(null);
                      setPeriodModalError(null);
                      setTaxWithholdingPeriodModal({ ...taxWithholdingPeriodModal, fromMonth: e.target.value });
                    }}
                    className="w-full px-3 py-1.5 border border-slate-300 rounded-lg font-mono bg-white"
                  />
                </div>
                <div>
                  <label className="block font-bold text-slate-800 mb-1">Đến Tháng</label>
                  <input
                    type="month"
                    disabled={taxWithholdingPeriodModal.isOngoing}
                    value={taxWithholdingPeriodModal.toMonth}
                    onChange={e => {
                      setConfirmOverlapModalKey(null);
                      setPeriodModalError(null);
                      setTaxWithholdingPeriodModal({ ...taxWithholdingPeriodModal, toMonth: e.target.value });
                    }}
                    className={`w-full px-3 py-1.5 border border-slate-300 rounded-lg font-mono ${taxWithholdingPeriodModal.isOngoing ? 'bg-slate-100 text-slate-400' : 'bg-white'}`}
                  />
                  <label className="flex items-center gap-1.5 text-[11px] text-slate-700 mt-1.5 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={taxWithholdingPeriodModal.isOngoing}
                      onChange={e => {
                        setConfirmOverlapModalKey(null);
                        setPeriodModalError(null);
                        setTaxWithholdingPeriodModal({ ...taxWithholdingPeriodModal, isOngoing: e.target.checked });
                      }}
                      className="rounded text-amber-600 cursor-pointer"
                    />
                    <span className="font-semibold text-amber-900">Đang áp dụng đến nay</span>
                  </label>
                </div>
              </div>

              {periodModalError && (
                <div className="p-2.5 bg-red-50 border border-red-200 text-red-700 rounded-lg font-semibold">
                  {periodModalError}
                </div>
              )}

              {taxWithholdingCandidateOverlaps.hasOverlap && (
                <PeriodOverlapAlert
                  title="Cảnh báo trùng thời gian áp dụng Khấu trừ % thuế tại nguồn"
                  message="Khoảng thời gian đang nhập bị trùng với giai đoạn đã cấu hình:"
                  details={taxWithholdingCandidateOverlaps.conflicts.map(c => `${c.itemLabel} (trùng ${c.rangeLabel})`)}
                  showConfirmPrompt={confirmOverlapModalKey === 'withholding'}
                  onConfirmSave={commitSaveTaxWithholdingPeriod}
                  onCancelConfirm={() => setConfirmOverlapModalKey(null)}
                />
              )}

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Khấu Trừ Cư Trú (%)</label>
                  <input
                    type="number"
                    step={0.5}
                    min={0}
                    max={100}
                    value={taxWithholdingPeriodModal.taxWithholdingRateResident}
                    onChange={e => setTaxWithholdingPeriodModal({ ...taxWithholdingPeriodModal, taxWithholdingRateResident: Number(e.target.value) })}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-amber-900"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Ngưỡng Chi Trả (VNĐ)</label>
                  <input
                    type="number"
                    step={500000}
                    min={0}
                    value={taxWithholdingPeriodModal.taxWithholdingThreshold}
                    onChange={e => setTaxWithholdingPeriodModal({ ...taxWithholdingPeriodModal, taxWithholdingThreshold: Number(e.target.value) })}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-amber-900"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Không Cư Trú (%)</label>
                  <input
                    type="number"
                    step={0.5}
                    min={0}
                    max={100}
                    value={taxWithholdingPeriodModal.taxWithholdingRateNonResident}
                    onChange={e => setTaxWithholdingPeriodModal({ ...taxWithholdingPeriodModal, taxWithholdingRateNonResident: Number(e.target.value) })}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-rose-800"
                  />
                </div>
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Ghi Chú</label>
                <input
                  type="text"
                  value={taxWithholdingPeriodModal.note}
                  onChange={e => setTaxWithholdingPeriodModal({ ...taxWithholdingPeriodModal, note: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg"
                />
              </div>

              <div className="flex justify-end gap-2 pt-3 border-t border-slate-100">
                <button type="button" onClick={() => setTaxWithholdingPeriodModal(null)} className="px-4 py-2 border border-slate-300 rounded-xl font-semibold text-slate-700 hover:bg-slate-50 cursor-pointer">Hủy Bỏ</button>
                <button type="submit" className="px-5 py-2 bg-amber-600 hover:bg-amber-700 text-white rounded-xl font-bold flex items-center gap-1.5 cursor-pointer">
                  <Save className="w-4 h-4" />
                  <span>{taxWithholdingPeriodModal.id ? 'Cập Nhật' : 'Lưu Giai Đoạn'}</span>
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Modal Thêm Mới / Chỉnh Sửa Giai Đoạn Đóng BHXH Theo Thời Gian */}
      {isInsurancePeriodModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4 backdrop-blur-xs">
          <div className="bg-white rounded-2xl max-w-2xl w-full p-6 shadow-2xl border border-slate-200 animate-in fade-in zoom-in-95 duration-150 max-h-[92vh] overflow-y-auto">
            {/* Header */}
            <div className="flex items-center justify-between pb-4 border-b border-slate-100">
              <div className="flex items-center gap-2.5">
                <div className="p-2.5 bg-purple-100 text-purple-700 rounded-xl">
                  <CalendarRange className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="text-base font-bold text-slate-900">
                    {periodForm.id ? 'Chỉnh Sửa Giai Đoạn Áp Dụng Tỷ Lệ Đóng BHXH' : 'Thêm Mới Giai Đoạn Áp Dụng Tỷ Lệ Đóng BHXH'}
                  </h3>
                  <p className="text-xs text-slate-500">
                    Căn cứ pháp lý theo từng thời điểm (từ tháng nào đến tháng nào)
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setIsInsurancePeriodModalOpen(false)}
                className="p-1.5 text-slate-400 hover:text-slate-600 rounded-lg hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <form onSubmit={handleSavePeriod} className="mt-5 space-y-4 text-xs">
              {/* Presets */}
              <div className="flex items-center gap-2 flex-wrap pb-3 border-b border-slate-100">
                <span className="font-semibold text-slate-600 text-[11px]">Mẫu chọn nhanh:</span>
                <button
                  type="button"
                  onClick={() => {
                    setPeriodForm(prev => ({
                      ...prev,
                      name: 'Luật BHXH chuẩn (NLĐ 10.5% - DN 23.5%)',
                      socialInsRateEmployee: 8.0,
                      healthInsRateEmployee: 1.5,
                      unemploymentInsRateEmployee: 1.0,
                      socialInsRateEmployer: 17.5,
                      healthInsRateEmployer: 3.0,
                      unemploymentInsRateEmployer: 1.0,
                      tradeUnionRateEmployer: 2.0
                    }));
                  }}
                  className="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-lg font-semibold border border-slate-300 transition-colors cursor-pointer"
                >
                  Chuẩn Luật (10.5% / 23.5%)
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setPeriodForm(prev => ({
                      ...prev,
                      name: 'Hỗ trợ NQ 116 (giảm 1% BHTN DN)',
                      socialInsRateEmployee: 8.0,
                      healthInsRateEmployee: 1.5,
                      unemploymentInsRateEmployee: 1.0,
                      socialInsRateEmployer: 17.5,
                      healthInsRateEmployer: 3.0,
                      unemploymentInsRateEmployer: 0,
                      tradeUnionRateEmployer: 2.0
                    }));
                  }}
                  className="px-2 py-1 bg-amber-50 hover:bg-amber-100 text-amber-800 rounded-lg font-semibold border border-amber-200 transition-colors cursor-pointer"
                >
                  Giảm 1% BHTN DN (0%)
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setPeriodForm(prev => ({
                      ...prev,
                      name: 'Miễn BHTN cả NLĐ và DN',
                      socialInsRateEmployee: 8.0,
                      healthInsRateEmployee: 1.5,
                      unemploymentInsRateEmployee: 0,
                      socialInsRateEmployer: 17.5,
                      healthInsRateEmployer: 3.0,
                      unemploymentInsRateEmployer: 0,
                      tradeUnionRateEmployer: 2.0
                    }));
                  }}
                  className="px-2 py-1 bg-rose-50 hover:bg-rose-100 text-rose-800 rounded-lg font-semibold border border-rose-200 transition-colors cursor-pointer"
                >
                  Miễn BHTN cả 2 bên (0%)
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setPeriodForm(prev => ({
                      ...prev,
                      tradeUnionRateEmployer: 0
                    }));
                  }}
                  className="px-2 py-1 bg-blue-50 hover:bg-blue-100 text-blue-800 rounded-lg font-semibold border border-blue-200 transition-colors cursor-pointer"
                >
                  Chưa có KPCĐ (0%)
                </button>
              </div>

              {/* Tên giai đoạn */}
              <div>
                <label className="block font-semibold text-slate-700 mb-1">
                  Tên Giai Đoạn / Căn Cứ Pháp Lý *
                </label>
                <input
                  type="text"
                  required
                  placeholder="Ví dụ: Luật BHXH 2024 có hiệu lực, Nghị quyết 116/NQ-CP..."
                  value={periodForm.name}
                  onChange={e => setPeriodForm({ ...periodForm, name: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg text-xs focus:ring-2 focus:ring-purple-500 focus:outline-none"
                />
              </div>

              {/* Thời gian áp dụng: Từ tháng -> Đến tháng */}
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 bg-purple-50/40 p-3.5 rounded-xl border border-purple-200">
                <div>
                  <label className="block font-bold text-slate-800 mb-1 flex items-center gap-1.5">
                    <Calendar className="w-4 h-4 text-purple-600" />
                    <span>Từ Tháng (Bắt đầu áp dụng) *</span>
                  </label>
                  <input
                    type="month"
                    required
                    value={periodForm.fromMonth}
                    onChange={e => {
                      setConfirmOverlapModalKey(null);
                      setPeriodModalError(null);
                      setPeriodForm({ ...periodForm, fromMonth: e.target.value });
                    }}
                    className="w-full px-3 py-1.5 border border-slate-300 rounded-lg font-mono text-xs bg-white focus:ring-2 focus:ring-purple-500 focus:outline-none"
                  />
                  <span className="text-[10px] text-slate-500 mt-0.5 block">Định dạng YYYY-MM (Ví dụ: 2026-01)</span>
                </div>

                <div>
                  <label className="block font-bold text-slate-800 mb-1">
                    Đến Tháng (Kết thúc)
                  </label>
                  <input
                    type="month"
                    disabled={periodForm.isOngoing}
                    value={periodForm.toMonth}
                    onChange={e => {
                      setConfirmOverlapModalKey(null);
                      setPeriodModalError(null);
                      setPeriodForm({ ...periodForm, toMonth: e.target.value });
                    }}
                    className={`w-full px-3 py-1.5 border border-slate-300 rounded-lg font-mono text-xs focus:ring-2 focus:ring-purple-500 focus:outline-none ${
                      periodForm.isOngoing ? 'bg-slate-100 text-slate-400 cursor-not-allowed' : 'bg-white'
                    }`}
                  />
                  <label className="flex items-center gap-1.5 text-[11px] text-slate-700 mt-1.5 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={periodForm.isOngoing}
                      onChange={e => {
                        setConfirmOverlapModalKey(null);
                        setPeriodModalError(null);
                        setPeriodForm({ ...periodForm, isOngoing: e.target.checked });
                      }}
                      className="rounded text-purple-600 cursor-pointer"
                    />
                    <span className="font-semibold text-purple-900">Đang áp dụng đến nay (chưa có hạn kết thúc)</span>
                  </label>
                </div>
              </div>

              {periodModalError && (
                <div className="p-2.5 bg-red-50 border border-red-200 text-red-700 rounded-lg font-semibold">
                  {periodModalError}
                </div>
              )}

              {insuranceCandidateOverlaps.hasOverlap && (
                <PeriodOverlapAlert
                  title="Cảnh báo trùng thời gian áp dụng Tỷ lệ đóng BHXH"
                  message="Khoảng thời gian đang nhập bị trùng với giai đoạn đã cấu hình:"
                  details={insuranceCandidateOverlaps.conflicts.map(c => `${c.itemLabel} (trùng ${c.rangeLabel})`)}
                  showConfirmPrompt={confirmOverlapModalKey === 'insurance'}
                  onConfirmSave={commitSaveInsurancePeriod}
                  onCancelConfirm={() => setConfirmOverlapModalKey(null)}
                />
              )}

              {/* Tỷ lệ trích đóng NLĐ */}
              <div className="p-3.5 bg-orange-50/50 rounded-xl border border-orange-200 space-y-2.5">
                <div className="flex items-center justify-between pb-1.5 border-b border-orange-200">
                  <span className="font-bold text-slate-900 text-xs">1. Tỷ Lệ Trích Đóng Người Lao Động (NLĐ)</span>
                  <span className="px-2 py-0.5 bg-red-100 text-red-700 rounded-lg font-mono font-black text-xs">
                    Tổng NLĐ: {((periodForm.socialInsRateEmployee || 0) + (periodForm.healthInsRateEmployee || 0) + (periodForm.unemploymentInsRateEmployee || 0)).toFixed(1).replace(/\.0$/, '')}%
                  </span>
                </div>

                <div className="grid grid-cols-3 gap-3">
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-700 mb-1">BHXH NLĐ (%)</label>
                    <input
                      type="number"
                      step={0.1}
                      min={0}
                      max={100}
                      value={periodForm.socialInsRateEmployee}
                      onChange={e => setPeriodForm({ ...periodForm, socialInsRateEmployee: Math.max(0, Number(e.target.value)) })}
                      className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-slate-900 bg-white"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-700 mb-1">BHYT NLĐ (%)</label>
                    <input
                      type="number"
                      step={0.1}
                      min={0}
                      max={100}
                      value={periodForm.healthInsRateEmployee}
                      onChange={e => setPeriodForm({ ...periodForm, healthInsRateEmployee: Math.max(0, Number(e.target.value)) })}
                      className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-slate-900 bg-white"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-700 mb-1">BHTN NLĐ (%)</label>
                    <input
                      type="number"
                      step={0.1}
                      min={0}
                      max={100}
                      value={periodForm.unemploymentInsRateEmployee}
                      onChange={e => setPeriodForm({ ...periodForm, unemploymentInsRateEmployee: Math.max(0, Number(e.target.value)) })}
                      className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-slate-900 bg-white"
                    />
                  </div>
                </div>
              </div>

              {/* Tỷ lệ trích đóng DN */}
              <div className="p-3.5 bg-blue-50/50 rounded-xl border border-blue-200 space-y-2.5">
                <div className="flex items-center justify-between pb-1.5 border-b border-blue-200">
                  <span className="font-bold text-slate-900 text-xs">2. Tỷ Lệ Trích Đóng Doanh Nghiệp (NSDLĐ)</span>
                  <span className="px-2 py-0.5 bg-blue-100 text-blue-800 rounded-lg font-mono font-black text-xs">
                    Tổng DN: {((periodForm.socialInsRateEmployer || 0) + (periodForm.healthInsRateEmployer || 0) + (periodForm.unemploymentInsRateEmployer || 0) + (periodForm.tradeUnionRateEmployer || 0)).toFixed(1).replace(/\.0$/, '')}%
                  </span>
                </div>

                <div className="grid grid-cols-4 gap-2.5">
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-700 mb-1">BHXH DN (%)</label>
                    <input
                      type="number"
                      step={0.1}
                      min={0}
                      max={100}
                      value={periodForm.socialInsRateEmployer}
                      onChange={e => setPeriodForm({ ...periodForm, socialInsRateEmployer: Math.max(0, Number(e.target.value)) })}
                      className="w-full px-2 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-slate-900 bg-white"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-700 mb-1">BHYT DN (%)</label>
                    <input
                      type="number"
                      step={0.1}
                      min={0}
                      max={100}
                      value={periodForm.healthInsRateEmployer}
                      onChange={e => setPeriodForm({ ...periodForm, healthInsRateEmployer: Math.max(0, Number(e.target.value)) })}
                      className="w-full px-2 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-slate-900 bg-white"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-700 mb-1">BHTN DN (%)</label>
                    <input
                      type="number"
                      step={0.1}
                      min={0}
                      max={100}
                      value={periodForm.unemploymentInsRateEmployer}
                      onChange={e => setPeriodForm({ ...periodForm, unemploymentInsRateEmployer: Math.max(0, Number(e.target.value)) })}
                      className="w-full px-2 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-slate-900 bg-white"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-700 mb-1">KPCĐ DN (%)</label>
                    <input
                      type="number"
                      step={0.1}
                      min={0}
                      max={100}
                      value={periodForm.tradeUnionRateEmployer}
                      onChange={e => setPeriodForm({ ...periodForm, tradeUnionRateEmployer: Math.max(0, Number(e.target.value)) })}
                      className="w-full px-2 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-slate-900 bg-white"
                    />
                  </div>
                </div>
              </div>

              {/* Ghi chú */}
              <div>
                <label className="block font-semibold text-slate-700 mb-1">
                  Ghi Chú / Số Hiệu Văn Bản Hướng Dẫn
                </label>
                <input
                  type="text"
                  placeholder="Ví dụ: Theo Nghị định số... hoặc Quyết định của HĐQT..."
                  value={periodForm.note}
                  onChange={e => setPeriodForm({ ...periodForm, note: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg text-xs bg-white"
                />
              </div>

              {/* Total Callout */}
              <div className="p-3 bg-purple-50 rounded-xl border border-purple-200 flex items-center justify-between text-xs">
                <span className="font-bold text-purple-900">
                  Tổng Nộp Toàn Đơn Vị Trong Giai Đoạn Này:
                </span>
                <span className="font-mono font-black text-purple-950 text-sm">
                  {((periodForm.socialInsRateEmployee || 0) + (periodForm.healthInsRateEmployee || 0) + (periodForm.unemploymentInsRateEmployee || 0) + (periodForm.socialInsRateEmployer || 0) + (periodForm.healthInsRateEmployer || 0) + (periodForm.unemploymentInsRateEmployer || 0) + (periodForm.tradeUnionRateEmployer || 0)).toFixed(1).replace(/\.0$/, '')}%
                </span>
              </div>

              {/* Buttons */}
              <div className="flex items-center justify-end gap-3 pt-3 border-t border-slate-100">
                <button
                  type="button"
                  onClick={() => setIsInsurancePeriodModalOpen(false)}
                  className="px-4 py-2 border border-slate-300 hover:bg-slate-50 text-slate-700 font-semibold rounded-xl transition-colors cursor-pointer"
                >
                  Hủy Bỏ
                </button>
                <button
                  type="submit"
                  className="flex items-center gap-1.5 px-5 py-2 bg-purple-600 hover:bg-purple-700 text-white font-bold rounded-xl shadow-xs transition-colors cursor-pointer"
                >
                  <Save className="w-4 h-4" />
                  <span>{periodForm.id ? 'Cập Nhật Giai Đoạn' : 'Lưu Giai Đoạn Mới'}</span>
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* MODAL CẢNH BÁO ĐỎ: SAI THÔNG TIN PHÁP NHÂN TRƯỚC KHI LƯU CẤU HÌNH */}
      {showLegalMismatchSaveModal && (
        <div className="fixed inset-0 z-70 flex items-center justify-center bg-black/60 p-4 backdrop-blur-2xs">
          <div className="bg-white rounded-2xl shadow-2xl max-w-lg w-full p-6 space-y-4 border-2 border-red-500 animate-in fade-in zoom-in-95 duration-150">
            <div className="flex items-start gap-3">
              <div className="p-3 bg-red-100 text-red-600 rounded-xl shrink-0">
                <AlertOctagon className="w-8 h-8 animate-pulse" />
              </div>
              <div className="space-y-1">
                <h3 className="font-black text-slate-900 text-base leading-snug">
                  CẢNH BÁO: SAI THÔNG TIN ĐƠN VỊ / MÃ SỐ THUẾ!
                </h3>
                <p className="text-xs font-semibold text-red-600">
                  Thông tin pháp nhân khác với file Google Sheets đang kết nối
                </p>
              </div>
            </div>

            <div className="p-4 bg-red-50/80 rounded-xl border border-red-200 text-xs text-red-900 space-y-3">
              <p className="leading-relaxed">
                Thông tin pháp nhân bạn đang chuẩn bị lưu khác với thông tin ghi nhận trên file Google Sheets đang kết nối (<strong>{sheetLegalInfo?.title || 'Google Spreadsheet'}</strong>):
              </p>

              <div className="grid grid-cols-2 gap-3 p-3 bg-white rounded-xl border border-red-100 shadow-2xs">
                <div className="space-y-1">
                  <div className="text-[10px] font-bold text-slate-500 uppercase tracking-wider">Cấu hình chuẩn bị lưu:</div>
                  <div className={`font-bold truncate ${legalMismatch.nameMismatch ? 'text-red-700' : 'text-slate-800'}`}>
                    {formData.companyName || '(Trống)'}
                  </div>
                  <div className={`font-mono text-[11px] ${legalMismatch.taxMismatch ? 'text-red-700 font-bold' : 'text-slate-600'}`}>
                    MST: {formData.taxCode || '(Trống)'}
                  </div>
                </div>

                <div className="space-y-1 border-l border-red-100 pl-3">
                  <div className="text-[10px] font-bold text-red-600 uppercase tracking-wider">File Google Sheets:</div>
                  <div className="font-bold text-red-900 truncate">
                    {sheetLegalInfo?.companyName || '(Không tìm thấy)'}
                  </div>
                  <div className="font-mono text-red-800 text-[11px] font-bold">
                    MST: {sheetLegalInfo?.taxCode || '(Không tìm thấy)'}
                  </div>
                </div>
              </div>

              {sheetLegalInfo && (
                <button
                  type="button"
                  onClick={handleSyncLegalInfoFromSheet}
                  className="w-full py-2 px-3 bg-white border border-red-300 hover:bg-red-100 text-red-800 font-bold rounded-lg text-xs transition-colors flex items-center justify-center gap-1.5 cursor-pointer"
                >
                  <RotateCcw className="w-3.5 h-3.5 text-red-600" />
                  <span>Cập nhật nhanh thông tin theo Google Sheets rồi lưu</span>
                </button>
              )}

              <p className="text-xs font-bold text-red-700 pt-1 text-center">
                Sai thông tin đơn vị / MST. Bạn có tiếp tục lưu (cập nhật thông tin cấu hình) hay không?
              </p>
            </div>

            <div className="flex justify-end gap-3 pt-2">
              <button
                type="button"
                onClick={() => setShowLegalMismatchSaveModal(false)}
                className="px-4 py-2.5 text-xs font-bold text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-xl transition-colors cursor-pointer"
              >
                Hủy bỏ (Kiểm tra lại)
              </button>
              <button
                type="button"
                onClick={handleConfirmSaveWithMismatch}
                className="px-4 py-2.5 text-xs font-bold text-white bg-red-600 hover:bg-red-700 rounded-xl shadow-md hover:shadow-lg transition-all flex items-center gap-2 cursor-pointer"
              >
                <Save className="w-3.5 h-3.5" />
                <span>Tiếp tục lưu (Cập nhật cấu hình)</span>
              </button>
            </div>
          </div>
        </div>
      )}

      <ConfirmModal
        isOpen={deleteConfirmModal.isOpen}
        title={deleteConfirmModal.title}
        message={deleteConfirmModal.message}
        onConfirm={deleteConfirmModal.onConfirm}
        onCancel={() => setDeleteConfirmModal(prev => ({ ...prev, isOpen: false }))}
      />
    </div>
  );
};
