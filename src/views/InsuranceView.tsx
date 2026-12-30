import React, { useState, useMemo, useEffect } from 'react';
import { 
  ShieldCheck, 
  Download, 
  Edit2, 
  Check, 
  X, 
  SlidersHorizontal, 
  Info, 
  CheckCircle2,
  Sparkles,
  Save,
  Calendar,
  History,
  Clock,
  Plus,
  Trash2,
  ArrowRight,
  TrendingUp,
  Printer,
  AlertTriangle,
  Search,
  Filter,
  Layers,
  DollarSign,
  Users,
  Building2,
  ChevronRight,
  CalendarRange,
  ArrowUpDown,
  ArrowUp,
  ArrowDown,
  ChevronUp,
  ChevronDown,
  MoveVertical,
  UserX
} from 'lucide-react';
import {
  buildDepartmentHierarchy,
  getDepartmentDescendantIdSet,
  getDepartmentOptionLabel
} from '../utils/departmentHelper';
import { InsuranceRecord, Employee, SystemSettings, InsuranceSalaryHistory, InsuranceRatePeriod } from '../types';
import {
  formatVND,
  isEmployeeActiveInMonth,
  getEffectiveWorkRecordForMonth,
  getInsuranceRatesForMonth,
  getAvailableYears,
  getEffectiveInsuranceSalaryForMonth,
  normalizeToMonthKey,
  findPeriodOverlaps,
  findCandidatePeriodOverlaps,
  PeriodOverlapAnalysis
} from '../utils/payrollCalculator';
import * as XLSX from 'xlsx';
import { useAuthRole } from '../context/AuthRoleContext';
import { PrintInsuranceModal } from '../components/PrintInsuranceModal';
import { PrintAnnualInsuranceModal, AnnualEmployeeInsuranceData } from '../components/PrintAnnualInsuranceModal';
import { exportAnnualInsuranceToExcel } from '../utils/excelHelper';
import { PeriodOverlapAlert } from '../components/PeriodOverlapAlert';
import { BulkInsuranceModal } from '../components/BulkInsuranceModal';

interface InsuranceViewProps {
  insurances: InsuranceRecord[];
  employees: Employee[];
  settings: SystemSettings;
  onUpdateInsurance: (updated: InsuranceRecord) => void;
  onBatchUpdateInsurances?: (updatedList: InsuranceRecord[], summaryDetail?: string) => void;
  onUpdateSettings?: (newSettings: SystemSettings) => void;
  onReorderEmployees?: (newEmployees: Employee[]) => void;
  onNavigateToInsuranceSettings?: () => void;
}

export const InsuranceView: React.FC<InsuranceViewProps> = ({
  insurances,
  employees,
  settings,
  onUpdateInsurance,
  onBatchUpdateInsurances,
  onUpdateSettings,
  onReorderEmployees,
  onNavigateToInsuranceSettings
}) => {
  const { canEditEmployees, canExportData, canEditSettings } = useAuthRole();
  const [activeTab, setActiveTab] = useState<'monthly' | 'annual'>('monthly');
  const [selectedYear, setSelectedYear] = useState<number>(settings.currentYear || 2026);
  const [selectedMonth, setSelectedMonth] = useState<number>(() => settings.currentMonth || 1);
  const [searchTerm, setSearchTerm] = useState('');
  const [filterDepartment, setFilterDepartment] = useState('all');
  const [filterWorkStatus, setFilterWorkStatus] = useState<'all' | 'active' | 'resigned'>('all');
  const [annualViewMode, setAnnualViewMode] = useState<'12_months' | 'salary_12_months' | 'funds_breakdown'>('12_months');
  const [selectedEmpIds, setSelectedEmpIds] = useState<Set<string>>(new Set());
  const [isBulkInsuranceOpen, setIsBulkInsuranceOpen] = useState(false);
  const [bulkNotice, setBulkNotice] = useState<string | null>(null);

  // Sắp xếp bảo hiểm xã hội
  type InsuranceSortField = 'none' | 'employeeCode' | 'idCardNumber' | 'fullName' | 'department' | 'position';
  const [sortField, setSortField] = useState<InsuranceSortField>('none');
  const [sortDirection, setSortDirection] = useState<'asc' | 'desc'>('asc');

  const handleToggleSort = (field: InsuranceSortField) => {
    if (sortField === field) {
      if (sortDirection === 'asc') setSortDirection('desc');
      else {
        setSortField('none');
        setSortDirection('asc');
      }
    } else {
      setSortField(field);
      setSortDirection('asc');
    }
  };

  // Thay đổi vị trí nhân viên trong bảo hiểm xã hội
  const handleMoveEmployee = (empId: string, direction: 'up' | 'down') => {
    const currentIndex = employees.findIndex(e => e.id === empId);
    if (currentIndex === -1) return;
    const targetIndex = direction === 'up' ? currentIndex - 1 : currentIndex + 1;
    if (targetIndex < 0 || targetIndex >= employees.length) return;

    const newEmployees = [...employees];
    const [moved] = newEmployees.splice(currentIndex, 1);
    newEmployees.splice(targetIndex, 0, moved);

    setSortField('none');
    onReorderEmployees?.(newEmployees);
  };

  const handleSaveCurrentSortAsDefault = (sortedList: Employee[]) => {
    if (onReorderEmployees) {
      onReorderEmployees(sortedList);
      setSortField('none');
    }
  };
  const [isPrintModalOpen, setIsPrintModalOpen] = useState(false);
  const [isAnnualPrintModalOpen, setIsAnnualPrintModalOpen] = useState(false);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editValues, setEditValues] = useState<{ 
    isParticipating: boolean; 
    insuranceSalary: number; 
    startDate: string;
    customSocialRate?: number;
    customHealthRate?: number;
    customUnempRate?: number;
    useCustomRates: boolean;
    note: string 
  }>({
    isParticipating: true,
    insuranceSalary: 0,
    startDate: '',
    useCustomRates: false,
    note: ''
  });

  // Modal quản lý quá trình mức đóng BHXH từng thời gian cụ thể
  const [historyTarget, setHistoryTarget] = useState<{
    employee: Employee;
    insurance: InsuranceRecord;
  } | null>(null);

  const [historyStartDate, setHistoryStartDate] = useState('');
  const [historyForm, setHistoryForm] = useState<{
    editingId: string | null;
    fromMonth: string;
    toMonth: string;
    isOngoing: boolean;
    salary: number;
    note: string;
  }>({
    editingId: null,
    fromMonth: new Date().toISOString().slice(0, 7),
    toMonth: '',
    isOngoing: true,
    salary: 10000000,
    note: ''
  });
  const [historySuccessMsg, setHistorySuccessMsg] = useState<string | null>(null);
  const [historyErrorMsg, setHistoryErrorMsg] = useState<string | null>(null);
  const [confirmInsuranceHistoryOverlap, setConfirmInsuranceHistoryOverlap] = useState(false);
  const [deleteHistoryModal, setDeleteHistoryModal] = useState<{
    isOpen: boolean;
    itemId: string | null;
    itemIndex: number | null;
    periodLabel: string;
  }>({
    isOpen: false,
    itemId: null,
    itemIndex: null,
    periodLabel: ''
  });

  // Phát hiện trùng thời gian trong Quá trình đóng BHXH của từng nhân viên
  const insuranceOverlapMap = useMemo(() => {
    const map = new Map<string, PeriodOverlapAnalysis<InsuranceSalaryHistory>>();
    insurances.forEach(ins => {
      if (ins.history && ins.history.length >= 2) {
        const analysis = findPeriodOverlaps(
          ins.history,
          h => `${normalizeToMonthKey(h.fromMonth) || h.fromMonth} → ${h.toMonth ? (normalizeToMonthKey(h.toMonth) || h.toMonth) : 'Nay'}`
        );
        if (analysis.hasOverlap) {
          map.set(ins.employeeId, analysis);
        }
      }
    });
    return map;
  }, [insurances]);

  const employeesWithOverlappingInsuranceHistory = useMemo(
    () => employees.filter(e => insuranceOverlapMap.has(e.id)),
    [employees, insuranceOverlapMap]
  );

  const historyTargetOverlaps = useMemo(
    () =>
      findPeriodOverlaps(
        historyTarget?.insurance.history,
        h => `${normalizeToMonthKey(h.fromMonth) || h.fromMonth} → ${h.toMonth ? (normalizeToMonthKey(h.toMonth) || h.toMonth) : 'Nay'}`
      ),
    [historyTarget?.insurance.history]
  );

  const historyCandidateOverlaps = useMemo(() => {
    if (!historyTarget) return { hasOverlap: false, conflicts: [], summaryMessage: '' };
    return findCandidatePeriodOverlaps(
      historyTarget.insurance.history,
      {
        id: historyForm.editingId,
        fromMonth: historyForm.fromMonth,
        toMonth: historyForm.toMonth,
        isOngoing: historyForm.isOngoing
      },
      h => `${normalizeToMonthKey(h.fromMonth) || h.fromMonth} → ${h.toMonth ? (normalizeToMonthKey(h.toMonth) || h.toMonth) : 'Nay'}`
    );
  }, [historyTarget, historyForm.editingId, historyForm.fromMonth, historyForm.toMonth, historyForm.isOngoing]);

  useEffect(() => {
    if (historyTarget) {
      const freshIns = insurances.find(i => i.id === historyTarget.insurance.id);
      const freshEmp = employees.find(e => e.id === historyTarget.employee.id);
      if (freshIns && (freshIns !== historyTarget.insurance || freshEmp !== historyTarget.employee)) {
        setHistoryTarget({
          employee: freshEmp || historyTarget.employee,
          insurance: freshIns
        });
      }
    }
  }, [insurances, employees]);

  // Modal chỉnh sửa tỷ lệ đóng toàn công ty
  const [isRateModalOpen, setIsRateModalOpen] = useState(false);
  const [rateForm, setRateForm] = useState({
    socialInsRateEmployee: settings.socialInsRateEmployee,
    healthInsRateEmployee: settings.healthInsRateEmployee,
    unemploymentInsRateEmployee: settings.unemploymentInsRateEmployee,
    socialInsRateEmployer: settings.socialInsRateEmployer,
    healthInsRateEmployer: settings.healthInsRateEmployer,
    unemploymentInsRateEmployer: settings.unemploymentInsRateEmployer,
    tradeUnionRateEmployer: settings.tradeUnionRateEmployer,
  });

  const depMap = new Map(settings.departments.map(d => [d.id, d.name]));
  const posMap = new Map(settings.positions.map(p => [p.id, p.name]));

  // Tập hợp các số CCCD bị trùng lặp
  const duplicateIdCards = useMemo(() => {
    const counts = new Map<string, number>();
    employees.forEach(e => {
      const cccd = (e.idCardNumber || '').trim();
      if (cccd) counts.set(cccd, (counts.get(cccd) || 0) + 1);
    });
    const dupSet = new Set<string>();
    counts.forEach((cnt, cccd) => {
      if (cnt > 1) dupSet.add(cccd);
    });
    return dupSet;
  }, [employees]);

  // Dữ liệu đóng BHXH cả năm (12 tháng) cho từng nhân viên
  const annualInsuranceData: AnnualEmployeeInsuranceData[] = useMemo(() => {
    return employees.map(emp => {
      const ins = insurances.find(i => i.employeeId === emp.id) || null;
      const depName = depMap.get(emp.departmentId) || '';
      const posName = posMap.get(emp.positionId) || '';
      
      const isParticipating = ins ? ins.isParticipating : true;

      const monthlySalary: { [month: number]: number } = {};
      const monthlyEmpTotal: { [month: number]: number } = {};
      const monthlyErTotal: { [month: number]: number } = {};
      const monthlyGrandTotal: { [month: number]: number } = {};

      let totalInsuranceSalaryYear = 0;
      let totalSocEmpYear = 0;
      let totalMedEmpYear = 0;
      let totalUnempEmpYear = 0;
      let totalEmpYear = 0;

      let totalSocErYear = 0;
      let totalMedErYear = 0;
      let totalUnempErYear = 0;
      let totalUnionErYear = 0;
      let totalErYear = 0;

      let totalContributionYear = 0;
      let activeMonthsCount = 0;

      for (let m = 1; m <= 12; m++) {
        const isActive = isEmployeeActiveInMonth(emp, m, selectedYear);
        const { salary: mSalary, isParticipating: participatesThisMonth } = getEffectiveInsuranceSalaryForMonth(
          ins || undefined,
          emp,
          m,
          selectedYear
        );

        if (isActive && isParticipating && participatesThisMonth && mSalary > 0) {
          activeMonthsCount++;

          // Lấy tỷ lệ trích đóng BHXH chuẩn có hiệu lực cho tháng m của năm được chọn (theo từng thời điểm)
          const monthRates = getInsuranceRatesForMonth(settings, selectedYear, m);

          const mSocEmpRate = (ins?.customSocialRate !== undefined ? ins.customSocialRate : monthRates.socialInsRateEmployee) / 100;
          const mHeaEmpRate = (ins?.customHealthRate !== undefined ? ins.customHealthRate : monthRates.healthInsRateEmployee) / 100;
          const mUneEmpRate = (ins?.customUnempRate !== undefined ? ins.customUnempRate : monthRates.unemploymentInsRateEmployee) / 100;

          const mSocErRate = monthRates.socialInsRateEmployer / 100;
          const mHeaErRate = monthRates.healthInsRateEmployer / 100;
          const mUneErRate = monthRates.unemploymentInsRateEmployer / 100;
          const mUnionErRate = monthRates.tradeUnionRateEmployer / 100;

          const mEmpSoc = Math.round(mSalary * mSocEmpRate);
          const mEmpMed = Math.round(mSalary * mHeaEmpRate);
          const mEmpUne = Math.round(mSalary * mUneEmpRate);
          const mEmpTot = mEmpSoc + mEmpMed + mEmpUne;

          const mErSoc = Math.round(mSalary * mSocErRate);
          const mErMed = Math.round(mSalary * mHeaErRate);
          const mErUne = Math.round(mSalary * mUneErRate);
          const mErUni = Math.round(mSalary * mUnionErRate);
          const mErTot = mErSoc + mErMed + mErUne + mErUni;

          const mGrandTot = mEmpTot + mErTot;

          monthlySalary[m] = mSalary;
          monthlyEmpTotal[m] = mEmpTot;
          monthlyErTotal[m] = mErTot;
          monthlyGrandTotal[m] = mGrandTot;

          totalInsuranceSalaryYear += mSalary;
          totalSocEmpYear += mEmpSoc;
          totalMedEmpYear += mEmpMed;
          totalUnempEmpYear += mEmpUne;
          totalEmpYear += mEmpTot;

          totalSocErYear += mErSoc;
          totalMedErYear += mErMed;
          totalUnempErYear += mErUne;
          totalUnionErYear += mErUni;
          totalErYear += mErTot;

          totalContributionYear += mGrandTot;
        } else {
          monthlySalary[m] = 0;
          monthlyEmpTotal[m] = 0;
          monthlyErTotal[m] = 0;
          monthlyGrandTotal[m] = 0;
        }
      }

      const avgMonthlyContribution = activeMonthsCount > 0 ? (totalContributionYear / activeMonthsCount) : 0;

      return {
        employee: emp,
        insurance: ins,
        departmentName: depName,
        positionName: posName,
        isParticipatingYear: activeMonthsCount > 0,
        activeMonthsCount,
        monthlySalary,
        monthlyEmpTotal,
        monthlyErTotal,
        monthlyGrandTotal,
        totalInsuranceSalaryYear,
        totalSocEmpYear,
        totalMedEmpYear,
        totalUnempEmpYear,
        totalEmpYear,
        totalSocErYear,
        totalMedErYear,
        totalUnempErYear,
        totalUnionErYear,
        totalErYear,
        totalContributionYear,
        avgMonthlyContribution,
      };
    });
  }, [employees, insurances, settings, selectedYear, depMap, posMap]);

  const filterDeptIdSet = useMemo(
    () => (filterDepartment === 'all' ? null : getDepartmentDescendantIdSet(settings.departments, filterDepartment)),
    [settings.departments, filterDepartment]
  );

  const isEmployeeResignedForSelectedMonth = (emp: Employee) => {
    if (emp.workStatus === 'resigned') return true;
    const effWork = getEffectiveWorkRecordForMonth(emp, selectedYear, selectedMonth);
    return effWork.matchedWorkHistory && effWork.workStatus === 'resigned';
  };

  const resignedEmployeesCount = useMemo(
    () => employees.filter(e => e.workStatus === 'resigned').length,
    [employees]
  );

  // Bộ lọc và sắp xếp danh sách nhân viên tháng
  const filteredEmployees = useMemo(() => {
    const base = employees.filter(emp => {
      const matchDep = !filterDeptIdSet || filterDeptIdSet.has(emp.departmentId);
      const isResigned = isEmployeeResignedForSelectedMonth(emp);
      const matchStatus =
        filterWorkStatus === 'all' ||
        (filterWorkStatus === 'resigned' ? isResigned : !isResigned);
      const q = searchTerm.toLowerCase().trim();
      const matchSearch = !q || 
        emp.fullName.toLowerCase().includes(q) ||
        emp.employeeCode.toLowerCase().includes(q) ||
        (emp.idCardNumber && emp.idCardNumber.toLowerCase().includes(q));
      return matchDep && matchStatus && matchSearch;
    });

    if (sortField === 'none') return base;

    return [...base].sort((a, b) => {
      let cmp = 0;
      if (sortField === 'employeeCode') {
        cmp = a.employeeCode.localeCompare(b.employeeCode, 'vi', { numeric: true });
      } else if (sortField === 'idCardNumber') {
        cmp = (a.idCardNumber || '').localeCompare(b.idCardNumber || '', 'vi', { numeric: true });
      } else if (sortField === 'fullName') {
        cmp = a.fullName.localeCompare(b.fullName, 'vi');
      } else if (sortField === 'department') {
        const depA = depMap.get(a.departmentId) || '';
        const depB = depMap.get(b.departmentId) || '';
        cmp = depA.localeCompare(depB, 'vi');
      } else if (sortField === 'position') {
        const posA = posMap.get(a.positionId) || '';
        const posB = posMap.get(b.positionId) || '';
        cmp = posA.localeCompare(posB, 'vi');
      }
      return sortDirection === 'asc' ? cmp : -cmp;
    });
  }, [employees, filterDeptIdSet, filterWorkStatus, searchTerm, sortField, sortDirection, depMap, posMap, selectedYear, selectedMonth]);

  // Bộ lọc báo cáo cả năm
  const filteredAnnualData = useMemo(() => {
    return annualInsuranceData.filter(d => {
      const matchDep = !filterDeptIdSet || filterDeptIdSet.has(d.employee.departmentId);
      const isResigned = d.employee.workStatus === 'resigned';
      const matchStatus =
        filterWorkStatus === 'all' ||
        (filterWorkStatus === 'resigned' ? isResigned : !isResigned);
      const q = searchTerm.toLowerCase().trim();
      const matchSearch = !q || 
        d.employee.fullName.toLowerCase().includes(q) ||
        d.employee.employeeCode.toLowerCase().includes(q) ||
        (d.employee.idCardNumber && d.employee.idCardNumber.toLowerCase().includes(q));
      return matchDep && matchStatus && matchSearch;
    });
  }, [annualInsuranceData, filterDeptIdSet, filterWorkStatus, searchTerm]);

  // Các giai đoạn áp dụng tỷ lệ đóng có hiệu lực trong năm được chọn
  const applicablePeriodsForYear = useMemo(() => {
    if (!settings.insuranceRatePeriods || settings.insuranceRatePeriods.length === 0) {
      return [];
    }
    const yearStart = `${selectedYear}-01`;
    const yearEnd = `${selectedYear}-12`;
    return settings.insuranceRatePeriods.filter(p => {
      const from = p.fromMonth || '2000-01';
      const to = p.toMonth || '2099-12';
      return from <= yearEnd && to >= yearStart;
    });
  }, [settings.insuranceRatePeriods, selectedYear]);

  // Tỷ lệ bảo hiểm có hiệu lực tại tháng/năm đang chọn
  const currentMonthRates = getInsuranceRatesForMonth(settings, selectedYear, selectedMonth);
  const empTotalRate = currentMonthRates.totalEmpRate;
  const erTotalRate = currentMonthRates.totalErRate;
  const overallTotalRate = currentMonthRates.totalRate;
  const currentErRate = currentMonthRates.totalErRate;

  // Tính tổng số liệu theo tháng & năm đang chọn
  let totalFundEmployee = 0;
  let totalFundEmployer = 0;
  let totalInsuranceSalarySum = 0;
  let participatingCount = 0;

  employees.forEach(emp => {
    const ins = insurances.find(i => i.employeeId === emp.id);
    if (!ins || !ins.isParticipating) return;

    const { salary: effSalary, isParticipating: participatesThisMonth } = getEffectiveInsuranceSalaryForMonth(
      ins,
      emp,
      selectedMonth,
      selectedYear
    );

    if (participatesThisMonth && effSalary > 0) {
      participatingCount++;
      totalInsuranceSalarySum += effSalary;
      const thisEmpRate = ((ins.customSocialRate !== undefined ? ins.customSocialRate : currentMonthRates.socialInsRateEmployee) + 
                           (ins.customHealthRate !== undefined ? ins.customHealthRate : currentMonthRates.healthInsRateEmployee) + 
                           (ins.customUnempRate !== undefined ? ins.customUnempRate : currentMonthRates.unemploymentInsRateEmployee)) / 100;
      const thisErRate = currentErRate / 100;
      totalFundEmployee += Math.round(effSalary * thisEmpRate);
      totalFundEmployer += Math.round(effSalary * thisErRate);
    }
  });

  const startEdit = (ins: InsuranceRecord) => {
    setEditingId(ins.id);
    const hasCustom = ins.customSocialRate !== undefined || ins.customHealthRate !== undefined || ins.customUnempRate !== undefined;
    setEditValues({
      isParticipating: ins.isParticipating,
      insuranceSalary: ins.insuranceSalary,
      startDate: ins.startDate || '',
      customSocialRate: ins.customSocialRate ?? currentMonthRates.socialInsRateEmployee,
      customHealthRate: ins.customHealthRate ?? currentMonthRates.healthInsRateEmployee,
      customUnempRate: ins.customUnempRate ?? currentMonthRates.unemploymentInsRateEmployee,
      useCustomRates: hasCustom,
      note: ins.note || ''
    });
  };

  const saveEdit = (ins: InsuranceRecord) => {
    onUpdateInsurance({
      ...ins,
      isParticipating: editValues.isParticipating,
      insuranceSalary: Number(editValues.insuranceSalary) || 0,
      startDate: editValues.startDate || undefined,
      customSocialRate: editValues.useCustomRates ? editValues.customSocialRate : undefined,
      customHealthRate: editValues.useCustomRates ? editValues.customHealthRate : undefined,
      customUnempRate: editValues.useCustomRates ? editValues.customUnempRate : undefined,
      note: editValues.note
    });
    setEditingId(null);
  };

  // Quản lý quá trình đóng BHXH theo từng thời gian cụ thể
  const handleOpenHistory = (emp: Employee, ins: InsuranceRecord) => {
    setHistoryTarget({ employee: emp, insurance: ins });
    setHistoryStartDate(ins.startDate || '');
    setHistoryErrorMsg(null);
    setConfirmInsuranceHistoryOverlap(false);
    setHistoryForm({
      editingId: null,
      fromMonth: new Date().toISOString().slice(0, 7),
      toMonth: '',
      isOngoing: true,
      salary: ins.insuranceSalary || emp.baseSalary,
      note: ''
    });
    setHistorySuccessMsg(null);
  };

  const handleSaveStartDate = () => {
    if (!historyTarget) return;
    const updatedIns: InsuranceRecord = {
      ...historyTarget.insurance,
      startDate: historyStartDate
    };
    onUpdateInsurance(updatedIns);
    setHistoryTarget({
      ...historyTarget,
      insurance: updatedIns
    });
    setHistorySuccessMsg('Đã cập nhật thời gian bắt đầu đóng BHXH!');
    setTimeout(() => setHistorySuccessMsg(null), 3000);
  };

  const handleEditHistoryItem = (item: InsuranceSalaryHistory) => {
    setHistoryErrorMsg(null);
    setConfirmInsuranceHistoryOverlap(false);
    setHistoryForm({
      editingId: item.id,
      fromMonth: normalizeToMonthKey(item.fromMonth) || item.fromMonth,
      toMonth: item.toMonth ? (normalizeToMonthKey(item.toMonth) || item.toMonth) : '',
      isOngoing: !item.toMonth,
      salary: item.salary,
      note: item.note || ''
    });
  };

  const commitSaveHistoryItem = () => {
    if (!historyTarget) return;

    const fromKey = normalizeToMonthKey(historyForm.fromMonth) || historyForm.fromMonth;
    const toMonthVal = historyForm.isOngoing ? '' : (normalizeToMonthKey(historyForm.toMonth) || historyForm.toMonth);
    const currentHistory = [...(historyTarget.insurance.history || [])];

    let updatedHistory: InsuranceSalaryHistory[];

    if (historyForm.editingId) {
      updatedHistory = currentHistory.map(h =>
        h.id === historyForm.editingId
          ? { ...h, fromMonth: fromKey, toMonth: toMonthVal, salary: Number(historyForm.salary) || 0, note: historyForm.note }
          : h
      );
    } else {
      const newItem: InsuranceSalaryHistory = {
        id: `h-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        fromMonth: fromKey,
        toMonth: toMonthVal,
        salary: Number(historyForm.salary) || 0,
        note: historyForm.note
      };
      updatedHistory = [...currentHistory, newItem];
    }

    // Sắp xếp theo thứ tự thời gian tăng dần
    updatedHistory.sort((a, b) => a.fromMonth.localeCompare(b.fromMonth));

    // Nếu kỳ này đang là giai đoạn hiện tại (không có toMonth hoặc là kỳ mới nhất), cập nhật luôn mức lương đóng BHXH hiện tại
    const isLatest = historyForm.isOngoing || !toMonthVal;
    const newSalary = isLatest ? Number(historyForm.salary) : historyTarget.insurance.insuranceSalary;

    // Tự động thiết lập startDate từ ô Thời gian bắt đầu đóng hoặc từ kỳ sớm nhất nếu chưa có hoặc nếu kỳ mới sớm hơn
    const baseStartDate = historyStartDate || historyTarget.insurance.startDate;
    const earliestMonth = updatedHistory[0]?.fromMonth;
    const resolvedStartDate = (!baseStartDate || (earliestMonth && earliestMonth < baseStartDate))
      ? earliestMonth
      : baseStartDate;

    const updatedIns: InsuranceRecord = {
      ...historyTarget.insurance,
      startDate: resolvedStartDate,
      insuranceSalary: newSalary,
      history: updatedHistory
    };

    onUpdateInsurance(updatedIns);
    setHistoryTarget({
      ...historyTarget,
      insurance: updatedIns
    });
    setHistoryStartDate(resolvedStartDate || '');
    setHistoryErrorMsg(null);
    setConfirmInsuranceHistoryOverlap(false);

    // Reset form
    setHistoryForm({
      editingId: null,
      fromMonth: new Date().toISOString().slice(0, 7),
      toMonth: '',
      isOngoing: true,
      salary: Number(historyForm.salary) || 10000000,
      note: ''
    });

    setHistorySuccessMsg('Đã lưu thông tin mức đóng BHXH cho thời kỳ này!');
    setTimeout(() => setHistorySuccessMsg(null), 3000);
  };

  const handleSaveHistoryItem = (e: React.FormEvent) => {
    e.preventDefault();
    if (!historyTarget) return;

    const fromKey = normalizeToMonthKey(historyForm.fromMonth);
    const toKey = historyForm.isOngoing ? '' : normalizeToMonthKey(historyForm.toMonth);
    if (!fromKey) {
      setHistoryErrorMsg('Vui lòng chọn tháng bắt đầu hợp lệ.');
      return;
    }
    if (!historyForm.isOngoing && !toKey) {
      setHistoryErrorMsg('Vui lòng chọn tháng kết thúc hoặc tích chọn "Đang áp dụng đến nay".');
      return;
    }
    if (toKey && toKey < fromKey) {
      setHistoryErrorMsg('Tháng kết thúc phải lớn hơn hoặc bằng tháng bắt đầu.');
      return;
    }
    setHistoryErrorMsg(null);

    if (historyCandidateOverlaps.hasOverlap && !confirmInsuranceHistoryOverlap) {
      setConfirmInsuranceHistoryOverlap(true);
      return;
    }

    commitSaveHistoryItem();
  };

  const handleRequestDeleteHistoryItem = (item: InsuranceSalaryHistory, index: number) => {
    setDeleteHistoryModal({
      isOpen: true,
      itemId: item.id || `ih-${index}`,
      itemIndex: index,
      periodLabel: `${item.fromMonth} → ${item.toMonth || 'Đến nay'} (${formatVND(item.salary)})`
    });
  };

  const confirmDeleteHistoryItem = () => {
    if (!historyTarget) return;
    const { itemId, itemIndex } = deleteHistoryModal;
    if (!itemId && itemIndex === null) return;

    const currentHistory = historyTarget.insurance.history ? [...historyTarget.insurance.history] : [];
    const updatedHistory = currentHistory.filter((h, idx) => {
      if (itemIndex !== null && idx === itemIndex) return false;
      if (itemId && h.id && h.id === itemId) return false;
      return true;
    });

    const updatedIns: InsuranceRecord = {
      ...historyTarget.insurance,
      history: updatedHistory
    };

    onUpdateInsurance(updatedIns);
    setHistoryTarget({
      ...historyTarget,
      insurance: updatedIns
    });
    setDeleteHistoryModal({ isOpen: false, itemId: null, itemIndex: null, periodLabel: '' });
    setHistorySuccessMsg('Đã xóa giai đoạn đóng BHXH thành công!');
    setTimeout(() => setHistorySuccessMsg(null), 3000);
  };

  const handleOpenRateModal = () => {
    if (onNavigateToInsuranceSettings) {
      onNavigateToInsuranceSettings();
      return;
    }
    setRateForm({
      socialInsRateEmployee: settings.socialInsRateEmployee,
      healthInsRateEmployee: settings.healthInsRateEmployee,
      unemploymentInsRateEmployee: settings.unemploymentInsRateEmployee,
      socialInsRateEmployer: settings.socialInsRateEmployer,
      healthInsRateEmployer: settings.healthInsRateEmployer,
      unemploymentInsRateEmployer: settings.unemploymentInsRateEmployer,
      tradeUnionRateEmployer: settings.tradeUnionRateEmployer,
    });
    setIsRateModalOpen(true);
  };

  const handleSaveRates = (e: React.FormEvent) => {
    e.preventDefault();
    if (onUpdateSettings) {
      onUpdateSettings({
        ...settings,
        ...rateForm
      });
    }
    setIsRateModalOpen(false);
  };

  const handleExportExcel = () => {
    const rows = employees.map((emp, idx) => {
      const ins = insurances.find(i => i.employeeId === emp.id);
      const { salary: effectiveSalary, isParticipating } = getEffectiveInsuranceSalaryForMonth(
        ins,
        emp,
        selectedMonth,
        selectedYear
      );
      const salary = isParticipating ? effectiveSalary : 0;

      const socEmpRate = ins?.customSocialRate ?? settings.socialInsRateEmployee;
      const heaEmpRate = ins?.customHealthRate ?? settings.healthInsRateEmployee;
      const uneEmpRate = ins?.customUnempRate ?? settings.unemploymentInsRateEmployee;

      const socEmp = Math.round(salary * (socEmpRate / 100));
      const heaEmp = Math.round(salary * (heaEmpRate / 100));
      const uneEmp = Math.round(salary * (uneEmpRate / 100));
      const totEmp = socEmp + heaEmp + uneEmp;

      const socEr = Math.round(salary * (settings.socialInsRateEmployer / 100));
      const heaEr = Math.round(salary * (settings.healthInsRateEmployer / 100));
      const uneEr = Math.round(salary * (settings.unemploymentInsRateEmployer / 100));
      const unionEr = Math.round(salary * (settings.tradeUnionRateEmployer / 100));
      const totEr = socEr + heaEr + uneEr + unionEr;

      return {
        'STT': idx + 1,
        'Mã Nhân Viên': emp.employeeCode,
        'Số CCCD': emp.idCardNumber || '',
        'Họ và Tên': emp.fullName,
        'Phòng Ban': depMap.get(emp.departmentId) || '',
        'Chức Vụ': posMap.get(emp.positionId) || '',
        'Thời Gian Bắt Đầu Đóng': ins?.startDate || '',
        'Số Giai Đoạn Đóng': ins?.history?.length || 0,
        'Tham Gia BHXH': isParticipating ? 'Có' : 'Không',
        'Mức Lương Đóng BHXH': salary,
        [`BHXH NLĐ (${socEmpRate}%)`]: socEmp,
        [`BHYT NLĐ (${heaEmpRate}%)`]: heaEmp,
        [`BHTN NLĐ (${uneEmpRate}%)`]: uneEmp,
        [`TỔNG TRÍCH NLĐ (${(socEmpRate + heaEmpRate + uneEmpRate).toFixed(1)}%)`]: totEmp,
        [`BHXH NSDLĐ (${settings.socialInsRateEmployer}%)`]: socEr,
        [`BHYT NSDLĐ (${settings.healthInsRateEmployer}%)`]: heaEr,
        [`BHTN NSDLĐ (${settings.unemploymentInsRateEmployer}%)`]: uneEr,
        [`KPCĐ NSDLĐ (${settings.tradeUnionRateEmployer}%)`]: unionEr,
        [`TỔNG TRÍCH NSDLĐ (${erTotalRate}%)`]: totEr,
        [`TỔNG NỘP CƠ QUAN BHXH (${(socEmpRate + heaEmpRate + uneEmpRate + erTotalRate).toFixed(1)}%)`]: totEmp + totEr,
        'Ghi Chú': ins?.note || ''
      };
    });

    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Trich_Nop_BHXH');
    XLSX.writeFile(wb, `Danh_Sach_Dong_BHXH_T${selectedMonth}_${selectedYear}.xlsx`);
  };

  const handleExportAnnualExcel = () => {
    exportAnnualInsuranceToExcel(filteredAnnualData, selectedYear, settings.companyName, settings);
  };

  // Tính tổng số liệu cho báo cáo cả năm
  const annualGrandSalary = filteredAnnualData.reduce((sum, d) => sum + d.totalInsuranceSalaryYear, 0);
  const annualGrandEmpTotal = filteredAnnualData.reduce((sum, d) => sum + d.totalEmpYear, 0);
  const annualGrandErTotal = filteredAnnualData.reduce((sum, d) => sum + d.totalErYear, 0);
  const annualGrandTotal = filteredAnnualData.reduce((sum, d) => sum + d.totalContributionYear, 0);
  const annualParticipatingCount = filteredAnnualData.filter(d => d.isParticipatingYear).length;

  return (
    <div className="space-y-6">
      {/* Tab Switcher: Danh Sách Đóng BHXH (Tháng) vs Báo Cáo Đóng BHXH Cả Năm */}
      <div className="flex items-center gap-2 p-1.5 bg-slate-100 rounded-2xl w-fit border border-slate-200">
        <button
          type="button"
          onClick={() => setActiveTab('monthly')}
          className={`flex items-center gap-2 px-4 py-2 rounded-xl text-xs font-bold transition-all cursor-pointer ${
            activeTab === 'monthly'
              ? 'bg-white text-purple-900 shadow-sm'
              : 'text-slate-600 hover:text-slate-900'
          }`}
        >
          <ShieldCheck className="w-4 h-4 text-purple-600" />
          <span>Danh Sách Đóng BHXH (Tháng)</span>
        </button>
        <button
          type="button"
          onClick={() => setActiveTab('annual')}
          className={`flex items-center gap-2 px-4 py-2 rounded-xl text-xs font-bold transition-all cursor-pointer ${
            activeTab === 'annual'
              ? 'bg-white text-purple-900 shadow-sm'
              : 'text-slate-600 hover:text-slate-900'
          }`}
        >
          <TrendingUp className="w-4 h-4 text-purple-600" />
          <span>Báo Cáo Đóng BHXH Cả Năm</span>
        </button>
      </div>

      {/* CHẾ ĐỘ 1: DANH SÁCH ĐÓNG BHXH THÁNG HIỆN TẠI */}
      {activeTab === 'monthly' && (
        <div className="space-y-6 animate-in fade-in duration-150">
          {/* Header */}
          <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-4 bg-white p-5 rounded-2xl border border-slate-200 shadow-xs">
            <div>
              <div className="flex items-center gap-2 flex-wrap">
                <h2 className="text-xl font-black text-slate-900 tracking-tight">Danh Sách Tham Gia & Trích Nộp BHXH</h2>
                <span className="px-2.5 py-0.5 rounded-full text-xs font-bold bg-purple-50 text-purple-700 border border-purple-200">
                  Tổng trích nộp: {overallTotalRate}% (NLĐ: {empTotalRate}%, DN: {erTotalRate}%)
                </span>
              </div>
              <p className="text-xs text-slate-500 mt-1">
                Quản lý mức lương căn cứ đóng BHXH, BHYT, BHTN, KPCĐ & tùy chỉnh linh hoạt tỷ lệ trích đóng
              </p>
            </div>

            <div className="flex items-center gap-2.5 flex-wrap">
              {canEditEmployees && (
                <button
                  type="button"
                  onClick={() => setIsBulkInsuranceOpen(true)}
                  className="flex items-center gap-1.5 px-3.5 py-2 bg-purple-600 hover:bg-purple-700 text-white font-semibold text-xs rounded-xl transition-colors cursor-pointer"
                  title="Chọn người lao động để thiết lập trạng thái tham gia và tạo quá trình đóng BHXH hàng loạt"
                >
                  <ShieldCheck className="w-4 h-4" />
                  <span>Thiết Lập BHXH Hàng Loạt</span>
                </button>
              )}

              {canEditSettings && (onNavigateToInsuranceSettings || onUpdateSettings) && (
                <button
                  onClick={handleOpenRateModal}
                  className="flex items-center gap-1.5 px-3.5 py-2 bg-slate-100 hover:bg-slate-200 text-slate-800 border border-slate-300 font-semibold text-xs rounded-xl transition-colors cursor-pointer"
                  title="Đi tới thẻ 3. Cơ sở tính BHXH trong Cài đặt hệ thống"
                >
                  <SlidersHorizontal className="w-4 h-4 text-emerald-600" />
                  <span>Chỉnh Sửa Tỷ Lệ Đóng BHXH</span>
                </button>
              )}

              {canExportData && (
                <>
                  <button
                    onClick={() => setIsPrintModalOpen(true)}
                    className="flex items-center gap-1.5 px-3.5 py-2 bg-slate-100 hover:bg-slate-200 text-slate-800 border border-slate-300 font-semibold text-xs rounded-xl transition-colors cursor-pointer"
                    title="In danh sách trích nộp BHXH tháng hiện tại"
                  >
                    <Printer className="w-4 h-4 text-emerald-600" />
                    <span>In Danh Sách BHXH</span>
                  </button>

                  <button
                    onClick={() => setIsAnnualPrintModalOpen(true)}
                    className="flex items-center gap-1.5 px-3.5 py-2 bg-purple-50 hover:bg-purple-100 text-purple-800 border border-purple-200 font-semibold text-xs rounded-xl transition-colors cursor-pointer"
                    title="In báo cáo đóng BHXH cả năm (A4 Ngang)"
                  >
                    <Printer className="w-4 h-4 text-purple-600" />
                    <span>In Báo Cáo Năm BHXH</span>
                  </button>

                  <button
                    onClick={handleExportExcel}
                    className="flex items-center gap-1.5 px-3.5 py-2 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 border border-emerald-200 font-semibold text-xs rounded-xl transition-colors cursor-pointer"
                  >
                    <Download className="w-4 h-4 text-emerald-600" />
                    <span>Xuất Danh Sách BHXH (Excel)</span>
                  </button>
                </>
              )}
            </div>
          </div>

          {/* Summary KPI Cards */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4 text-xs">
            <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-xs">
              <span className="text-slate-500 font-semibold uppercase tracking-wider block">Người Tham Gia</span>
              <div className="text-xl font-black text-slate-900 mt-1">
                {participatingCount} / {employees.length} nhân viên
              </div>
              <span className="text-emerald-600 font-medium mt-0.5 block">
                {Math.round((participatingCount / (employees.length || 1)) * 100)}% quân số
                {resignedEmployeesCount > 0 && (
                  <span className="text-rose-700 font-semibold"> • {resignedEmployeesCount} đã nghỉ việc</span>
                )}
              </span>
            </div>

            <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-xs">
              <span className="text-slate-500 font-semibold uppercase tracking-wider block">Tổng Quỹ Lương Đóng BHXH</span>
              <div className="text-xl font-black font-mono text-slate-900 mt-1">
                {formatVND(totalInsuranceSalarySum)}
              </div>
              <span className="text-slate-400 mt-0.5 block">Căn cứ trích nộp tháng</span>
            </div>

            <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-xs">
              <div className="flex items-center justify-between">
                <span className="text-slate-500 font-semibold uppercase tracking-wider block">NLĐ Đóng ({empTotalRate}%)</span>
                <span className="text-[10px] px-1.5 py-0.5 bg-red-100 text-red-700 font-bold rounded">Trừ lương</span>
              </div>
              <div className="text-xl font-black font-mono text-red-600 mt-1">
                {formatVND(totalFundEmployee)}
              </div>
              <span className="text-slate-500 mt-0.5 block">BHXH {currentMonthRates.socialInsRateEmployee}% • BHYT {currentMonthRates.healthInsRateEmployee}% • BHTN {currentMonthRates.unemploymentInsRateEmployee}%</span>
            </div>

            <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-xs">
              <div className="flex items-center justify-between">
                <span className="text-slate-500 font-semibold uppercase tracking-wider block">NSDLĐ Đóng ({erTotalRate}%)</span>
                <span className="text-[10px] px-1.5 py-0.5 bg-blue-100 text-blue-700 font-bold rounded">Chi phí DN</span>
              </div>
              <div className="text-xl font-black font-mono text-blue-600 mt-1">
                {formatVND(totalFundEmployer)}
              </div>
              <span className="text-slate-500 mt-0.5 block">BHXH {currentMonthRates.socialInsRateEmployer}% • BHYT {currentMonthRates.healthInsRateEmployer}% • BHTN {currentMonthRates.unemploymentInsRateEmployer}% • KPCĐ {currentMonthRates.tradeUnionRateEmployer}%</span>
            </div>
          </div>

          {/* Info notice */}
          <div className="p-4 bg-emerald-50/60 border border-emerald-200/80 rounded-xl text-xs text-emerald-950 flex items-start justify-between gap-4">
            <div className="flex items-start gap-3">
              <ShieldCheck className="w-5 h-5 text-emerald-600 shrink-0 mt-0.5" />
              <div className="space-y-1">
                <div className="font-bold">
                  Chính sách & Tỷ lệ trích nộp bảo hiểm đang áp dụng (Tháng {selectedMonth}/{selectedYear}
                  {currentMonthRates.periodName ? ` — ${currentMonthRates.periodName}` : ''}):
                </div>
                <p className="text-slate-700">
                  • <strong>Người lao động trích {empTotalRate}%:</strong> BHXH ({currentMonthRates.socialInsRateEmployee}%) + BHYT ({currentMonthRates.healthInsRateEmployee}%) + BHTN ({currentMonthRates.unemploymentInsRateEmployee}%). Số tiền trích trừ trực tiếp vào thu nhập trước thuế.
                </p>
                <p className="text-slate-700">
                  • <strong>Doanh nghiệp đóng {erTotalRate}%:</strong> BHXH ({currentMonthRates.socialInsRateEmployer}%) + BHYT ({currentMonthRates.healthInsRateEmployer}%) + BHTN ({currentMonthRates.unemploymentInsRateEmployer}%) + Kinh phí Công đoàn ({currentMonthRates.tradeUnionRateEmployer}%).
                </p>
              </div>
            </div>

            {canEditSettings && (onNavigateToInsuranceSettings || onUpdateSettings) && (
              <button
                onClick={handleOpenRateModal}
                className="shrink-0 px-3 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg font-semibold text-xs transition-colors cursor-pointer"
                title="Đi tới thẻ 3. Cơ sở tính BHXH trong Cài đặt hệ thống"
              >
                Thay đổi tỷ lệ
              </button>
            )}
          </div>

          {/* Search & Filter Bar */}
          <div className="bg-white p-3.5 rounded-xl border border-slate-200 flex flex-col lg:flex-row items-center justify-between gap-3">
            <div className="flex items-center gap-3 w-full lg:w-auto flex-wrap">
              {/* Chọn Tháng & Năm */}
              <div className="flex items-center gap-2 bg-purple-50 px-3 py-1.5 rounded-xl border border-purple-200">
                <Calendar className="w-4 h-4 text-purple-700 shrink-0" />
                <span className="text-xs font-bold text-purple-900 whitespace-nowrap">Kỳ Tháng:</span>
                <select
                  value={selectedMonth}
                  onChange={e => setSelectedMonth(Number(e.target.value))}
                  className="bg-white text-purple-950 font-bold text-xs px-2.5 py-1 rounded-lg border border-purple-300 cursor-pointer focus:ring-2 focus:ring-purple-500"
                >
                  {Array.from({ length: 12 }, (_, i) => i + 1).map(m => (
                    <option key={m} value={m}>Tháng {m}</option>
                  ))}
                </select>
                <select
                  value={selectedYear}
                  onChange={e => setSelectedYear(Number(e.target.value))}
                  className="bg-white text-purple-950 font-bold text-xs px-2.5 py-1 rounded-lg border border-purple-300 cursor-pointer focus:ring-2 focus:ring-purple-500"
                >
                  {getAvailableYears(selectedYear).map(y => (
                    <option key={y} value={y}>Năm {y}</option>
                  ))}
                </select>
              </div>

              <div className="relative w-full sm:w-64">
                <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  placeholder="Tìm theo họ tên, mã NV, số CCCD..."
                  value={searchTerm}
                  onChange={e => setSearchTerm(e.target.value)}
                  className="w-full pl-9 pr-3 py-1.5 bg-slate-50 border border-slate-200 rounded-lg text-xs focus:ring-2 focus:ring-purple-500 focus:outline-none"
                />
              </div>
            </div>

            <div className="flex items-center gap-2 w-full lg:w-auto flex-wrap">
              <div className="flex items-center gap-1.5 bg-slate-50 border border-slate-200 rounded-lg px-2.5 py-1 text-xs">
                <ArrowUpDown className="w-3.5 h-3.5 text-purple-600 shrink-0" />
                <span className="font-bold text-slate-600 text-[11px]">Sắp xếp:</span>
                <select
                  value={sortField}
                  onChange={e => setSortField(e.target.value as any)}
                  className="bg-transparent text-xs font-semibold text-slate-800 focus:outline-none cursor-pointer"
                >
                  <option value="none">Thứ tự tùy chỉnh</option>
                  <option value="employeeCode">Mã NV</option>
                  <option value="idCardNumber">Số CCCD</option>
                  <option value="fullName">Họ và Tên</option>
                  <option value="department">Phòng Ban</option>
                  <option value="position">Chức Vụ</option>
                </select>
                {sortField !== 'none' && (
                  <button
                    type="button"
                    onClick={() => setSortDirection(prev => prev === 'asc' ? 'desc' : 'asc')}
                    className="p-0.5 text-slate-600 hover:text-purple-700 hover:bg-slate-200 rounded transition-colors"
                    title={sortDirection === 'asc' ? 'Đang tăng dần (A → Z). Nhấn để giảm dần' : 'Đang giảm dần (Z → A). Nhấn để tăng dần'}
                  >
                    {sortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-purple-600" /> : <ArrowDown className="w-3.5 h-3.5 text-purple-600" />}
                  </button>
                )}
              </div>

              <div className="flex items-center gap-1.5">
                <Filter className="w-4 h-4 text-slate-400 shrink-0" />
                <select
                  value={filterDepartment}
                  onChange={e => setFilterDepartment(e.target.value)}
                  className="px-3 py-1.5 bg-slate-50 border border-slate-200 rounded-lg text-xs font-medium cursor-pointer"
                >
                  <option value="all">Tất cả phòng ban ({employees.length})</option>
                  {buildDepartmentHierarchy(settings.departments).map(item => (
                    <option key={item.department.id} value={item.department.id}>
                      {getDepartmentOptionLabel(item)}
                    </option>
                  ))}
                </select>
              </div>

              <select
                value={filterWorkStatus}
                onChange={e => setFilterWorkStatus(e.target.value as 'all' | 'active' | 'resigned')}
                className={`px-3 py-1.5 border rounded-lg text-xs font-semibold cursor-pointer ${
                  filterWorkStatus === 'resigned'
                    ? 'bg-rose-50 border-rose-300 text-rose-800'
                    : 'bg-slate-50 border-slate-200 text-slate-700'
                }`}
              >
                <option value="all">Tất cả trạng thái NLĐ</option>
                <option value="active">Đang làm việc</option>
                <option value="resigned">Đã nghỉ việc ({resignedEmployeesCount})</option>
              </select>
            </div>
          </div>

                    {/* Banner lưu thứ tự sắp xếp */}
          {sortField !== 'none' && canEditEmployees && onReorderEmployees && (
            <div className="p-2.5 bg-purple-50 border border-purple-200 rounded-xl flex items-center justify-between gap-3 text-xs text-purple-900 animate-in fade-in">
              <div className="flex items-center gap-2">
                <ArrowUpDown className="w-4 h-4 text-purple-600 shrink-0" />
                <span>
                  Đang sắp xếp BHXH theo: <strong>{
                    sortField === 'employeeCode' ? 'Mã NV' :
                    sortField === 'idCardNumber' ? 'Số CCCD' :
                    sortField === 'fullName' ? 'Họ và Tên' :
                    sortField === 'department' ? 'Phòng Ban' : 'Chức Vụ'
                  }</strong> ({sortDirection === 'asc' ? 'A → Z' : 'Z → A'}).
                </span>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => handleSaveCurrentSortAsDefault(filteredEmployees)}
                  className="px-3 py-1.5 bg-purple-600 hover:bg-purple-700 text-white font-bold rounded-lg shadow-2xs transition-colors cursor-pointer flex items-center gap-1.5"
                >
                  <Save className="w-3.5 h-3.5" />
                  <span>Lưu thứ tự này làm mặc định</span>
                </button>
                <button
                  type="button"
                  onClick={() => setSortField('none')}
                  className="px-2.5 py-1.5 bg-white hover:bg-slate-100 text-slate-700 border border-slate-300 font-semibold rounded-lg transition-colors cursor-pointer"
                >
                  Đặt lại thứ tự
                </button>
              </div>
            </div>
          )}

          {/* Cảnh báo trùng thời gian Quá trình đóng BHXH */}
          {employeesWithOverlappingInsuranceHistory.length > 0 && (
            <PeriodOverlapAlert
              title={`Cảnh báo: Có ${employeesWithOverlappingInsuranceHistory.length} nhân viên bị trùng thời gian trong Quá trình đóng BHXH`}
              message="Thời gian giữa các giai đoạn lương đóng BHXH bị trùng lặp có thể gây nhầm lẫn khi đối chiếu mức đóng từng tháng:"
              details={employeesWithOverlappingInsuranceHistory.map(e => {
                const ov = insuranceOverlapMap.get(e.id);
                return `${e.fullName} (${e.employeeCode}): ${ov?.summaryMessage || 'Có giai đoạn trùng'}`;
              })}
            />
          )}

          {bulkNotice && (
            <div className="p-3 bg-emerald-50 border border-emerald-200 rounded-xl flex items-center justify-between gap-3 text-xs text-emerald-900 font-semibold">
              <div className="flex items-center gap-2">
                <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
                <span>{bulkNotice}</span>
              </div>
              <button
                type="button"
                onClick={() => setBulkNotice(null)}
                className="text-emerald-700 hover:text-emerald-900 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
          )}

          {/* Batch action bar when employees are selected */}
          {canEditEmployees && selectedEmpIds.size > 0 && (
            <div className="p-3 bg-purple-50 border border-purple-300 rounded-xl flex flex-wrap items-center justify-between gap-3 text-xs text-purple-950">
              <div className="flex items-center gap-2 font-bold">
                <CheckCircle2 className="w-4 h-4 text-purple-600 shrink-0" />
                <span>
                  Đã chọn <strong>{selectedEmpIds.size}</strong> người lao động
                </span>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => setIsBulkInsuranceOpen(true)}
                  className="px-3 py-1.5 bg-purple-600 hover:bg-purple-700 text-white font-bold rounded-lg transition-colors cursor-pointer flex items-center gap-1.5"
                >
                  <ShieldCheck className="w-3.5 h-3.5" />
                  <span>Thiết Lập Trạng Thái & Quá Trình BHXH ({selectedEmpIds.size})</span>
                </button>
                <button
                  type="button"
                  onClick={() => setSelectedEmpIds(new Set())}
                  className="px-2.5 py-1.5 text-slate-600 hover:text-slate-900 hover:bg-slate-200/70 rounded-lg transition-colors cursor-pointer font-medium"
                >
                  Bỏ chọn
                </button>
              </div>
            </div>
          )}

          {/* Insurance Table */}
          <div className="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-xs text-left">
                <thead className="bg-slate-50 text-slate-600 uppercase font-semibold border-b border-slate-200">
                  <tr>
                    {canEditEmployees && (
                      <th className="w-10 px-3 py-3 text-center">
                        <input
                          type="checkbox"
                          checked={
                            filteredEmployees.length > 0 &&
                            filteredEmployees.every(e => selectedEmpIds.has(e.id))
                          }
                          onChange={() => {
                            const allSel =
                              filteredEmployees.length > 0 &&
                              filteredEmployees.every(e => selectedEmpIds.has(e.id));
                            setSelectedEmpIds(prev => {
                              const next = new Set(prev);
                              if (allSel) filteredEmployees.forEach(e => next.delete(e.id));
                              else filteredEmployees.forEach(e => next.add(e.id));
                              return next;
                            });
                          }}
                          className="rounded border-slate-300 text-purple-600 focus:ring-purple-500 cursor-pointer"
                          title="Chọn / bỏ chọn toàn bộ danh sách đang hiển thị"
                        />
                      </th>
                    )}
                    <th className="w-16 px-2 py-3 text-center">
                      <div className="flex items-center justify-center gap-1">
                        <MoveVertical className="w-3.5 h-3.5 text-slate-400" />
                        <span>Vị trí</span>
                      </div>
                    </th>
                    <th 
                      onClick={() => handleToggleSort('employeeCode')}
                      className="px-4 py-3 cursor-pointer hover:bg-slate-100/80 transition-colors select-none"
                      title="Sắp xếp theo Mã nhân viên"
                    >
                      <div className="flex items-center gap-1.5">
                        <span>Mã NV</span>
                        {sortField === 'employeeCode' ? (
                          sortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-purple-600" /> : <ArrowDown className="w-3.5 h-3.5 text-purple-600" />
                        ) : (
                          <ArrowUpDown className="w-3 h-3 text-slate-300 opacity-70" />
                        )}
                      </div>
                    </th>
                    <th 
                      onClick={() => handleToggleSort('idCardNumber')}
                      className="px-4 py-3 min-w-[95px] cursor-pointer hover:bg-slate-100/80 transition-colors select-none"
                      title="Sắp xếp theo Số CCCD"
                    >
                      <div className="flex items-center gap-1.5">
                        <span>Số CCCD</span>
                        {sortField === 'idCardNumber' ? (
                          sortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-purple-600" /> : <ArrowDown className="w-3.5 h-3.5 text-purple-600" />
                        ) : (
                          <ArrowUpDown className="w-3 h-3 text-slate-300 opacity-70" />
                        )}
                      </div>
                    </th>
                    <th 
                      onClick={() => handleToggleSort('fullName')}
                      className="px-4 py-3 cursor-pointer hover:bg-slate-100/80 transition-colors select-none"
                      title="Sắp xếp theo Họ và Tên"
                    >
                      <div className="flex items-center gap-1.5">
                        <span>Họ và Tên</span>
                        {sortField === 'fullName' ? (
                          sortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-purple-600" /> : <ArrowDown className="w-3.5 h-3.5 text-purple-600" />
                        ) : (
                          <ArrowUpDown className="w-3 h-3 text-slate-300 opacity-70" />
                        )}
                      </div>
                    </th>
                    <th className="px-4 py-3 select-none">
                      <div className="flex items-center gap-2">
                        <span
                          onClick={() => handleToggleSort('department')}
                          className="cursor-pointer hover:text-purple-700 transition-colors inline-flex items-center gap-1"
                          title="Sắp xếp theo Phòng Ban"
                        >
                          <span>Phòng Ban</span>
                          {sortField === 'department' && (
                            sortDirection === 'asc' ? <ArrowUp className="w-3 h-3 text-purple-600" /> : <ArrowDown className="w-3 h-3 text-purple-600" />
                          )}
                        </span>
                        <span>/</span>
                        <span
                          onClick={() => handleToggleSort('position')}
                          className="cursor-pointer hover:text-purple-700 transition-colors inline-flex items-center gap-1"
                          title="Sắp xếp theo Chức Vụ"
                        >
                          <span>Chức Vụ</span>
                          {sortField === 'position' && (
                            sortDirection === 'asc' ? <ArrowUp className="w-3 h-3 text-purple-600" /> : <ArrowDown className="w-3 h-3 text-purple-600" />
                          )}
                        </span>
                      </div>
                    </th>
                    <th className="px-4 py-3 text-center">Bắt Đầu Đóng</th>
                    <th className="px-4 py-3 text-center">Tham Gia</th>
                    <th className="px-4 py-3 text-right">Lương Đóng BHXH</th>
                    <th className="px-4 py-3 text-center">Quá Trình Đóng</th>
                    <th className="px-4 py-3 text-right text-red-600 font-bold">NLĐ Trích ({empTotalRate}%)</th>
                    <th className="px-4 py-3 text-right text-blue-600 font-bold">DN Đóng ({erTotalRate}%)</th>
                    <th className="px-4 py-3 text-right font-black text-purple-900">Tổng Nộp ({overallTotalRate}%)</th>
                    <th className="px-4 py-3">Ghi Chú</th>
                    <th className="px-4 py-3 text-right">Thao Tác</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredEmployees.length === 0 ? (
                    <tr>
                      <td colSpan={canEditEmployees ? 15 : 14} className="px-4 py-8 text-center text-slate-400">
                        Không tìm thấy nhân viên nào phù hợp bộ lọc.
                      </td>
                    </tr>
                  ) : (
                    filteredEmployees.map(emp => {
                      const ins = insurances.find(i => i.employeeId === emp.id) || {
                        id: `ins-${emp.id}`,
                        employeeId: emp.id,
                        isParticipating: true,
                        insuranceSalary: emp.baseSalary,
                        startDate: '',
                        history: [],
                        note: ''
                      };

                      const isDuplicateCccd = emp.idCardNumber ? duplicateIdCards.has(emp.idCardNumber.trim()) : false;
                      const isEditing = editingId === ins.id;
                      
                      const { salary: effectiveSalary, isParticipating: participatesThisMonth, note: historyNote } = getEffectiveInsuranceSalaryForMonth(
                        ins,
                        emp,
                        selectedMonth,
                        selectedYear
                      );

                      const salary = (ins.isParticipating && participatesThisMonth)
                        ? (isEditing ? Number(editValues.insuranceSalary) || 0 : effectiveSalary)
                        : 0;
                      
                      const currentEmpRate = isEditing 
                        ? (editValues.useCustomRates 
                            ? ((editValues.customSocialRate || 0) + (editValues.customHealthRate || 0) + (editValues.customUnempRate || 0))
                            : empTotalRate)
                        : ((ins.customSocialRate ?? settings.socialInsRateEmployee) + 
                           (ins.customHealthRate ?? settings.healthInsRateEmployee) + 
                           (ins.customUnempRate ?? settings.unemploymentInsRateEmployee));

                      const empCost = Math.round(salary * (currentEmpRate / 100));
                      const erCost = Math.round(salary * (erTotalRate / 100));
                      const totalCost = empCost + erCost;

                      const hasCustomRates = ins.customSocialRate !== undefined || ins.customHealthRate !== undefined || ins.customUnempRate !== undefined;
                      const historyCount = ins.history?.length || 0;
                      const isResigned = isEmployeeResignedForSelectedMonth(emp);

                      return (
                        <tr
                          key={emp.id}
                          className={`transition-colors ${
                            selectedEmpIds.has(emp.id)
                              ? 'bg-purple-50/45 hover:bg-purple-50/75'
                              : isResigned
                              ? 'bg-rose-50/40 hover:bg-rose-50/70'
                              : 'hover:bg-slate-50/80'
                          }`}
                        >
                          {canEditEmployees && (
                            <td className="px-3 py-3 text-center">
                              <input
                                type="checkbox"
                                checked={selectedEmpIds.has(emp.id)}
                                onChange={() => {
                                  setSelectedEmpIds(prev => {
                                    const next = new Set(prev);
                                    if (next.has(emp.id)) next.delete(emp.id);
                                    else next.add(emp.id);
                                    return next;
                                  });
                                }}
                                className="rounded border-slate-300 text-purple-600 focus:ring-purple-500 cursor-pointer"
                              />
                            </td>
                          )}
                          {/* Thay đổi vị trí / Thứ tự */}
                          <td className="px-2 py-3 text-center">
                            <div className="flex items-center justify-center gap-1">
                              <span className="font-mono text-[11px] font-bold text-slate-400 w-5 text-right">
                                #{employees.findIndex(e => e.id === emp.id) + 1}
                              </span>
                              {canEditEmployees && onReorderEmployees && (
                                <div className="flex flex-col gap-0.5">
                                  <button
                                    type="button"
                                    onClick={() => handleMoveEmployee(emp.id, 'up')}
                                    disabled={employees.findIndex(e => e.id === emp.id) === 0}
                                    className="p-0.5 text-slate-400 hover:text-purple-700 hover:bg-purple-50 rounded disabled:opacity-20 disabled:hover:bg-transparent cursor-pointer"
                                    title="Di chuyển lên trên"
                                  >
                                    <ChevronUp className="w-3.5 h-3.5" />
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => handleMoveEmployee(emp.id, 'down')}
                                    disabled={employees.findIndex(e => e.id === emp.id) === employees.length - 1}
                                    className="p-0.5 text-slate-400 hover:text-purple-700 hover:bg-purple-50 rounded disabled:opacity-20 disabled:hover:bg-transparent cursor-pointer"
                                    title="Di chuyển xuống dưới"
                                  >
                                    <ChevronDown className="w-3.5 h-3.5" />
                                  </button>
                                </div>
                              )}
                            </div>
                          </td>
                          <td className="px-4 py-3 font-mono font-bold text-slate-900">{emp.employeeCode}</td>
                          <td className="px-4 py-3 font-mono">
                            <div className="font-semibold text-slate-900">{emp.idCardNumber || '—'}</div>
                            {isDuplicateCccd && (
                              <span 
                                className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-amber-100 text-amber-900 border border-amber-300 font-extrabold text-[9px] mt-0.5 whitespace-nowrap shadow-2xs"
                                title="Số CCCD của người lao động này trùng với một mã nhân viên khác"
                              >
                                <AlertTriangle className="w-2.5 h-2.5 text-amber-700" />
                                Trùng CCCD
                              </span>
                            )}
                          </td>
                          <td className="px-4 py-3 font-bold text-slate-800">
                            <div className={isResigned ? 'text-slate-600' : ''}>{emp.fullName}</div>
                            <div className="flex flex-wrap items-center gap-1 mt-0.5">
                              {isResigned && (
                                <span
                                  className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-rose-100 text-rose-800 border border-rose-200 font-bold text-[10px] whitespace-nowrap"
                                  title={emp.resignationDate ? `Đã nghỉ việc ngày ${emp.resignationDate}` : 'Người lao động đã nghỉ việc'}
                                >
                                  <UserX className="w-3 h-3 text-rose-700 shrink-0" />
                                  Đã nghỉ việc{emp.resignationDate ? ` · ${emp.resignationDate}` : ''}
                                </span>
                              )}
                              {hasCustomRates && !isEditing && (
                                <span className="text-[10px] text-amber-700 bg-amber-50 px-1.5 py-0.5 rounded font-medium">
                                  Tỷ lệ riêng ({currentEmpRate.toFixed(1)}%)
                                </span>
                              )}
                            </div>
                          </td>
                          <td className="px-4 py-3 text-slate-600">
                            <div className="font-medium text-slate-800">{depMap.get(emp.departmentId) || '—'}</div>
                            <div className="text-[11px] text-slate-400">{posMap.get(emp.positionId) || '—'}</div>
                          </td>
                          <td className="px-4 py-3 text-center">
                            {isEditing ? (
                              <input
                                type="month"
                                value={editValues.startDate}
                                onChange={e => setEditValues({ ...editValues, startDate: e.target.value })}
                                className="w-28 px-2 py-1 border border-slate-300 rounded font-mono text-xs focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                              />
                            ) : (
                              ins.startDate ? (
                                <span className="inline-flex items-center gap-1 font-mono text-[11px] font-semibold text-slate-700 bg-slate-100 px-2 py-0.5 rounded border border-slate-200">
                                  <Calendar className="w-3 h-3 text-emerald-600 shrink-0" />
                                  <span>{ins.startDate}</span>
                                </span>
                              ) : (
                                <span className="text-slate-400 italic text-[11px]">Chưa đặt</span>
                              )
                            )}
                          </td>
                          <td className="px-4 py-3 text-center">
                            {isEditing ? (
                              <input
                                type="checkbox"
                                checked={editValues.isParticipating}
                                onChange={e => setEditValues({ ...editValues, isParticipating: e.target.checked })}
                                className="w-4 h-4 rounded text-emerald-600 focus:ring-emerald-500 cursor-pointer"
                              />
                            ) : (
                              <span className={`px-2 py-0.5 rounded-full font-bold text-[10px] ${
                                ins.isParticipating ? 'bg-emerald-100 text-emerald-800' : 'bg-slate-100 text-slate-500'
                              }`}>
                                {ins.isParticipating ? 'Tham gia' : 'Miễn đóng'}
                              </span>
                            )}
                          </td>
                          <td className="px-4 py-3 text-right font-mono font-semibold">
                            {isEditing ? (
                              <input
                                type="number"
                                step={1}
                                min={0}
                                value={editValues.insuranceSalary}
                                onChange={e => setEditValues({ ...editValues, insuranceSalary: Number(e.target.value) })}
                                className="w-28 px-2 py-1 border border-slate-300 rounded font-mono text-right text-xs focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                              />
                            ) : (
                              <div>
                                <div>{formatVND(salary)}</div>
                                {ins.history && ins.history.length > 0 && (
                                  <span 
                                    className="inline-block text-[9px] font-sans font-bold text-purple-700 bg-purple-50 px-1.5 py-0.2 rounded mt-0.5 border border-purple-200"
                                    title={historyNote || `Lương đóng áp dụng cho kỳ Tháng ${selectedMonth}/${selectedYear} theo Quá trình đóng BHXH`}
                                  >
                                    Theo quá trình
                                  </span>
                                )}
                              </div>
                            )}
                          </td>
                          <td className="px-4 py-3 text-center">
                            {(() => {
                              const insOverlap = insuranceOverlapMap.get(emp.id);
                              return (
                                <button
                                  type="button"
                                  onClick={() => handleOpenHistory(emp, ins)}
                                  className={`inline-flex items-center gap-1 px-2.5 py-1 border rounded-lg text-xs font-semibold transition-colors cursor-pointer ${
                                    insOverlap
                                      ? 'bg-amber-50 hover:bg-amber-100 text-amber-900 border-amber-300'
                                      : 'bg-emerald-50 hover:bg-emerald-100 text-emerald-800 border-emerald-200'
                                  }`}
                                  title={insOverlap ? `Cảnh báo trùng thời gian: ${insOverlap.summaryMessage}` : 'Xem và chỉnh sửa các mức đóng BHXH theo từng giai đoạn cụ thể'}
                                >
                                  {insOverlap ? (
                                    <AlertTriangle className="w-3.5 h-3.5 text-amber-600 shrink-0" />
                                  ) : (
                                    <History className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                                  )}
                                  <span>{historyCount > 0 ? `${historyCount} giai đoạn` : 'Tạo quá trình'}</span>
                                  {insOverlap && (
                                    <span className="px-1 py-0.2 bg-amber-200 text-amber-950 rounded text-[9px] font-bold">Trùng</span>
                                  )}
                                </button>
                              );
                            })()}
                          </td>
                          <td className="px-4 py-3 text-right font-mono font-bold text-red-600">
                            {formatVND(empCost)}
                          </td>
                          <td className="px-4 py-3 text-right font-mono font-bold text-blue-600">
                            {formatVND(erCost)}
                          </td>
                          <td className="px-4 py-3 text-right font-mono font-black text-purple-900">
                            {formatVND(totalCost)}
                          </td>
                          <td className="px-4 py-3 text-slate-500">
                            {isEditing ? (
                              <div className="space-y-1.5">
                                <input
                                  type="text"
                                  placeholder="Ghi chú..."
                                  value={editValues.note}
                                  onChange={e => setEditValues({ ...editValues, note: e.target.value })}
                                  className="w-full px-2 py-1 border border-slate-300 rounded text-xs"
                                />
                                <label className="flex items-center gap-1.5 text-[11px] text-slate-700 cursor-pointer">
                                  <input
                                    type="checkbox"
                                    checked={editValues.useCustomRates}
                                    onChange={e => setEditValues({ ...editValues, useCustomRates: e.target.checked })}
                                    className="rounded text-emerald-600 cursor-pointer"
                                  />
                                  <span>Tùy chỉnh tỷ lệ NLĐ riêng</span>
                                </label>
                                {editValues.useCustomRates && (
                                  <div className="grid grid-cols-3 gap-1 text-[10px]">
                                    <div>
                                      <span className="text-slate-500">BHXH:</span>
                                      <input
                                        type="number"
                                        step={0.1}
                                        value={editValues.customSocialRate}
                                        onChange={e => setEditValues({ ...editValues, customSocialRate: Number(e.target.value) })}
                                        className="w-full px-1 py-0.5 border border-slate-300 rounded font-mono"
                                      />
                                    </div>
                                    <div>
                                      <span className="text-slate-500">BHYT:</span>
                                      <input
                                        type="number"
                                        step={0.1}
                                        value={editValues.customHealthRate}
                                        onChange={e => setEditValues({ ...editValues, customHealthRate: Number(e.target.value) })}
                                        className="w-full px-1 py-0.5 border border-slate-300 rounded font-mono"
                                      />
                                    </div>
                                    <div>
                                      <span className="text-slate-500">BHTN:</span>
                                      <input
                                        type="number"
                                        step={0.1}
                                        value={editValues.customUnempRate}
                                        onChange={e => setEditValues({ ...editValues, customUnempRate: Number(e.target.value) })}
                                        className="w-full px-1 py-0.5 border border-slate-300 rounded font-mono"
                                      />
                                    </div>
                                  </div>
                                )}
                              </div>
                            ) : (
                              ins.note || '-'
                            )}
                          </td>
                          <td className="px-4 py-3 text-right">
                            {canEditEmployees && (
                              isEditing ? (
                                <div className="flex items-center justify-end gap-1">
                                  <button
                                    onClick={() => saveEdit(ins)}
                                    className="p-1.5 text-emerald-600 hover:bg-emerald-50 rounded-lg cursor-pointer transition-colors"
                                    title="Lưu"
                                  >
                                    <Check className="w-4 h-4" />
                                  </button>
                                  <button
                                    onClick={() => setEditingId(null)}
                                    className="p-1.5 text-slate-400 hover:bg-slate-100 rounded-lg cursor-pointer transition-colors"
                                    title="Hủy"
                                  >
                                    <X className="w-4 h-4" />
                                  </button>
                                </div>
                              ) : (
                                <div className="flex items-center justify-end gap-1">
                                  <button
                                    onClick={() => handleOpenHistory(emp, ins)}
                                    className="p-1.5 text-emerald-600 hover:bg-emerald-50 rounded-lg cursor-pointer transition-colors"
                                    title="Quá trình & mức đóng BHXH từng thời gian"
                                  >
                                    <History className="w-4 h-4" />
                                  </button>
                                  <button
                                    onClick={() => startEdit(ins)}
                                    className="p-1.5 text-blue-600 hover:bg-blue-50 rounded-lg cursor-pointer transition-colors"
                                    title="Điều chỉnh nhanh hàng này"
                                  >
                                    <Edit2 className="w-4 h-4" />
                                  </button>
                                </div>
                              )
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

      {/* CHẾ ĐỘ 2: BÁO CÁO ĐÓNG BHXH CẢ NĂM (12 THÁNG) */}
      {activeTab === 'annual' && (
        <div className="space-y-6 animate-in fade-in duration-150">
          {/* Header Báo Cáo Năm */}
          <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-4 bg-white p-5 rounded-2xl border border-slate-200 shadow-xs">
            <div>
              <div className="flex items-center gap-2 flex-wrap">
                <h2 className="text-xl font-black text-slate-900 tracking-tight">
                  Báo Cáo Đóng Bảo Hiểm Xã Hội Cả Năm {selectedYear}
                </h2>
                <span className="px-2.5 py-0.5 rounded-full text-xs font-bold bg-purple-50 text-purple-700 border border-purple-200">
                  {annualParticipatingCount} / {annualInsuranceData.length} người tham gia
                </span>
              </div>
              <p className="text-xs text-slate-500 mt-1">
                Theo dõi diễn biến trích nộp 12 tháng, đối soát số tiền NLĐ đóng (10.5%) và Doanh nghiệp đóng (23.5%) cả năm
              </p>
            </div>

            <div className="flex items-center gap-2.5 flex-wrap">
              {canExportData && (
                <>
                  <button
                    onClick={() => setIsAnnualPrintModalOpen(true)}
                    className="flex items-center gap-1.5 px-3.5 py-2 bg-slate-100 hover:bg-slate-200 text-slate-800 border border-slate-300 font-semibold text-xs rounded-xl transition-colors cursor-pointer"
                    title="In báo cáo đóng BHXH cả năm (A4 Ngang)"
                  >
                    <Printer className="w-4 h-4 text-purple-600" />
                    <span>In Báo Cáo Năm BHXH</span>
                  </button>

                  <button
                    onClick={handleExportAnnualExcel}
                    className="flex items-center gap-1.5 px-3.5 py-2 bg-purple-50 hover:bg-purple-100 text-purple-800 border border-purple-200 font-semibold text-xs rounded-xl transition-colors cursor-pointer"
                  >
                    <Download className="w-4 h-4 text-purple-600" />
                    <span>Xuất Excel Báo Cáo Năm</span>
                  </button>
                </>
              )}
            </div>
          </div>

          {/* Annual KPI Cards */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4 text-xs">
            <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-xs">
              <span className="text-slate-500 font-semibold uppercase tracking-wider block">Người Tham Gia Năm</span>
              <div className="text-xl font-black text-slate-900 mt-1">
                {annualParticipatingCount} / {annualInsuranceData.length} nhân sự
              </div>
              <span className="text-purple-600 font-medium mt-0.5 block">
                {Math.round((annualParticipatingCount / (annualInsuranceData.length || 1)) * 100)}% quân số năm {selectedYear}
              </span>
            </div>

            <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-xs">
              <span className="text-slate-500 font-semibold uppercase tracking-wider block">Tổng Quỹ Lương Năm</span>
              <div className="text-xl font-black font-mono text-slate-900 mt-1">
                {formatVND(annualGrandSalary)}
              </div>
              <span className="text-slate-400 mt-0.5 block">Căn cứ trích nộp cả năm</span>
            </div>

            <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-xs">
              <div className="flex items-center justify-between">
                <span className="text-slate-500 font-semibold uppercase tracking-wider block">NLĐ Đóng ({empTotalRate}%)</span>
                <span className="text-[10px] px-1.5 py-0.5 bg-red-100 text-red-700 font-bold rounded">Trừ lương năm</span>
              </div>
              <div className="text-xl font-black font-mono text-red-600 mt-1">
                {formatVND(annualGrandEmpTotal)}
              </div>
              <span className="text-slate-500 mt-0.5 block">BHXH {settings.socialInsRateEmployee}% • BHYT {settings.healthInsRateEmployee}% • BHTN {settings.unemploymentInsRateEmployee}%</span>
            </div>

            <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-xs">
              <div className="flex items-center justify-between">
                <span className="text-slate-500 font-semibold uppercase tracking-wider block">DN Đóng ({erTotalRate}%)</span>
                <span className="text-[10px] px-1.5 py-0.5 bg-blue-100 text-blue-700 font-bold rounded">Chi phí DN năm</span>
              </div>
              <div className="text-xl font-black font-mono text-blue-600 mt-1">
                {formatVND(annualGrandErTotal)}
              </div>
              <span className="text-slate-500 mt-0.5 block">BHXH {settings.socialInsRateEmployer}% • BHYT {settings.healthInsRateEmployer}% • BHTN {settings.unemploymentInsRateEmployer}% • KPCĐ {settings.tradeUnionRateEmployer}%</span>
            </div>
          </div>

          {/* Banner: Tỷ lệ áp dụng theo từng thời điểm trong năm */}
          {applicablePeriodsForYear.length > 0 && (
            <div className="p-3.5 bg-purple-50 rounded-2xl border border-purple-200 flex flex-col md:flex-row items-start md:items-center justify-between gap-3 text-xs shadow-2xs">
              <div className="flex items-start md:items-center gap-2.5">
                <div className="p-1.5 bg-purple-200 text-purple-800 rounded-lg shrink-0 mt-0.5 md:mt-0">
                  <CalendarRange className="w-4 h-4" />
                </div>
                <div>
                  <div className="font-bold text-purple-950 flex items-center gap-2 flex-wrap">
                    <span>Căn Cứ Tỷ Lệ Trích Đóng Năm {selectedYear} ({applicablePeriodsForYear.length} giai đoạn):</span>
                    {applicablePeriodsForYear.map(p => {
                      const empSum = Number(((p.socialInsRateEmployee || 0) + (p.healthInsRateEmployee || 0) + (p.unemploymentInsRateEmployee || 0)).toFixed(1));
                      const erSum = Number(((p.socialInsRateEmployer || 0) + (p.healthInsRateEmployer || 0) + (p.unemploymentInsRateEmployer || 0) + (p.tradeUnionRateEmployer || 0)).toFixed(1));
                      const tot = Number((empSum + erSum).toFixed(1));
                      return (
                        <span key={p.id} className="px-2 py-0.5 bg-white border border-purple-300 rounded-lg text-purple-900 font-medium text-[11px] shadow-2xs">
                          <strong>{p.name || 'Giai đoạn'}</strong>: {p.fromMonth} → {p.toMonth || 'nay'} (NLĐ: <strong>{empSum}%</strong>, DN: <strong>{erSum}%</strong>, Tổng: <strong>{tot}%</strong>)
                        </span>
                      );
                    })}
                  </div>
                  <p className="text-[11px] text-purple-700 mt-0.5">
                    Hệ thống đã tổng hợp số liệu trích nộp từng tháng chính xác tuyệt đối theo đúng tỷ lệ có hiệu lực của từng thời điểm.
                  </p>
                </div>
              </div>
            </div>
          )}

          {/* Filter Bar & Mode Toggle */}
          <div className="bg-white p-4 rounded-2xl border border-slate-200 shadow-xs flex flex-col md:flex-row items-center justify-between gap-4">
            <div className="flex items-center gap-3 w-full md:w-auto flex-wrap">
              {/* Year Selector */}
              <div className="flex items-center gap-2">
                <Calendar className="w-4 h-4 text-purple-600 shrink-0" />
                <span className="text-xs font-bold text-slate-700">Năm:</span>
                <select
                  value={selectedYear}
                  onChange={e => {
                    if (e.target.value === 'custom') {
                      const input = window.prompt('Nhập năm báo cáo trích nộp BHXH (VD: 2022, 2030):', String(selectedYear));
                      const yr = parseInt(input || '', 10);
                      if (yr >= 1990 && yr <= 2100) {
                        setSelectedYear(yr);
                      }
                      return;
                    }
                    setSelectedYear(Number(e.target.value));
                  }}
                  className="px-3 py-1.5 bg-slate-50 border border-slate-300 rounded-xl text-xs font-bold text-purple-900 cursor-pointer focus:ring-2 focus:ring-purple-500"
                >
                  {getAvailableYears(selectedYear).map(y => (
                    <option key={y} value={y}>Năm {y}</option>
                  ))}
                  <option value="custom">+ Khác...</option>
                </select>
              </div>

              {/* Department Filter */}
              <div className="flex items-center gap-2">
                <Building2 className="w-4 h-4 text-slate-400 shrink-0" />
                <select
                  value={filterDepartment}
                  onChange={e => setFilterDepartment(e.target.value)}
                  className="px-3 py-1.5 bg-slate-50 border border-slate-300 rounded-xl text-xs font-semibold text-slate-700 cursor-pointer"
                >
                  <option value="all">Tất cả phòng ban</option>
                  {buildDepartmentHierarchy(settings.departments).map(item => (
                    <option key={item.department.id} value={item.department.id}>
                      {getDepartmentOptionLabel(item)}
                    </option>
                  ))}
                </select>
              </div>

              <select
                value={filterWorkStatus}
                onChange={e => setFilterWorkStatus(e.target.value as 'all' | 'active' | 'resigned')}
                className={`px-3 py-1.5 border rounded-xl text-xs font-semibold cursor-pointer ${
                  filterWorkStatus === 'resigned'
                    ? 'bg-rose-50 border-rose-300 text-rose-800'
                    : 'bg-slate-50 border-slate-300 text-slate-700'
                }`}
              >
                <option value="all">Tất cả trạng thái NLĐ</option>
                <option value="active">Đang làm việc</option>
                <option value="resigned">Đã nghỉ việc ({resignedEmployeesCount})</option>
              </select>

              {/* Search input */}
              <div className="relative min-w-[200px]">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  placeholder="Tìm theo họ tên, mã NV, CCCD..."
                  value={searchTerm}
                  onChange={e => setSearchTerm(e.target.value)}
                  className="w-full pl-8 pr-3 py-1.5 bg-slate-50 border border-slate-300 rounded-xl text-xs focus:ring-2 focus:ring-purple-500 focus:outline-none"
                />
              </div>
            </div>

            {/* Mode Switcher */}
            <div className="flex flex-wrap items-center bg-slate-100 p-1 rounded-xl text-xs font-semibold shrink-0 gap-1">
              <button
                type="button"
                onClick={() => setAnnualViewMode('12_months')}
                className={`flex items-center gap-1.5 px-3 py-1.5 rounded-lg transition-all cursor-pointer ${
                  annualViewMode === '12_months'
                    ? 'bg-white text-purple-900 shadow-xs font-bold'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <Layers className="w-3.5 h-3.5" />
                <span>12 Tháng Nộp</span>
              </button>
              <button
                type="button"
                onClick={() => setAnnualViewMode('salary_12_months')}
                className={`flex items-center gap-1.5 px-3 py-1.5 rounded-lg transition-all cursor-pointer ${
                  annualViewMode === 'salary_12_months'
                    ? 'bg-white text-purple-900 shadow-xs font-bold'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <TrendingUp className="w-3.5 h-3.5" />
                <span>Mức Lương Đóng BHXH 12 Tháng</span>
              </button>
              <button
                type="button"
                onClick={() => setAnnualViewMode('funds_breakdown')}
                className={`flex items-center gap-1.5 px-3 py-1.5 rounded-lg transition-all cursor-pointer ${
                  annualViewMode === 'funds_breakdown'
                    ? 'bg-white text-purple-900 shadow-xs font-bold'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <DollarSign className="w-3.5 h-3.5" />
                <span>Chi Tiết Các Quỹ</span>
              </button>
            </div>
          </div>

          {/* Table: View Mode 1 - 12 Months & View Mode 1B - 12 Months Insurance Salary */}
          {(annualViewMode === '12_months' || annualViewMode === 'salary_12_months') && (
            <div className="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-xs text-center border-collapse">
                  <thead className="bg-slate-50 text-slate-700 font-semibold border-b border-slate-200">
                    <tr>
                      <th className="p-2 border-r border-slate-200 w-10" rowSpan={2}>STT</th>
                      <th className="p-2 border-r border-slate-200 text-left min-w-[70px]" rowSpan={2}>Mã NV</th>
                      <th className="p-2 border-r border-slate-200 text-center min-w-[95px]" rowSpan={2}>Số CCCD</th>
                      <th className="p-2 border-r border-slate-200 text-left min-w-[130px]" rowSpan={2}>Họ và Tên</th>
                      <th className="p-2 border-r border-slate-200 text-left min-w-[100px]" rowSpan={2}>Phòng Ban</th>
                      <th
                        className={`p-1 border-b border-slate-200 text-center font-bold ${
                          annualViewMode === 'salary_12_months'
                            ? 'bg-emerald-50 text-emerald-950'
                            : 'bg-purple-50 text-purple-950'
                        }`}
                        colSpan={12}
                      >
                        {annualViewMode === 'salary_12_months'
                          ? `Mức Lương Đóng BHXH 12 Tháng Năm ${selectedYear} (VNĐ)`
                          : `Số Tiền Trích Nộp BHXH 12 Tháng Năm ${selectedYear} (VNĐ)`}
                      </th>
                      <th className="p-2 border-l border-slate-200 min-w-[90px] bg-slate-100" rowSpan={2}>Quỹ Lương Năm</th>
                      <th className="p-2 border-l border-slate-200 min-w-[85px] bg-red-50 text-red-900" rowSpan={2}>NLĐ Đóng ({empTotalRate}%)</th>
                      <th className="p-2 border-l border-slate-200 min-w-[85px] bg-blue-50 text-blue-900" rowSpan={2}>DN Đóng ({erTotalRate}%)</th>
                      <th className="p-2 border-l border-slate-200 min-w-[95px] bg-purple-100 text-purple-950 font-black" rowSpan={2}>Tổng Nộp Cả Năm</th>
                      <th
                        className="p-2 border-l border-slate-200 min-w-[80px]"
                        rowSpan={2}
                        title={annualViewMode === 'salary_12_months' ? 'Mức lương đóng BHXH bình quân các tháng có tham gia trong năm' : 'Số tiền trích nộp BHXH bình quân các tháng có tham gia trong năm'}
                      >
                        Bình Quân / Tháng
                      </th>
                    </tr>
                    <tr className="bg-slate-100 text-[10px] text-slate-600 font-semibold">
                      <th className="p-1 border-r border-slate-200 min-w-[48px]">T1</th>
                      <th className="p-1 border-r border-slate-200 min-w-[48px]">T2</th>
                      <th className="p-1 border-r border-slate-200 min-w-[48px]">T3</th>
                      <th className="p-1 border-r border-slate-200 min-w-[48px]">T4</th>
                      <th className="p-1 border-r border-slate-200 min-w-[48px]">T5</th>
                      <th className="p-1 border-r border-slate-200 min-w-[48px]">T6</th>
                      <th className="p-1 border-r border-slate-200 min-w-[48px]">T7</th>
                      <th className="p-1 border-r border-slate-200 min-w-[48px]">T8</th>
                      <th className="p-1 border-r border-slate-200 min-w-[48px]">T9</th>
                      <th className="p-1 border-r border-slate-200 min-w-[48px]">T10</th>
                      <th className="p-1 border-r border-slate-200 min-w-[48px]">T11</th>
                      <th className="p-1 border-r border-slate-200 min-w-[48px]">T12</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {filteredAnnualData.length === 0 ? (
                      <tr>
                        <td colSpan={22} className="p-8 text-center text-slate-400">
                          Không tìm thấy nhân viên nào phù hợp bộ lọc.
                        </td>
                      </tr>
                    ) : (
                      filteredAnnualData.map((row, idx) => {
                        const isDuplicateCccd = row.employee.idCardNumber ? duplicateIdCards.has(row.employee.idCardNumber.trim()) : false;
                        const avgMonthlySalary = row.activeMonthsCount > 0 ? Math.round(row.totalInsuranceSalaryYear / row.activeMonthsCount) : 0;
                        const isResigned = row.employee.workStatus === 'resigned';

                        return (
                          <tr
                            key={row.employee.id}
                            className={`transition-colors ${
                              isResigned ? 'bg-rose-50/35 hover:bg-rose-50/65' : 'hover:bg-slate-50/80'
                            }`}
                          >
                            <td className="p-2 text-center text-slate-400 font-mono">{idx + 1}</td>
                            <td className="p-2 font-mono font-bold text-slate-900 text-left border-r border-slate-100">{row.employee.employeeCode}</td>
                            <td className="p-2 font-mono text-center border-r border-slate-100">
                              <div className="font-semibold text-slate-900">{row.employee.idCardNumber || '—'}</div>
                              {isDuplicateCccd && (
                                <span 
                                  className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-amber-100 text-amber-900 border border-amber-300 font-extrabold text-[9px] mt-0.5 whitespace-nowrap shadow-2xs"
                                  title="Số CCCD của người lao động này trùng với một mã nhân viên khác"
                                >
                                  <AlertTriangle className="w-2.5 h-2.5 text-amber-700" />
                                  Trùng CCCD
                                </span>
                              )}
                            </td>
                            <td className="p-2 text-left font-bold text-slate-900 border-r border-slate-100">
                              <div className={isResigned ? 'text-slate-600' : ''}>{row.employee.fullName}</div>
                              {isResigned && (
                                <span
                                  className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-rose-100 text-rose-800 border border-rose-200 font-bold text-[9px] mt-0.5 whitespace-nowrap"
                                  title={row.employee.resignationDate ? `Đã nghỉ việc ngày ${row.employee.resignationDate}` : 'Người lao động đã nghỉ việc'}
                                >
                                  <UserX className="w-2.5 h-2.5 text-rose-700 shrink-0" />
                                  Đã nghỉ việc{row.employee.resignationDate ? ` · ${row.employee.resignationDate}` : ''}
                                </span>
                              )}
                            </td>
                            <td className="p-2 text-left text-slate-600 border-r border-slate-100">{row.departmentName}</td>

                            {/* 12 Months: Contribution vs Insurance Salary Base */}
                            {[1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12].map(m => {
                              const val = annualViewMode === 'salary_12_months' ? row.monthlySalary[m] : row.monthlyGrandTotal[m];
                              return (
                                <td
                                  key={m}
                                  className={`p-1 font-mono text-right text-[11px] border-r border-slate-100 ${
                                    annualViewMode === 'salary_12_months' && val ? 'text-emerald-900 font-medium' : ''
                                  }`}
                                >
                                  {val ? formatVND(val) : <span className="text-slate-300">-</span>}
                                </td>
                              );
                            })}

                            <td className="p-2 font-mono text-right font-semibold text-slate-800 bg-slate-50/50">
                              {formatVND(row.totalInsuranceSalaryYear)}
                            </td>
                            <td className="p-2 font-mono text-right font-bold text-red-600 bg-red-50/30">
                              {formatVND(row.totalEmpYear)}
                            </td>
                            <td className="p-2 font-mono text-right font-bold text-blue-600 bg-blue-50/30">
                              {formatVND(row.totalErYear)}
                            </td>
                            <td className="p-2 font-mono text-right font-black text-purple-950 bg-purple-50/50">
                              {formatVND(row.totalContributionYear)}
                            </td>
                            <td className="p-2 font-mono text-right font-semibold text-slate-700">
                              {formatVND(annualViewMode === 'salary_12_months' ? avgMonthlySalary : Math.round(row.avgMonthlyContribution))}
                            </td>
                          </tr>
                        );
                      })
                    )}

                    {/* Grand Total Row */}
                    <tr className="bg-slate-200 font-bold text-slate-900">
                      <td colSpan={5} className="p-2 text-center uppercase tracking-wide">
                        TỔNG CỘNG TOÀN CÔNG TY
                      </td>
                      {[1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12].map(m => {
                        const mTotal = filteredAnnualData.reduce(
                          (sum, d) => sum + ((annualViewMode === 'salary_12_months' ? d.monthlySalary[m] : d.monthlyGrandTotal[m]) || 0),
                          0
                        );
                        return (
                          <td key={m} className="p-1 font-mono text-right text-[11px]">
                            {mTotal ? formatVND(mTotal) : '-'}
                          </td>
                        );
                      })}
                      <td className="p-2 font-mono text-right font-black">
                        {formatVND(annualGrandSalary)}
                      </td>
                      <td className="p-2 font-mono text-right font-black text-red-700">
                        {formatVND(annualGrandEmpTotal)}
                      </td>
                      <td className="p-2 font-mono text-right font-black text-blue-700">
                        {formatVND(annualGrandErTotal)}
                      </td>
                      <td className="p-2 font-mono text-right font-black text-purple-950 bg-purple-200">
                        {formatVND(annualGrandTotal)}
                      </td>
                      <td className="p-2 font-mono text-right font-bold">
                        {formatVND(Math.round((annualViewMode === 'salary_12_months' ? annualGrandSalary : annualGrandTotal) / 12))}
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* Table: View Mode 2 - Detailed Funds Breakdown */}
          {annualViewMode === 'funds_breakdown' && (
            <div className="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-xs text-center border-collapse">
                  <thead className="bg-slate-50 text-slate-700 font-semibold border-b border-slate-200">
                    <tr>
                      <th rowSpan={2} className="p-2 border-r border-slate-200 w-10">STT</th>
                      <th rowSpan={2} className="p-2 border-r border-slate-200 text-left min-w-[70px]">Mã NV</th>
                      <th rowSpan={2} className="p-2 border-r border-slate-200 text-center min-w-[95px]">Số CCCD</th>
                      <th rowSpan={2} className="p-2 border-r border-slate-200 text-left min-w-[130px]">Họ và Tên</th>
                      <th rowSpan={2} className="p-2 border-r border-slate-200 text-left min-w-[100px]">Phòng Ban</th>
                      <th rowSpan={2} className="p-2 border-r border-slate-200 w-16 text-center">Số Tháng</th>
                      <th rowSpan={2} className="p-2 border-r border-slate-200 text-right min-w-[95px] bg-slate-100 font-bold">
                        Tổng Quỹ Lương Năm
                      </th>
                      <th colSpan={4} className="p-1 border-r border-slate-200 bg-red-50 text-red-950 font-bold">
                        Người Lao Động Đóng Cả Năm
                      </th>
                      <th colSpan={5} className="p-1 border-r border-slate-200 bg-blue-50 text-blue-950 font-bold">
                        Doanh Nghiệp Đóng Cả Năm
                      </th>
                      <th rowSpan={2} className="p-2 min-w-[100px] bg-purple-100 text-purple-950 font-black">
                        Tổng Nộp Cả Năm
                      </th>
                    </tr>
                    <tr className="text-[10px] font-semibold bg-slate-100">
                      <th className="p-1 border-r border-slate-200 min-w-[50px] text-red-900">BHXH {settings.socialInsRateEmployee}%</th>
                      <th className="p-1 border-r border-slate-200 min-w-[50px] text-red-900">BHYT {settings.healthInsRateEmployee}%</th>
                      <th className="p-1 border-r border-slate-200 min-w-[50px] text-red-900">BHTN {settings.unemploymentInsRateEmployee}%</th>
                      <th className="p-1 border-r border-slate-200 min-w-[60px] bg-red-100 font-bold text-red-950">Cộng NLĐ</th>
                      <th className="p-1 border-r border-slate-200 min-w-[55px] text-blue-900">BHXH {settings.socialInsRateEmployer}%</th>
                      <th className="p-1 border-r border-slate-200 min-w-[55px] text-blue-900">BHYT {settings.healthInsRateEmployer}%</th>
                      <th className="p-1 border-r border-slate-200 min-w-[50px] text-blue-900">BHTN {settings.unemploymentInsRateEmployer}%</th>
                      <th className="p-1 border-r border-slate-200 min-w-[50px] text-blue-900">KPCĐ {settings.tradeUnionRateEmployer}%</th>
                      <th className="p-1 border-r border-slate-200 min-w-[60px] bg-blue-100 font-bold text-blue-950">Cộng DN</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {filteredAnnualData.length === 0 ? (
                      <tr>
                        <td colSpan={17} className="p-8 text-center text-slate-400">
                          Không tìm thấy nhân viên nào phù hợp bộ lọc.
                        </td>
                      </tr>
                    ) : (
                      filteredAnnualData.map((row, idx) => {
                        const isDuplicateCccd = row.employee.idCardNumber ? duplicateIdCards.has(row.employee.idCardNumber.trim()) : false;
                        const isResigned = row.employee.workStatus === 'resigned';

                        return (
                          <tr
                            key={row.employee.id}
                            className={`transition-colors ${
                              isResigned ? 'bg-rose-50/35 hover:bg-rose-50/65' : 'hover:bg-slate-50/80'
                            }`}
                          >
                            <td className="p-2 text-center text-slate-400 font-mono">{idx + 1}</td>
                            <td className="p-2 font-mono font-bold text-slate-900 text-left border-r border-slate-100">{row.employee.employeeCode}</td>
                            <td className="p-2 font-mono text-center border-r border-slate-100">
                              <div className="font-semibold text-slate-900">{row.employee.idCardNumber || '—'}</div>
                              {isDuplicateCccd && (
                                <span 
                                  className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-amber-100 text-amber-900 border border-amber-300 font-extrabold text-[9px] mt-0.5 whitespace-nowrap shadow-2xs"
                                  title="Số CCCD của người lao động này trùng với một mã nhân viên khác"
                                >
                                  <AlertTriangle className="w-2.5 h-2.5 text-amber-700" />
                                  Trùng CCCD
                                </span>
                              )}
                            </td>
                            <td className="p-2 text-left font-bold text-slate-900 border-r border-slate-100">
                              <div className={isResigned ? 'text-slate-600' : ''}>{row.employee.fullName}</div>
                              {isResigned && (
                                <span
                                  className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-rose-100 text-rose-800 border border-rose-200 font-bold text-[9px] mt-0.5 whitespace-nowrap"
                                  title={row.employee.resignationDate ? `Đã nghỉ việc ngày ${row.employee.resignationDate}` : 'Người lao động đã nghỉ việc'}
                                >
                                  <UserX className="w-2.5 h-2.5 text-rose-700 shrink-0" />
                                  Đã nghỉ việc{row.employee.resignationDate ? ` · ${row.employee.resignationDate}` : ''}
                                </span>
                              )}
                            </td>
                            <td className="p-2 text-left text-slate-600 border-r border-slate-100">{row.departmentName}</td>
                            <td className="p-2 font-mono text-center border-r border-slate-100">{row.activeMonthsCount}</td>
                            <td className="p-2 font-mono text-right font-semibold bg-slate-50 border-r border-slate-100">
                              {formatVND(row.totalInsuranceSalaryYear)}
                            </td>

                            {/* Emp */}
                            <td className="p-2 font-mono text-right border-r border-slate-100">{formatVND(row.totalSocEmpYear)}</td>
                            <td className="p-2 font-mono text-right border-r border-slate-100">{formatVND(row.totalMedEmpYear)}</td>
                            <td className="p-2 font-mono text-right border-r border-slate-100">{formatVND(row.totalUnempEmpYear)}</td>
                            <td className="p-2 font-mono text-right font-bold text-red-700 bg-red-50/50 border-r border-slate-100">
                              {formatVND(row.totalEmpYear)}
                            </td>

                            {/* Er */}
                            <td className="p-2 font-mono text-right border-r border-slate-100">{formatVND(row.totalSocErYear)}</td>
                            <td className="p-2 font-mono text-right border-r border-slate-100">{formatVND(row.totalMedErYear)}</td>
                            <td className="p-2 font-mono text-right border-r border-slate-100">{formatVND(row.totalUnempErYear)}</td>
                            <td className="p-2 font-mono text-right border-r border-slate-100">{formatVND(row.totalUnionErYear)}</td>
                            <td className="p-2 font-mono text-right font-bold text-blue-800 bg-blue-50/50 border-r border-slate-100">
                              {formatVND(row.totalErYear)}
                            </td>

                            {/* Total */}
                            <td className="p-2 font-mono text-right font-black text-purple-950 bg-purple-50">
                              {formatVND(row.totalContributionYear)}
                            </td>
                          </tr>
                        );
                      })
                    )}

                    {/* Summary row */}
                    <tr className="bg-slate-200 font-bold text-slate-900">
                      <td colSpan={6} className="p-2 text-center uppercase tracking-wide">
                        TỔNG CỘNG ({annualParticipatingCount} người tham gia)
                      </td>
                      <td className="p-2 text-right font-mono font-black">
                        {formatVND(annualGrandSalary)}
                      </td>
                      <td className="p-2 text-right font-mono">{formatVND(filteredAnnualData.reduce((sum, d) => sum + d.totalSocEmpYear, 0))}</td>
                      <td className="p-2 text-right font-mono">{formatVND(filteredAnnualData.reduce((sum, d) => sum + d.totalMedEmpYear, 0))}</td>
                      <td className="p-2 text-right font-mono">{formatVND(filteredAnnualData.reduce((sum, d) => sum + d.totalUnempEmpYear, 0))}</td>
                      <td className="p-2 text-right font-mono font-black text-red-700 bg-red-100">
                        {formatVND(annualGrandEmpTotal)}
                      </td>

                      <td className="p-2 text-right font-mono">{formatVND(filteredAnnualData.reduce((sum, d) => sum + d.totalSocErYear, 0))}</td>
                      <td className="p-2 text-right font-mono">{formatVND(filteredAnnualData.reduce((sum, d) => sum + d.totalMedErYear, 0))}</td>
                      <td className="p-2 text-right font-mono">{formatVND(filteredAnnualData.reduce((sum, d) => sum + d.totalUnempErYear, 0))}</td>
                      <td className="p-2 text-right font-mono">{formatVND(filteredAnnualData.reduce((sum, d) => sum + d.totalUnionErYear, 0))}</td>
                      <td className="p-2 text-right font-mono font-black text-blue-800 bg-blue-100">
                        {formatVND(annualGrandErTotal)}
                      </td>

                      <td className="p-2 text-right font-mono font-black text-purple-950 bg-purple-200">
                        {formatVND(annualGrandTotal)}
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>
      )}

      {/* Modal Quản Lý Quá Trình Đóng BHXH Từng Thời Gian Cụ Thể */}
      {historyTarget && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4 backdrop-blur-xs">
          <div className="bg-white rounded-2xl max-w-4xl w-full p-6 shadow-2xl border border-slate-200 animate-in fade-in zoom-in-95 duration-150 max-h-[92vh] overflow-y-auto">
            {/* Modal Header */}
            <div className="flex items-start justify-between pb-4 border-b border-slate-100">
              <div className="flex items-center gap-3">
                <div className="p-2.5 bg-emerald-100 rounded-xl text-emerald-700">
                  <History className="w-6 h-6" />
                </div>
                <div>
                  <h3 className="text-base font-bold text-slate-900 flex items-center gap-2">
                    <span>Quá Trình & Mức Đóng BHXH Từng Thời Gian Cụ Thể</span>
                    <span className="text-xs px-2 py-0.5 bg-emerald-100 text-emerald-800 rounded font-mono font-semibold">
                      {historyTarget.employee.employeeCode}
                    </span>
                  </h3>
                  <p className="text-xs text-slate-500 mt-0.5">
                    Nhân viên: <strong className="text-slate-800">{historyTarget.employee.fullName}</strong> • Phòng ban: {depMap.get(historyTarget.employee.departmentId) || 'Chưa xếp'} • CCCD: <span className="font-mono">{historyTarget.employee.idCardNumber}</span>
                  </p>
                </div>
              </div>
              <button
                onClick={() => setHistoryTarget(null)}
                className="p-1.5 text-slate-400 hover:text-slate-600 rounded-lg hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            {/* Notification message */}
            {historySuccessMsg && (
              <div className="mt-4 p-3 bg-emerald-50 border border-emerald-200 text-emerald-800 rounded-xl text-xs font-semibold flex items-center gap-2 animate-in fade-in">
                <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
                <span>{historySuccessMsg}</span>
              </div>
            )}

            <div className="mt-5 space-y-6 text-xs">
              {/* Card 1: Chỉnh sửa thời gian bắt đầu đóng BHXH & Mức hiện tại */}
              <div className="bg-slate-50 p-4 rounded-xl border border-slate-200 grid grid-cols-1 md:grid-cols-2 gap-4 items-center">
                <div>
                  <label className="block text-xs font-bold text-slate-800 mb-1.5 flex items-center gap-1.5">
                    <Calendar className="w-4 h-4 text-emerald-600" />
                    <span>Thời Gian Bắt Đầu Đóng BHXH</span>
                  </label>
                  <div className="flex items-center gap-2">
                    <input
                      type="month"
                      value={historyStartDate}
                      onChange={e => setHistoryStartDate(e.target.value)}
                      className="px-3 py-1.5 border border-slate-300 rounded-lg bg-white font-mono text-xs focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                    />
                    {canEditEmployees && (
                      <button
                        type="button"
                        onClick={handleSaveStartDate}
                        className="px-3 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white font-semibold rounded-lg text-xs transition-colors flex items-center gap-1 cursor-pointer"
                      >
                        <Save className="w-3.5 h-3.5" />
                        <span>Lưu Ngày Bắt Đầu</span>
                      </button>
                    )}
                  </div>
                  <span className="text-[11px] text-slate-500 mt-1 block">
                    Định dạng: Tháng/Năm bắt đầu phát sinh tham gia BHXH tại doanh nghiệp
                  </span>
                </div>

                <div className="flex items-center justify-between md:justify-end gap-6 bg-white p-3 rounded-lg border border-slate-200">
                  <div>
                    <span className="text-slate-500 block text-[11px]">Mức Đóng Hiện Tại:</span>
                    <span className="text-base font-black font-mono text-emerald-700">
                      {formatVND(historyTarget.insurance.insuranceSalary)}
                    </span>
                  </div>
                  <div className="text-right">
                    <span className="text-slate-500 block text-[11px]">Trạng thái:</span>
                    <span className={`inline-block px-2 py-0.5 rounded font-bold text-[10px] ${
                      historyTarget.insurance.isParticipating ? 'bg-emerald-100 text-emerald-800' : 'bg-slate-100 text-slate-600'
                    }`}>
                      {historyTarget.insurance.isParticipating ? 'Đang tham gia' : 'Miễn đóng'}
                    </span>
                  </div>
                </div>
              </div>

              {/* Card 2: Bảng danh sách các giai đoạn mức đóng */}
              <div>
                <div className="flex items-center justify-between mb-2">
                  <h4 className="font-bold text-slate-800 flex items-center gap-1.5">
                    <Clock className="w-4 h-4 text-emerald-600" />
                    <span>Lịch Sử Mức Lương Đóng BHXH Qua Các Thời Kỳ ({historyTarget.insurance.history?.length || 0} giai đoạn)</span>
                  </h4>
                  <span className="text-[11px] text-slate-400">Mức lương làm căn cứ trích nộp bảo hiểm qua từng giai đoạn</span>
                </div>

                {historyTargetOverlaps.hasOverlap && (
                  <PeriodOverlapAlert
                    className="mb-3"
                    title="Cảnh báo trùng thời gian trong Quá trình đóng BHXH"
                    message="Một số giai đoạn đóng BHXH của nhân viên này đang bị trùng khoảng thời gian:"
                    details={historyTargetOverlaps.pairs.map(
                      p => `${normalizeToMonthKey(p.first.fromMonth) || p.first.fromMonth} → ${p.first.toMonth || 'Nay'} trùng với ${normalizeToMonthKey(p.second.fromMonth) || p.second.fromMonth} → ${p.second.toMonth || 'Nay'} (${p.rangeLabel})`
                    )}
                  />
                )}

                <div className="border border-slate-200 rounded-xl overflow-hidden shadow-2xs">
                  <table className="w-full text-left text-xs">
                    <thead className="bg-slate-100 text-slate-700 font-semibold border-b border-slate-200">
                      <tr>
                        <th className="px-3 py-2.5">Thời Gian (Từ - Đến)</th>
                        <th className="px-3 py-2.5 text-right">Mức Lương Đóng BHXH</th>
                        <th className="px-3 py-2.5">Căn Cứ / Ghi Chú</th>
                        <th className="px-3 py-2.5 text-center">Trạng Thái</th>
                        {canEditEmployees && <th className="px-3 py-2.5 text-right">Thao Tác</th>}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 bg-white">
                      {(!historyTarget.insurance.history || historyTarget.insurance.history.length === 0) ? (
                        <tr>
                          <td colSpan={canEditEmployees ? 5 : 4} className="px-4 py-6 text-center text-slate-400">
                            Chưa có dữ liệu giai đoạn đóng BHXH nào. Hãy thêm giai đoạn đầu tiên bên dưới!
                          </td>
                        </tr>
                      ) : (
                        historyTarget.insurance.history.map((item, idx) => {
                          const isOngoing = !item.toMonth;
                          const isOverlap = historyTargetOverlaps.overlappingIndices.has(idx);
                          const overlapHints = historyTargetOverlaps.conflictMessagesByKey.get(item.id || `idx-${idx}`) || [];

                          return (
                            <tr
                              key={item.id}
                              className={`transition-colors ${
                                isOverlap
                                  ? 'bg-amber-50/80 hover:bg-amber-100/70'
                                  : isOngoing
                                    ? 'bg-emerald-50/30 hover:bg-slate-50'
                                    : 'hover:bg-slate-50'
                              }`}
                            >
                              <td className="px-3 py-2.5 font-mono font-semibold text-slate-800">
                                <span className="inline-flex items-center gap-1">
                                  <span>{item.fromMonth}</span>
                                  <ArrowRight className="w-3 h-3 text-slate-400" />
                                  <span className={isOngoing ? 'text-emerald-700 font-bold' : ''}>
                                    {isOngoing ? 'Đến nay' : item.toMonth}
                                  </span>
                                </span>
                                {isOverlap && (
                                  <div>
                                    <span
                                      className="inline-flex items-center gap-0.5 mt-1 px-1.5 py-0.5 bg-amber-200 text-amber-950 rounded text-[9px] font-sans font-bold"
                                      title={overlapHints.join(' | ')}
                                    >
                                      <AlertTriangle className="w-2.5 h-2.5" />
                                      <span>Trùng thời gian</span>
                                    </span>
                                  </div>
                                )}
                              </td>
                              <td className="px-3 py-2.5 text-right font-mono font-bold text-slate-900">
                                {formatVND(item.salary)}
                              </td>
                              <td className="px-3 py-2.5 text-slate-600 max-w-xs truncate">
                                {item.note || <span className="text-slate-300 italic">-</span>}
                              </td>
                              <td className="px-3 py-2.5 text-center">
                                <span className={`px-2 py-0.5 rounded-full text-[10px] font-bold ${
                                  isOngoing ? 'bg-emerald-100 text-emerald-800' : 'bg-slate-100 text-slate-600'
                                }`}>
                                  {isOngoing ? 'Đang áp dụng' : 'Đã kết thúc'}
                                </span>
                              </td>
                              {canEditEmployees && (
                                <td className="px-3 py-2.5 text-right">
                                  <div className="flex items-center justify-end gap-1">
                                    <button
                                      type="button"
                                      onClick={() => handleEditHistoryItem(item)}
                                      className="p-1 text-blue-600 hover:bg-blue-50 rounded cursor-pointer"
                                      title="Sửa giai đoạn này"
                                    >
                                      <Edit2 className="w-3.5 h-3.5" />
                                    </button>
                                    <button
                                      type="button"
                                      onClick={(e) => {
                                        e.stopPropagation();
                                        handleRequestDeleteHistoryItem(item, idx);
                                      }}
                                      className="p-1.5 text-rose-600 hover:text-rose-800 hover:bg-rose-50 rounded-lg cursor-pointer transition-colors"
                                      title="Xóa giai đoạn này"
                                    >
                                      <Trash2 className="w-3.5 h-3.5" />
                                    </button>
                                  </div>
                                </td>
                              )}
                            </tr>
                          );
                        })
                      )}
                    </tbody>
                  </table>
                </div>
              </div>

              {/* Card 3: Form Thêm / Sửa giai đoạn */}
              {canEditEmployees && (
                <div className="bg-slate-50 p-4 rounded-xl border border-slate-200">
                  <h4 className="font-bold text-slate-900 mb-3 flex items-center justify-between">
                    <span className="flex items-center gap-1.5">
                      {historyForm.editingId ? <Edit2 className="w-4 h-4 text-blue-600" /> : <Plus className="w-4 h-4 text-emerald-600" />}
                      <span>{historyForm.editingId ? 'Chỉnh Sửa Giai Đoạn Đóng BHXH' : 'Thêm Giai Đoạn Mức Đóng BHXH Mới'}</span>
                    </span>
                    {historyForm.editingId && (
                      <button
                        type="button"
                        onClick={() => {
                          setHistoryErrorMsg(null);
                          setConfirmInsuranceHistoryOverlap(false);
                          setHistoryForm({
                            editingId: null,
                            fromMonth: new Date().toISOString().slice(0, 7),
                            toMonth: '',
                            isOngoing: true,
                            salary: 10000000,
                            note: ''
                          });
                        }}
                        className="text-xs text-slate-500 hover:text-slate-800 underline cursor-pointer"
                      >
                        Hủy chế độ sửa
                      </button>
                    )}
                  </h4>

                  <form onSubmit={handleSaveHistoryItem} className="space-y-4">
                    <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-4 gap-3">
                      <div>
                        <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                          Từ Tháng (Bắt đầu) *
                        </label>
                        <input
                          type="month"
                          required
                          value={historyForm.fromMonth}
                          onChange={e => {
                            setHistoryErrorMsg(null);
                            setConfirmInsuranceHistoryOverlap(false);
                            setHistoryForm({ ...historyForm, fromMonth: e.target.value });
                          }}
                          className="w-full px-3 py-1.5 border border-slate-300 rounded-lg bg-white font-mono text-xs focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                        />
                      </div>

                      <div>
                        <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                          Đến Tháng (Kết thúc)
                        </label>
                        <input
                          type="month"
                          disabled={historyForm.isOngoing}
                          value={historyForm.toMonth}
                          onChange={e => {
                            setHistoryErrorMsg(null);
                            setConfirmInsuranceHistoryOverlap(false);
                            setHistoryForm({ ...historyForm, toMonth: e.target.value });
                          }}
                          className={`w-full px-3 py-1.5 border border-slate-300 rounded-lg font-mono text-xs focus:ring-2 focus:ring-emerald-500 focus:outline-none ${
                            historyForm.isOngoing ? 'bg-slate-100 text-slate-400 cursor-not-allowed' : 'bg-white'
                          }`}
                        />
                        <label className="flex items-center gap-1.5 text-[11px] text-slate-700 mt-1 cursor-pointer">
                          <input
                            type="checkbox"
                            checked={historyForm.isOngoing}
                            onChange={e => {
                              setHistoryErrorMsg(null);
                              setConfirmInsuranceHistoryOverlap(false);
                              setHistoryForm({ ...historyForm, isOngoing: e.target.checked });
                            }}
                            className="rounded text-emerald-600 cursor-pointer"
                          />
                          <span>Đang áp dụng đến nay</span>
                        </label>
                      </div>

                      <div>
                        <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                          Mức Lương Đóng BHXH (VNĐ) *
                        </label>
                        <input
                          type="number"
                          required
                          step={1}
                          min={0}
                          value={historyForm.salary}
                          onChange={e => setHistoryForm({ ...historyForm, salary: Number(e.target.value) })}
                          className="w-full px-3 py-1.5 border border-slate-300 rounded-lg bg-white font-mono font-bold text-slate-900 text-xs focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                        />
                        <span className="text-[10px] text-emerald-700 mt-0.5 block font-mono">
                          {formatVND(historyForm.salary)}
                        </span>
                      </div>

                      <div>
                        <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                          Lý Do / Quyết Định / Căn Cứ
                        </label>
                        <input
                          type="text"
                          placeholder="Ví dụ: Tăng lương cơ sở, nâng bậc..."
                          value={historyForm.note}
                          onChange={e => setHistoryForm({ ...historyForm, note: e.target.value })}
                          className="w-full px-3 py-1.5 border border-slate-300 rounded-lg bg-white text-xs focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                        />
                      </div>
                    </div>

                    {historyErrorMsg && (
                      <div className="p-2.5 bg-red-50 border border-red-200 text-red-700 rounded-lg font-semibold">
                        {historyErrorMsg}
                      </div>
                    )}

                    {historyCandidateOverlaps.hasOverlap && (
                      <PeriodOverlapAlert
                        title="Cảnh báo trùng thời gian quá trình đóng BHXH"
                        message="Giai đoạn đang nhập bị trùng thời gian với giai đoạn đã ghi nhận của nhân viên:"
                        details={historyCandidateOverlaps.conflicts.map(c => `${c.itemLabel} (trùng ${c.rangeLabel})`)}
                        showConfirmPrompt={confirmInsuranceHistoryOverlap}
                        onConfirmSave={commitSaveHistoryItem}
                        onCancelConfirm={() => setConfirmInsuranceHistoryOverlap(false)}
                      />
                    )}

                    <div className="flex items-center justify-between pt-2 border-t border-slate-200">
                      <span className="text-[11px] text-slate-500 italic">
                        * Mức đóng của giai đoạn hiện tại sẽ tự động cập nhật vào cột "Lương Đóng BHXH" trong danh sách.
                      </span>

                      <button
                        type="submit"
                        className="px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-xs rounded-xl shadow-xs transition-colors flex items-center gap-1.5 cursor-pointer"
                      >
                        <Save className="w-4 h-4" />
                        <span>{historyForm.editingId ? 'Cập Nhật Giai Đoạn' : 'Lưu Giai Đoạn Mới'}</span>
                      </button>
                    </div>
                  </form>
                </div>
              )}

              {/* Card 4: Trực quan hóa diễn biến mức đóng BHXH */}
              {historyTarget.insurance.history && historyTarget.insurance.history.length > 0 && (
                <div className="p-4 bg-white border border-slate-200 rounded-xl">
                  <h4 className="font-bold text-slate-800 mb-3 flex items-center gap-1.5">
                    <TrendingUp className="w-4 h-4 text-emerald-600" />
                    <span>Diễn Biến Mức Đóng BHXH Theo Dòng Thời Gian</span>
                  </h4>
                  <div className="flex items-center gap-2 overflow-x-auto pb-2">
                    {historyTarget.insurance.history.map((h, i) => {
                      const isOverlap = historyTargetOverlaps.overlappingIndices.has(i);
                      return (
                      <div
                        key={h.id}
                        className={`shrink-0 p-3 rounded-xl border text-xs min-w-[170px] ${
                          isOverlap
                            ? 'bg-amber-50 border-amber-300 text-amber-950 font-medium shadow-xs'
                            : !h.toMonth
                              ? 'bg-emerald-50 border-emerald-300 text-emerald-950 font-medium shadow-xs'
                              : 'bg-slate-50 border-slate-200 text-slate-700'
                        }`}
                      >
                        <div className="text-[10px] text-slate-500 font-mono">
                          {h.fromMonth} → {!h.toMonth ? 'Nay' : h.toMonth}
                        </div>
                        <div className="text-sm font-black font-mono text-slate-900 mt-1">
                          {formatVND(h.salary)}
                        </div>
                        <div className="text-[10px] text-slate-500 truncate mt-0.5">
                          {h.note || 'Điều chỉnh lương đóng'}
                        </div>
                        <div className="flex items-center gap-1 flex-wrap mt-1">
                          {!h.toMonth && (
                            <span className="inline-block text-[9px] font-bold text-emerald-700 bg-emerald-100 px-1.5 py-0.2 rounded">
                              Hiện hành
                            </span>
                          )}
                          {isOverlap && (
                            <span className="inline-block text-[9px] font-bold text-amber-900 bg-amber-200 px-1.5 py-0.2 rounded">
                              Trùng thời gian
                            </span>
                          )}
                        </div>
                      </div>
                      );
                    })}
                  </div>
                </div>
              )}
            </div>

            {/* Modal Footer */}
            <div className="flex items-center justify-end pt-4 mt-6 border-t border-slate-100">
              <button
                type="button"
                onClick={() => setHistoryTarget(null)}
                className="px-5 py-2 bg-slate-100 hover:bg-slate-200 text-slate-800 font-bold text-xs rounded-xl transition-colors cursor-pointer"
              >
                Đóng
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Tùy Chỉnh Tỷ Lệ Đóng Bảo Hiểm Toàn Đơn Vị */}
      {isRateModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4 backdrop-blur-xs">
          <div className="bg-white rounded-2xl max-w-2xl w-full p-6 shadow-2xl border border-slate-200 animate-in fade-in zoom-in-95 duration-150 max-h-[90vh] overflow-y-auto">
            <div className="flex items-center justify-between pb-4 border-b border-slate-100">
              <div className="flex items-center gap-2">
                <div className="p-2 bg-emerald-100 rounded-xl text-emerald-700">
                  <SlidersHorizontal className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="text-base font-bold text-slate-900">
                    Cấu Hình Tỷ Lệ Trích Đóng Bảo Hiểm Toàn Đơn Vị
                  </h3>
                  <p className="text-xs text-slate-500">
                    Áp dụng tự động vào Bảng lương, Trích nộp BHXH & Giảm trừ thuế TNCN
                  </p>
                </div>
              </div>
              <button
                onClick={() => setIsRateModalOpen(false)}
                className="p-1.5 text-slate-400 hover:text-slate-600 rounded-lg hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <form onSubmit={handleSaveRates} className="mt-5 space-y-5 text-xs">
              {/* Preset buttons */}
              <div className="flex items-center gap-2 flex-wrap pb-3 border-b border-slate-100">
                <span className="font-semibold text-slate-600 text-[11px]">Chọn nhanh mẫu thiết lập:</span>
                <button
                  type="button"
                  onClick={() => {
                    setRateForm({
                      socialInsRateEmployee: 8.0,
                      healthInsRateEmployee: 1.5,
                      unemploymentInsRateEmployee: 1.0,
                      socialInsRateEmployer: 17.5,
                      healthInsRateEmployer: 3.0,
                      unemploymentInsRateEmployer: 1.0,
                      tradeUnionRateEmployer: 2.0
                    });
                  }}
                  className="px-2.5 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-lg font-semibold border border-slate-300 transition-colors cursor-pointer"
                >
                  Chuẩn Luật (NLĐ 10.5% - DN 23.5%)
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setRateForm(prev => ({
                      ...prev,
                      unemploymentInsRateEmployee: 0,
                      unemploymentInsRateEmployer: 0
                    }));
                  }}
                  className="px-2.5 py-1 bg-amber-50 hover:bg-amber-100 text-amber-800 rounded-lg font-semibold border border-amber-200 transition-colors cursor-pointer"
                >
                  Chính sách miễn BHTN (0%)
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setRateForm(prev => ({
                      ...prev,
                      tradeUnionRateEmployer: 0
                    }));
                  }}
                  className="px-2.5 py-1 bg-blue-50 hover:bg-blue-100 text-blue-800 rounded-lg font-semibold border border-blue-200 transition-colors cursor-pointer"
                >
                  Chưa có KPCĐ (0%)
                </button>
              </div>

              {/* Tỷ lệ NLĐ */}
              <div className="p-4 bg-orange-50/50 rounded-xl border border-orange-200/80 space-y-3">
                <div className="flex items-center justify-between pb-2 border-b border-orange-200">
                  <div>
                    <span className="font-bold text-slate-900 text-xs block">1. Tỷ Lệ Trích Đóng Người Lao Động (NLĐ)</span>
                    <span className="text-[11px] text-slate-500">Khấu trừ trực tiếp vào tiền lương của người lao động</span>
                  </div>
                  <span className="px-2.5 py-1 bg-red-100 text-red-700 rounded-lg font-mono font-black text-xs">
                    Tổng: {((rateForm.socialInsRateEmployee || 0) + (rateForm.healthInsRateEmployee || 0) + (rateForm.unemploymentInsRateEmployee || 0)).toFixed(1).replace(/\.0$/, '')}%
                  </span>
                </div>

                <div className="grid grid-cols-3 gap-3">
                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">BHXH NLĐ (%)</label>
                    <input
                      type="number"
                      min={0}
                      max={100}
                      step={0.1}
                      value={rateForm.socialInsRateEmployee}
                      onChange={e => setRateForm({ ...rateForm, socialInsRateEmployee: Math.max(0, Number(e.target.value)) })}
                      className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-slate-900 bg-white focus:ring-2 focus:ring-orange-500 focus:outline-none"
                    />
                    <span className="text-[10px] text-slate-400 mt-0.5 block">Chuẩn: 8.0%</span>
                  </div>

                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">BHYT NLĐ (%)</label>
                    <input
                      type="number"
                      min={0}
                      max={100}
                      step={0.1}
                      value={rateForm.healthInsRateEmployee}
                      onChange={e => setRateForm({ ...rateForm, healthInsRateEmployee: Math.max(0, Number(e.target.value)) })}
                      className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-slate-900 bg-white focus:ring-2 focus:ring-orange-500 focus:outline-none"
                    />
                    <span className="text-[10px] text-slate-400 mt-0.5 block">Chuẩn: 1.5%</span>
                  </div>

                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">BHTN NLĐ (%)</label>
                    <input
                      type="number"
                      min={0}
                      max={100}
                      step={0.1}
                      value={rateForm.unemploymentInsRateEmployee}
                      onChange={e => setRateForm({ ...rateForm, unemploymentInsRateEmployee: Math.max(0, Number(e.target.value)) })}
                      className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-slate-900 bg-white focus:ring-2 focus:ring-orange-500 focus:outline-none"
                    />
                    <span className="text-[10px] text-slate-400 mt-0.5 block">Chuẩn: 1.0%</span>
                  </div>
                </div>
              </div>

              {/* Tỷ lệ NSDLĐ */}
              <div className="p-4 bg-blue-50/50 rounded-xl border border-blue-200/80 space-y-3">
                <div className="flex items-center justify-between pb-2 border-b border-blue-200">
                  <div>
                    <span className="font-bold text-slate-900 text-xs block">2. Tỷ Lệ Trích Đóng Doanh Nghiệp (NSDLĐ)</span>
                    <span className="text-[11px] text-slate-500">Chi phí bảo hiểm và kinh phí công đoàn do công ty chi trả</span>
                  </div>
                  <span className="px-2.5 py-1 bg-blue-100 text-blue-800 rounded-lg font-mono font-black text-xs">
                    Tổng: {((rateForm.socialInsRateEmployer || 0) + (rateForm.healthInsRateEmployer || 0) + (rateForm.unemploymentInsRateEmployer || 0) + (rateForm.tradeUnionRateEmployer || 0)).toFixed(1).replace(/\.0$/, '')}%
                  </span>
                </div>

                <div className="grid grid-cols-4 gap-2.5">
                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">BHXH DN (%)</label>
                    <input
                      type="number"
                      min={0}
                      max={100}
                      step={0.1}
                      value={rateForm.socialInsRateEmployer}
                      onChange={e => setRateForm({ ...rateForm, socialInsRateEmployer: Math.max(0, Number(e.target.value)) })}
                      className="w-full px-2 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-slate-900 bg-white focus:ring-2 focus:ring-blue-500 focus:outline-none"
                    />
                    <span className="text-[10px] text-slate-400 mt-0.5 block">Chuẩn: 17.5%</span>
                  </div>

                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">BHYT DN (%)</label>
                    <input
                      type="number"
                      min={0}
                      max={100}
                      step={0.1}
                      value={rateForm.healthInsRateEmployer}
                      onChange={e => setRateForm({ ...rateForm, healthInsRateEmployer: Math.max(0, Number(e.target.value)) })}
                      className="w-full px-2 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-slate-900 bg-white focus:ring-2 focus:ring-blue-500 focus:outline-none"
                    />
                    <span className="text-[10px] text-slate-400 mt-0.5 block">Chuẩn: 3.0%</span>
                  </div>

                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">BHTN DN (%)</label>
                    <input
                      type="number"
                      min={0}
                      max={100}
                      step={0.1}
                      value={rateForm.unemploymentInsRateEmployer}
                      onChange={e => setRateForm({ ...rateForm, unemploymentInsRateEmployer: Math.max(0, Number(e.target.value)) })}
                      className="w-full px-2 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-slate-900 bg-white focus:ring-2 focus:ring-blue-500 focus:outline-none"
                    />
                    <span className="text-[10px] text-slate-400 mt-0.5 block">Chuẩn: 1.0%</span>
                  </div>

                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">KPCĐ DN (%)</label>
                    <input
                      type="number"
                      min={0}
                      max={100}
                      step={0.1}
                      value={rateForm.tradeUnionRateEmployer}
                      onChange={e => setRateForm({ ...rateForm, tradeUnionRateEmployer: Math.max(0, Number(e.target.value)) })}
                      className="w-full px-2 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-slate-900 bg-white focus:ring-2 focus:ring-blue-500 focus:outline-none"
                    />
                    <span className="text-[10px] text-slate-400 mt-0.5 block">Chuẩn: 2.0%</span>
                  </div>
                </div>
              </div>

              {/* Total preview callout */}
              <div className="p-3 bg-emerald-50 rounded-xl border border-emerald-200 flex items-center justify-between text-xs">
                <div className="flex items-center gap-2">
                  <Sparkles className="w-4 h-4 text-emerald-700 shrink-0" />
                  <span className="text-emerald-900 font-semibold">
                    Tổng Tỷ Lệ Nộp Vào Cơ Quan BHXH & Công Đoàn:
                  </span>
                </div>
                <span className="font-mono font-black text-emerald-800 text-sm">
                  {((rateForm.socialInsRateEmployee || 0) + (rateForm.healthInsRateEmployee || 0) + (rateForm.unemploymentInsRateEmployee || 0) + (rateForm.socialInsRateEmployer || 0) + (rateForm.healthInsRateEmployer || 0) + (rateForm.unemploymentInsRateEmployer || 0) + (rateForm.tradeUnionRateEmployer || 0)).toFixed(1).replace(/\.0$/, '')}%
                </span>
              </div>

              <div className="flex items-center justify-end gap-3 pt-3 border-t border-slate-100">
                <button
                  type="button"
                  onClick={() => setIsRateModalOpen(false)}
                  className="px-4 py-2 border border-slate-300 hover:bg-slate-50 text-slate-700 font-semibold rounded-xl transition-colors cursor-pointer"
                >
                  Hủy Bỏ
                </button>
                <button
                  type="submit"
                  className="flex items-center gap-1.5 px-5 py-2 bg-emerald-600 hover:bg-emerald-700 text-white font-bold rounded-xl shadow-xs transition-colors cursor-pointer"
                >
                  <Save className="w-4 h-4" />
                  <span>Áp Dụng Tỷ Lệ Mới</span>
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Modal In Danh Sách BHXH Tháng */}
      <PrintInsuranceModal
        isOpen={isPrintModalOpen}
        onClose={() => setIsPrintModalOpen(false)}
        insurances={insurances}
        employees={employees}
        settings={settings}
        customMonth={selectedMonth}
        customYear={selectedYear}
      />

      {/* Modal In Báo Cáo BHXH Cả Năm */}
      <PrintAnnualInsuranceModal
        isOpen={isAnnualPrintModalOpen}
        onClose={() => setIsAnnualPrintModalOpen(false)}
        annualData={filteredAnnualData.length > 0 ? filteredAnnualData : annualInsuranceData}
        year={selectedYear}
        settings={settings}
        initialViewMode={annualViewMode}
      />

      {/* Confirmation Dialog: Xóa Giai Đoạn Đóng BHXH */}
      {deleteHistoryModal.isOpen && (
        <div className="fixed inset-0 z-[70] flex items-center justify-center bg-black/60 backdrop-blur-xs p-4 animate-in fade-in duration-150">
          <div className="bg-white rounded-2xl max-w-md w-full p-6 shadow-2xl border border-slate-200">
            <div className="flex items-center gap-3 mb-4">
              <div className="p-2.5 bg-rose-100 text-rose-600 rounded-xl">
                <Trash2 className="w-5 h-5" />
              </div>
              <div>
                <h4 className="font-bold text-slate-900 text-sm">Xác Nhận Xóa Giai Đoạn Đóng BHXH</h4>
                <p className="text-xs text-slate-500">Thao tác này sẽ loại bỏ mốc mức đóng khỏi lịch sử BHXH</p>
              </div>
            </div>

            <div className="p-3 bg-slate-50 border border-slate-200 rounded-xl mb-4 text-xs text-slate-700">
              Bạn có chắc chắn muốn xóa giai đoạn mức đóng: <strong className="text-slate-900 font-semibold">{deleteHistoryModal.periodLabel}</strong> không?
            </div>

            <div className="flex items-center justify-end gap-2.5">
              <button
                type="button"
                onClick={() => setDeleteHistoryModal({ isOpen: false, itemId: null, itemIndex: null, periodLabel: '' })}
                className="px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold rounded-xl text-xs transition-colors cursor-pointer"
              >
                Hủy Bỏ
              </button>
              <button
                type="button"
                onClick={confirmDeleteHistoryItem}
                className="px-4 py-2 bg-rose-600 hover:bg-rose-700 text-white font-bold rounded-xl text-xs shadow-xs transition-colors cursor-pointer flex items-center gap-1.5"
              >
                <Trash2 className="w-4 h-4" />
                <span>Xác Nhận Xóa</span>
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Thiết Lập Trạng Thái & Tạo Quá Trình BHXH Hàng Loạt */}
      {isBulkInsuranceOpen && (
        <BulkInsuranceModal
          isOpen={true}
          employees={employees}
          insurances={insurances}
          departments={settings.departments}
          initialSelectedIds={Array.from(selectedEmpIds)}
          defaultMonthKey={`${selectedYear}-${String(selectedMonth).padStart(2, '0')}`}
          onClose={() => setIsBulkInsuranceOpen(false)}
          onConfirm={(updatedRecords, summaryDetail) => {
            if (onBatchUpdateInsurances) {
              onBatchUpdateInsurances(updatedRecords, summaryDetail);
            } else {
              updatedRecords.forEach(rec => onUpdateInsurance(rec));
            }
            setIsBulkInsuranceOpen(false);
            setSelectedEmpIds(new Set());
            const msg = `Đã áp dụng thiết lập BHXH hàng loạt: ${summaryDetail}.`;
            setBulkNotice(msg);
            window.setTimeout(() => setBulkNotice(prev => (prev === msg ? null : prev)), 6000);
          }}
        />
      )}
    </div>
  );
};
