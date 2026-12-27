import React, { useMemo, useRef, useState } from 'react';
import {
  Download,
  Edit3,
  FileSpreadsheet,
  Plus,
  Search,
  Trash2,
  Upload,
  X,
  ChevronDown,
  ChevronRight,
  AlertCircle,
  CheckCircle2,
  Wallet
} from 'lucide-react';
import {
  Dependent,
  DisbursementPaymentMethod,
  Employee,
  InsuranceRecord,
  MealRegistration,
  SalaryDisbursement,
  SpecialAllowance,
  SystemSettings,
  TimekeepingRecord
} from '../types';
import {
  calculateEmployeePayroll,
  formatVND,
  getAvailableYears,
  isEmployeeActiveInMonth,
  normalizeToMonthKey
} from '../utils/payrollCalculator';
import {
  buildDepartmentHierarchy,
  getDepartmentDescendantIdSet,
  getDepartmentFullPath,
  getDepartmentOptionLabel
} from '../utils/departmentHelper';
import {
  downloadDisbursementTemplate,
  exportDisbursementsToExcel,
  ParsedDisbursementImportRow,
  readDisbursementExcel
} from '../utils/excelHelper';
import { DisbursementImportPreviewModal } from './DisbursementImportPreviewModal';
import {
  BulkDisbursementModal,
  formatThousandInput,
  parseThousandInput
} from './BulkDisbursementModal';

interface SalaryDisbursementTabProps {
  employees: Employee[];
  timekeepings: TimekeepingRecord[];
  insurances: InsuranceRecord[];
  mealRegistrations: MealRegistration[];
  specialAllowances: SpecialAllowance[];
  dependents: Dependent[];
  salaryDisbursements: SalaryDisbursement[];
  settings: SystemSettings;
  canModify: boolean;
  canExport: boolean;
  currentUserRole: string;
  selectedEmployeeIdForSelf?: string;
  currentUsername?: string;
  onAddDisbursement: (item: SalaryDisbursement) => void;
  onBatchAddDisbursements: (items: SalaryDisbursement[]) => void;
  onUpdateDisbursement: (item: SalaryDisbursement) => void;
  onDeleteDisbursement: (id: string) => void;
}

type LedgerSubView = 'summary' | 'details';
type DebtFilter = 'all' | 'unpaid' | 'settled' | 'overpaid';

interface EmployeeLedgerSummary {
  employee: Employee;
  departmentName: string;
  departmentPath: string;
  monthNetList: Array<{ monthKey: string; netSalary: number }>;
  totalNetSalary: number;
  totalPaidAmount: number;
  remainingAmount: number;
  lastPaymentDate: string;
  paymentCount: number;
  status: 'unpaid' | 'partial' | 'settled' | 'overpaid' | 'no_payroll';
}

const formatShortMonth = (monthKey: string) => {
  if (!monthKey || !monthKey.includes('-')) return monthKey || '—';
  const [y, m] = monthKey.split('-');
  return `T${Number(m)}/${y}`;
};

const toTimekeepingMonthKey = (tk: TimekeepingRecord): string => {
  const normalized = normalizeToMonthKey(tk.month);
  if (/^\d{4}-\d{2}$/.test(normalized)) return normalized;
  const m = Number(tk.month);
  const y = Number(tk.year);
  if (Number.isFinite(y) && y >= 2000 && Number.isFinite(m) && m >= 1 && m <= 12) {
    return `${y}-${String(m).padStart(2, '0')}`;
  }
  return '';
};

export const SalaryDisbursementTab: React.FC<SalaryDisbursementTabProps> = ({
  employees,
  timekeepings,
  insurances,
  mealRegistrations,
  specialAllowances,
  dependents,
  salaryDisbursements,
  settings,
  canModify,
  canExport,
  currentUserRole,
  selectedEmployeeIdForSelf,
  currentUsername,
  onAddDisbursement,
  onBatchAddDisbursements,
  onUpdateDisbursement,
  onDeleteDisbursement
}) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const currentMonthKey = `${settings.currentYear}-${String(settings.currentMonth).padStart(2, '0')}`;

  const [subView, setSubView] = useState<LedgerSubView>('details');
  const [scopeYear, setScopeYear] = useState<string>(String(settings.currentYear));
  const [searchTerm, setSearchTerm] = useState('');
  const [filterDepartment, setFilterDepartment] = useState('all');
  const [debtFilter, setDebtFilter] = useState<DebtFilter>('all');
  const [expandedEmpIds, setExpandedEmpIds] = useState<Set<string>>(new Set());

  const [bannerMessage, setBannerMessage] = useState<{ type: 'success' | 'error'; text: string } | null>(null);

  // Modal thêm / sửa đợt chi lương
  const [formModal, setFormModal] = useState<{
    mode: 'add' | 'edit';
    id?: string;
    paymentDate: string;
    payrollMonth: string;
    employeeId: string;
    paidAmount: string;
    paymentMethod: DisbursementPaymentMethod;
    referenceCode: string;
    note: string;
  } | null>(null);
  const [formError, setFormError] = useState<string | null>(null);

  // Modal ghi nhận chi lương hàng loạt (liệt kê toàn bộ NLĐ)
  const [bulkModal, setBulkModal] = useState<{ prefillEmployeeId?: string } | null>(null);

  // Modal xác nhận xóa
  const [deleteTarget, setDeleteTarget] = useState<SalaryDisbursement | null>(null);

  // Modal kiểm tra Excel trước khi nhập
  const [importPreview, setImportPreview] = useState<{
    fileName: string;
    rows: ParsedDisbursementImportRow[];
  } | null>(null);

  const showBanner = (type: 'success' | 'error', text: string) => {
    setBannerMessage({ type, text });
    window.setTimeout(() => {
      setBannerMessage(prev => (prev?.text === text ? null : prev));
    }, 5500);
  };

  const empMap = useMemo(() => new Map((employees || []).map(e => [e.id, e])), [employees]);
  const depMap = useMemo(() => new Map((settings?.departments || []).map(d => [d.id, d.name])), [settings?.departments]);
  const departmentTree = useMemo(() => buildDepartmentHierarchy(settings?.departments || []), [settings?.departments]);

  const filterDeptIdSet = useMemo(
    () => (filterDepartment === 'all' ? null : getDepartmentDescendantIdSet(settings?.departments || [], filterDepartment)),
    [settings?.departments, filterDepartment]
  );

  // Danh sách các năm có phát sinh chấm công, phụ cấp hoặc chi lương
  const availableYears = useMemo(() => {
    const yearSet = new Set<number>(getAvailableYears(settings.currentYear));
    timekeepings.forEach(t => {
      const mk = toTimekeepingMonthKey(t);
      const y = Number((mk || '').split('-')[0]);
      if (y >= 2000) yearSet.add(y);
    });
    salaryDisbursements.forEach(d => {
      const y1 = Number((d.payrollMonth || '').split('-')[0]);
      const y2 = Number((d.paymentDate || '').split('-')[0]);
      if (y1 >= 2000) yearSet.add(y1);
      if (y2 >= 2000) yearSet.add(y2);
    });
    return Array.from(yearSet).sort((a, b) => b - a);
  }, [settings.currentYear, timekeepings, salaryDisbursements]);

  // Các nhân viên thuộc phạm vi hiển thị (nếu là vai trò Employee chỉ xem của chính mình)
  const scopedEmployees = useMemo(() => {
    if (currentUserRole === 'employee') {
      return employees.filter(e => e.id === selectedEmployeeIdForSelf);
    }
    return employees;
  }, [employees, currentUserRole, selectedEmployeeIdForSelf]);

  // Danh sách các tháng cần tính lương thực lĩnh trong phạm vi đã chọn
  const targetYears = useMemo(() => {
    if (scopeYear === 'all') return availableYears;
    const y = Number(scopeYear);
    return Number.isFinite(y) ? [y] : [settings.currentYear];
  }, [scopeYear, availableYears, settings.currentYear]);

  // Bản đồ tính toán Lương thực lĩnh (Net) của từng nhân viên theo từng tháng
  const netByEmpAndMonth = useMemo(() => {
    const result = new Map<string, Map<string, number>>();
    const tkIndex = new Map<string, TimekeepingRecord>();
    timekeepings.forEach(tk => {
      const mk = toTimekeepingMonthKey(tk);
      if (mk) tkIndex.set(`${tk.employeeId}|${mk}`, tk);
    });

    // Tập hợp các tháng có dữ liệu thực tế hoặc có chi lương để luôn chính xác
    const monthsWithActivity = new Set<string>();
    monthsWithActivity.add(currentMonthKey);
    timekeepings.forEach(t => {
      const mk = toTimekeepingMonthKey(t);
      if (mk) monthsWithActivity.add(mk);
    });
    salaryDisbursements.forEach(d => {
      if (d.payrollMonth && /^\d{4}-\d{2}$/.test(d.payrollMonth)) {
        monthsWithActivity.add(d.payrollMonth);
      }
    });

    targetYears.forEach(year => {
      for (let m = 1; m <= 12; m++) {
        const monthKey = `${year}-${String(m).padStart(2, '0')}`;
        // Tối ưu: chỉ tính cho các tháng có hoạt động chấm công/chi lương hoặc <= tháng hiện tại của năm
        const hasActivity = monthsWithActivity.has(monthKey);
        const isCurrentOrPastInYear = year === settings.currentYear && m <= settings.currentMonth;
        if (!hasActivity && !isCurrentOrPastInYear) continue;

        const monthSettings: SystemSettings = {
          ...settings,
          currentYear: year,
          currentMonth: m
        };

        scopedEmployees.forEach(emp => {
          if (!isEmployeeActiveInMonth(emp, m, year)) return;
          const tk = tkIndex.get(`${emp.id}|${monthKey}`);
          const ins = insurances.find(i => i.employeeId === emp.id);
          const meal = mealRegistrations.find(mr => mr.employeeId === emp.id && (mr.month === monthKey || !mr.month));
          const empAllowances = specialAllowances.filter(a => a.employeeId === emp.id && (a.month === monthKey || !a.month));
          const empDependents = dependents.filter(d => d.employeeId === emp.id);

          const pr = calculateEmployeePayroll(
            emp,
            tk,
            ins,
            meal,
            empAllowances,
            empDependents,
            monthSettings,
            0,
            0,
            timekeepings
          );

          // Chỉ ghi nhận tháng nếu có Net != 0 hoặc có chấm công hoặc có chi lương cho tháng đó
          const hasDisbInMonth = salaryDisbursements.some(
            d => d.employeeId === emp.id && d.payrollMonth === monthKey
          );
          if (pr.netSalary !== 0 || tk || hasDisbInMonth) {
            if (!result.has(emp.id)) result.set(emp.id, new Map());
            result.get(emp.id)!.set(monthKey, pr.netSalary);
          }
        });
      }
    });

    return result;
  }, [
    targetYears,
    scopedEmployees,
    timekeepings,
    insurances,
    mealRegistrations,
    specialAllowances,
    dependents,
    settings,
    salaryDisbursements,
    currentMonthKey
  ]);

  // Lọc các đợt chi lương theo phạm vi năm đang chọn
  const scopedDisbursements = useMemo(() => {
    return salaryDisbursements.filter(d => {
      if (currentUserRole === 'employee' && d.employeeId !== selectedEmployeeIdForSelf) return false;
      if (scopeYear === 'all') return true;
      const monthYear = (d.payrollMonth || '').split('-')[0];
      const payYear = (d.paymentDate || '').split('-')[0];
      return monthYear === scopeYear || payYear === scopeYear;
    });
  }, [salaryDisbursements, scopeYear, currentUserRole, selectedEmployeeIdForSelf]);

  // Tổng hợp công nợ theo từng nhân viên
  const allEmployeeSummaries: EmployeeLedgerSummary[] = useMemo(() => {
    const disbByEmp = new Map<string, SalaryDisbursement[]>();
    scopedDisbursements.forEach(d => {
      const list = disbByEmp.get(d.employeeId) || [];
      list.push(d);
      disbByEmp.set(d.employeeId, list);
    });

    return scopedEmployees.map(emp => {
      const monthMap = netByEmpAndMonth.get(emp.id) || new Map<string, number>();
      const monthNetList = Array.from(monthMap.entries())
        .map(([monthKey, netSalary]) => ({ monthKey, netSalary }))
        .filter(item => item.netSalary !== 0)
        .sort((a, b) => a.monthKey.localeCompare(b.monthKey));

      const totalNetSalary = monthNetList.reduce((s, item) => s + item.netSalary, 0);
      const empDisbs = disbByEmp.get(emp.id) || [];
      const totalPaidAmount = empDisbs.reduce((s, d) => s + (d.paidAmount || 0), 0);
      const remainingAmount = totalNetSalary - totalPaidAmount;
      const lastPaymentDate = empDisbs
        .map(d => d.paymentDate || '')
        .filter(Boolean)
        .sort((a, b) => b.localeCompare(a))[0] || '';

      let status: EmployeeLedgerSummary['status'] = 'no_payroll';
      if (totalNetSalary === 0 && totalPaidAmount === 0) {
        status = 'no_payroll';
      } else if (remainingAmount < -100) {
        status = 'overpaid';
      } else if (Math.abs(remainingAmount) <= 100 && totalNetSalary > 0) {
        status = 'settled';
      } else if (totalPaidAmount > 0 && remainingAmount > 100) {
        status = 'partial';
      } else {
        status = 'unpaid';
      }

      return {
        employee: emp,
        departmentName: depMap.get(emp.departmentId) || 'Chưa phân phòng',
        departmentPath: getDepartmentFullPath(settings?.departments || [], emp.departmentId),
        monthNetList,
        totalNetSalary,
        totalPaidAmount,
        remainingAmount,
        lastPaymentDate,
        paymentCount: empDisbs.length,
        status
      };
    });
  }, [scopedEmployees, scopedDisbursements, netByEmpAndMonth, depMap, settings?.departments]);

  const summaryByEmpId = useMemo(() => {
    const map = new Map<string, EmployeeLedgerSummary>();
    allEmployeeSummaries.forEach(s => map.set(s.employee.id, s));
    return map;
  }, [allEmployeeSummaries]);

  // Hàm tính nhanh Net của 1 tháng và công nợ hiện tại (truyền vào modal kiểm tra Excel)
  const getEmployeeMonthNet = useMemo(() => {
    return (empId: string, monthKey: string) => {
      const cached = netByEmpAndMonth.get(empId)?.get(monthKey);
      if (cached !== undefined) return cached;
      const emp = empMap.get(empId);
      if (!emp || !/^\d{4}-\d{2}$/.test(monthKey)) return 0;
      const [yStr, mStr] = monthKey.split('-');
      const y = Number(yStr);
      const m = Number(mStr);
      if (!isEmployeeActiveInMonth(emp, m, y)) return 0;
      const tk = timekeepings.find(t => t.employeeId === empId && toTimekeepingMonthKey(t) === monthKey);
      const ins = insurances.find(i => i.employeeId === empId);
      const meal = mealRegistrations.find(mr => mr.employeeId === empId && (mr.month === monthKey || !mr.month));
      const empAllowances = specialAllowances.filter(a => a.employeeId === empId && (a.month === monthKey || !a.month));
      const empDependents = dependents.filter(d => d.employeeId === empId);
      const pr = calculateEmployeePayroll(
        emp,
        tk,
        ins,
        meal,
        empAllowances,
        empDependents,
        { ...settings, currentYear: y, currentMonth: m },
        0,
        0,
        timekeepings
      );
      return pr.netSalary;
    };
  }, [netByEmpAndMonth, empMap, timekeepings, insurances, mealRegistrations, specialAllowances, dependents, settings]);

  const getEmployeeRemainingDebt = useMemo(() => {
    return (empId: string) => summaryByEmpId.get(empId)?.remainingAmount ?? 0;
  }, [summaryByEmpId]);

  // Danh sách chi tiết từng lần chi lương kèm lũy kế công nợ sau lần chi đó
  const detailRowsWithRunningBalance = useMemo(() => {
    // Tính lũy kế theo thời gian tăng dần cho từng nhân viên
    const sortedAsc = [...scopedDisbursements].sort(
      (a, b) =>
        (a.paymentDate || '').localeCompare(b.paymentDate || '') ||
        (a.createdAt || '').localeCompare(b.createdAt || '') ||
        a.id.localeCompare(b.id)
    );

    const cumulativePaidByEmp = new Map<string, number>();
    const balanceAfterMap = new Map<string, number>();

    sortedAsc.forEach(item => {
      const prevPaid = cumulativePaidByEmp.get(item.employeeId) || 0;
      const nextPaid = prevPaid + (item.paidAmount || 0);
      cumulativePaidByEmp.set(item.employeeId, nextPaid);
      const totalNet = summaryByEmpId.get(item.employeeId)?.totalNetSalary || 0;
      balanceAfterMap.set(item.id, totalNet - nextPaid);
    });

    // Hiển thị mới nhất lên trên
    return [...scopedDisbursements]
      .sort(
        (a, b) =>
          (b.paymentDate || '').localeCompare(a.paymentDate || '') ||
          (b.createdAt || '').localeCompare(a.createdAt || '') ||
          b.id.localeCompare(a.id)
      )
      .map(item => {
        const emp = empMap.get(item.employeeId);
        const empSummary = summaryByEmpId.get(item.employeeId);
        const monthNetSalary = item.payrollMonth
          ? getEmployeeMonthNet(item.employeeId, item.payrollMonth)
          : (empSummary?.totalNetSalary || 0);
        const depId = emp?.departmentId || item.departmentId || '';
        return {
          item,
          emp,
          employeeCode: emp?.employeeCode || item.employeeCode || '—',
          idCardNumber: emp?.idCardNumber || item.idCardNumber || '—',
          fullName: emp?.fullName || item.fullName || 'Không rõ',
          departmentId: depId,
          departmentName: depMap.get(depId) || '—',
          departmentPath: getDepartmentFullPath(settings?.departments || [], depId),
          monthNetSalary,
          totalNetAllMonths: empSummary?.totalNetSalary || 0,
          remainingAfterPayment: balanceAfterMap.get(item.id) ?? 0,
          employeeRemainingTotal: empSummary?.remainingAmount ?? 0,
          status: empSummary?.status || 'no_payroll'
        };
      });
  }, [scopedDisbursements, empMap, depMap, summaryByEmpId, getEmployeeMonthNet, settings?.departments]);

  // Bộ lọc áp dụng cho cả 2 chế độ xem
  const filteredSummaries = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    return allEmployeeSummaries.filter(s => {
      if (filterDeptIdSet && !filterDeptIdSet.has(s.employee.departmentId)) return false;
      if (debtFilter === 'unpaid' && s.remainingAmount <= 100) return false;
      if (debtFilter === 'settled' && s.status !== 'settled') return false;
      if (debtFilter === 'overpaid' && s.status !== 'overpaid') return false;
      if (q) {
        const hit =
          s.employee.fullName.toLowerCase().includes(q) ||
          s.employee.employeeCode.toLowerCase().includes(q) ||
          (s.employee.idCardNumber || '').toLowerCase().includes(q);
        if (!hit) return false;
      }
      return true;
    });
  }, [allEmployeeSummaries, filterDeptIdSet, debtFilter, searchTerm]);

  const filteredDetails = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    return detailRowsWithRunningBalance.filter(r => {
      if (filterDeptIdSet && !filterDeptIdSet.has(r.departmentId)) return false;
      if (debtFilter === 'unpaid' && r.employeeRemainingTotal <= 100) return false;
      if (debtFilter === 'settled' && r.status !== 'settled') return false;
      if (debtFilter === 'overpaid' && r.status !== 'overpaid') return false;
      if (q) {
        const hit =
          r.fullName.toLowerCase().includes(q) ||
          r.employeeCode.toLowerCase().includes(q) ||
          r.idCardNumber.toLowerCase().includes(q) ||
          (r.item.referenceCode || '').toLowerCase().includes(q) ||
          (r.item.note || '').toLowerCase().includes(q);
        if (!hit) return false;
      }
      return true;
    });
  }, [detailRowsWithRunningBalance, filterDeptIdSet, debtFilter, searchTerm]);

  // Tổng KPI theo phạm vi năm đã chọn
  const kpiTotalNet = allEmployeeSummaries.reduce((s, r) => s + r.totalNetSalary, 0);
  const kpiTotalPaid = allEmployeeSummaries.reduce((s, r) => s + r.totalPaidAmount, 0);
  const kpiTotalRemaining = kpiTotalNet - kpiTotalPaid;
  const kpiUnpaidEmployees = allEmployeeSummaries.filter(r => r.remainingAmount > 100).length;

  const openAddModal = (prefillEmpId?: string) => {
    setFormError(null);
    setBulkModal({ prefillEmployeeId: prefillEmpId });
  };

  const openEditModal = (item: SalaryDisbursement) => {
    setFormError(null);
    setFormModal({
      mode: 'edit',
      id: item.id,
      paymentDate: item.paymentDate || new Date().toISOString().slice(0, 10),
      payrollMonth: item.payrollMonth || currentMonthKey,
      employeeId: item.employeeId,
      paidAmount: formatThousandInput(Math.round(item.paidAmount || 0)),
      paymentMethod: item.paymentMethod === 'cash' ? 'cash' : 'transfer',
      referenceCode: item.referenceCode || '',
      note: item.note || ''
    });
  };

  const handleSaveForm = (e: React.FormEvent) => {
    e.preventDefault();
    if (!formModal) return;
    const emp = empMap.get(formModal.employeeId);
    if (!emp) {
      setFormError('Vui lòng chọn người lao động hợp lệ.');
      return;
    }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(formModal.paymentDate)) {
      setFormError('Vui lòng chọn ngày chi lương hợp lệ.');
      return;
    }
    if (!/^\d{4}-\d{2}$/.test(formModal.payrollMonth)) {
      setFormError('Vui lòng chọn kỳ lương hợp lệ.');
      return;
    }
    const amount = parseThousandInput(formModal.paidAmount);
    if (amount <= 0) {
      setFormError('Số tiền đã thanh toán phải lớn hơn 0 đ.');
      return;
    }

    const record: SalaryDisbursement = {
      id:
        formModal.mode === 'edit' && formModal.id
          ? formModal.id
          : `disb-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      paymentDate: formModal.paymentDate,
      payrollMonth: formModal.payrollMonth,
      employeeId: emp.id,
      employeeCode: emp.employeeCode,
      idCardNumber: emp.idCardNumber || '',
      fullName: emp.fullName,
      departmentId: emp.departmentId,
      paidAmount: Math.round(amount),
      paymentMethod: formModal.paymentMethod,
      referenceCode: formModal.referenceCode.trim() || undefined,
      note: formModal.note.trim() || undefined,
      createdAt:
        formModal.mode === 'edit'
          ? (salaryDisbursements.find(d => d.id === formModal.id)?.createdAt || new Date().toISOString())
          : new Date().toISOString(),
      createdBy:
        formModal.mode === 'edit'
          ? (salaryDisbursements.find(d => d.id === formModal.id)?.createdBy || currentUsername)
          : currentUsername
    };

    if (formModal.mode === 'edit') {
      onUpdateDisbursement(record);
      showBanner('success', `Đã cập nhật đợt chi lương ngày ${record.paymentDate} của ${emp.fullName}.`);
    } else {
      onAddDisbursement(record);
      showBanner('success', `Đã ghi nhận chi lương ${formatVND(record.paidAmount)} cho ${emp.fullName}.`);
    }
    setFormModal(null);
  };

  const handleDownloadTemplate = () => {
    const netMap = new Map<string, number>();
    const debtMap = new Map<string, number>();
    employees.forEach(emp => {
      netMap.set(emp.id, getEmployeeMonthNet(emp.id, currentMonthKey));
      debtMap.set(emp.id, getEmployeeRemainingDebt(emp.id));
    });
    downloadDisbursementTemplate(employees, settings, netMap, debtMap);
  };

  const handleExcelFileSelected = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    try {
      const parsed = await readDisbursementExcel(
        file,
        employees,
        settings.departments || [],
        currentMonthKey
      );
      if (parsed.length === 0) {
        showBanner('error', 'Không tìm thấy dòng dữ liệu chi lương nào trong tệp Excel.');
        return;
      }
      setImportPreview({ fileName: file.name, rows: parsed });
    } catch (err: any) {
      showBanner('error', `Không thể đọc tệp Excel: ${err?.message || 'Tệp không hợp lệ'}`);
    }
  };

  const handleExportExcel = () => {
    const detailData = filteredDetails.map(r => ({
      paymentDate: r.item.paymentDate,
      payrollMonth: r.item.payrollMonth || '',
      employeeCode: r.employeeCode,
      idCardNumber: r.idCardNumber,
      fullName: r.fullName,
      departmentName: r.departmentName,
      monthNetSalary: r.monthNetSalary,
      paidAmount: r.item.paidAmount,
      remainingAfterPayment: r.remainingAfterPayment,
      paymentMethodLabel: r.item.paymentMethod === 'cash' ? 'Tiền mặt' : 'Chuyển khoản',
      referenceCode: r.item.referenceCode || '',
      note: r.item.note || ''
    }));

    const summaryData = filteredSummaries.map(s => ({
      employeeCode: s.employee.employeeCode,
      idCardNumber: s.employee.idCardNumber || '',
      fullName: s.employee.fullName,
      departmentName: s.departmentName,
      monthsBreakdown: s.monthNetList.map(m => `${formatShortMonth(m.monthKey)}: ${formatVND(m.netSalary)}`).join(' | '),
      totalNetSalary: s.totalNetSalary,
      totalPaidAmount: s.totalPaidAmount,
      remainingAmount: s.remainingAmount,
      lastPaymentDate: s.lastPaymentDate,
      statusLabel:
        s.status === 'settled' ? 'Đã chi đủ' :
        s.status === 'partial' ? 'Đang trả dần' :
        s.status === 'overpaid' ? 'Chi vượt' :
        s.status === 'unpaid' ? 'Chưa thanh toán' : 'Chưa phát sinh lương'
    }));

    exportDisbursementsToExcel(
      detailData,
      summaryData,
      scopeYear === 'all' ? 'TatCaCacNam' : `Nam_${scopeYear}`
    );
  };

  const toggleExpandEmp = (empId: string) => {
    setExpandedEmpIds(prev => {
      const next = new Set(prev);
      if (next.has(empId)) next.delete(empId);
      else next.add(empId);
      return next;
    });
  };

  const statusTextClass = (status: EmployeeLedgerSummary['status']) => {
    if (status === 'settled') return 'text-emerald-700 font-semibold';
    if (status === 'overpaid') return 'text-rose-700 font-semibold';
    if (status === 'partial') return 'text-amber-700 font-semibold';
    if (status === 'unpaid') return 'text-slate-800 font-semibold';
    return 'text-slate-400';
  };

  const statusLabel = (status: EmployeeLedgerSummary['status']) => {
    if (status === 'settled') return 'Đã chi đủ';
    if (status === 'overpaid') return 'Chi vượt';
    if (status === 'partial') return 'Trả một phần';
    if (status === 'unpaid') return 'Còn nợ lương';
    return 'Chưa phát sinh';
  };

  return (
    <div className="space-y-4">
      {/* Inline Notification Banner */}
      {bannerMessage && (
        <div
          className={`px-4 py-3 rounded-xl border text-xs flex items-center justify-between gap-3 ${
            bannerMessage.type === 'success'
              ? 'bg-emerald-50 border-emerald-200 text-emerald-900'
              : 'bg-rose-50 border-rose-200 text-rose-900'
          }`}
        >
          <div className="flex items-center gap-2 font-medium">
            {bannerMessage.type === 'success' ? (
              <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
            ) : (
              <AlertCircle className="w-4 h-4 text-rose-600 shrink-0" />
            )}
            <span>{bannerMessage.text}</span>
          </div>
          <button
            type="button"
            onClick={() => setBannerMessage(null)}
            className="text-slate-500 hover:text-slate-800 cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      )}

      {/* KPI Strip */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3 text-xs">
        <div className="bg-white p-4 rounded-xl border border-slate-200">
          <div className="text-slate-500 font-medium">
            Tổng lương thực lĩnh ({scopeYear === 'all' ? 'Tất cả năm' : `Năm ${scopeYear}`})
          </div>
          <div className="text-lg font-bold font-mono tabular-nums text-slate-900 mt-1">
            {formatVND(kpiTotalNet)}
          </div>
          <div className="text-[11px] text-slate-400 mt-0.5">
            {allEmployeeSummaries.filter(s => s.totalNetSalary !== 0).length} nhân sự có phát sinh
          </div>
        </div>

        <div className="bg-white p-4 rounded-xl border border-slate-200">
          <div className="text-slate-500 font-medium">Tổng số tiền đã thanh toán</div>
          <div className="text-lg font-bold font-mono tabular-nums text-emerald-700 mt-1">
            {formatVND(kpiTotalPaid)}
          </div>
          <div className="text-[11px] text-slate-400 mt-0.5">
            {scopedDisbursements.length} lượt chi lương đã ghi sổ
          </div>
        </div>

        <div className="bg-white p-4 rounded-xl border border-slate-200">
          <div className="text-slate-500 font-medium">Số tiền lương còn phải thanh toán</div>
          <div
            className={`text-lg font-bold font-mono tabular-nums mt-1 ${
              kpiTotalRemaining > 100
                ? 'text-amber-700'
                : kpiTotalRemaining < -100
                ? 'text-rose-700'
                : 'text-emerald-700'
            }`}
          >
            {formatVND(kpiTotalRemaining)}
          </div>
          <div className="text-[11px] text-slate-400 mt-0.5">
            {kpiTotalRemaining < -100
              ? 'Đang chi vượt thực lĩnh'
              : `${kpiUnpaidEmployees} nhân sự còn công nợ`}
          </div>
        </div>

        <div className="bg-white p-4 rounded-xl border border-slate-200 flex flex-col justify-between gap-2">
          <div className="text-slate-500 font-medium">Tỷ lệ hoàn tất chi trả</div>
          <div className="text-lg font-bold font-mono tabular-nums text-slate-900">
            {kpiTotalNet > 0 ? `${Math.min(100, Math.round((kpiTotalPaid / kpiTotalNet) * 100))}%` : '—'}
          </div>
          <div className="w-full h-1.5 bg-slate-100 rounded-full overflow-hidden">
            <div
              className="h-full bg-emerald-600 transition-all duration-200"
              style={{
                width: `${kpiTotalNet > 0 ? Math.min(100, Math.max(0, (kpiTotalPaid / kpiTotalNet) * 100)) : 0}%`
              }}
            />
          </div>
        </div>
      </div>

      {/* Toolbar: Sub-view + Actions */}
      <div className="bg-white p-4 rounded-xl border border-slate-200 space-y-3 text-xs">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
          <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg self-start">
            <button
              type="button"
              onClick={() => setSubView('details')}
              className={`px-3 py-1.5 rounded-md font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                subView === 'details'
                  ? 'bg-white text-slate-900 shadow-2xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Chi tiết đợt chi lương ({filteredDetails.length})
            </button>
            <button
              type="button"
              onClick={() => setSubView('summary')}
              className={`px-3 py-1.5 rounded-md font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                subView === 'summary'
                  ? 'bg-white text-slate-900 shadow-2xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Tổng hợp công nợ theo NV ({filteredSummaries.length})
            </button>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              onChange={handleExcelFileSelected}
              className="hidden"
            />
            {canModify && (
              <>
                <button
                  type="button"
                  onClick={handleDownloadTemplate}
                  className="flex items-center gap-1.5 px-3 py-2 bg-white hover:bg-slate-50 text-slate-700 border border-slate-300 font-semibold rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <FileSpreadsheet className="w-4 h-4 text-emerald-700" />
                  <span>Tải mẫu Excel</span>
                </button>
                <button
                  type="button"
                  onClick={() => fileInputRef.current?.click()}
                  className="flex items-center gap-1.5 px-3 py-2 bg-white hover:bg-emerald-50 text-emerald-800 border border-emerald-300 font-semibold rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <Upload className="w-4 h-4 text-emerald-700" />
                  <span>Nhập từ Excel</span>
                </button>
                <button
                  type="button"
                  onClick={() => openAddModal()}
                  className="flex items-center gap-1.5 px-3.5 py-2 bg-emerald-600 hover:bg-emerald-700 text-white font-semibold rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <Plus className="w-4 h-4" />
                  <span>Ghi nhận chi lương</span>
                </button>
              </>
            )}
            {canExport && (
              <button
                type="button"
                onClick={handleExportExcel}
                className="flex items-center gap-1.5 px-3 py-2 bg-slate-800 hover:bg-slate-900 text-white font-semibold rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Download className="w-4 h-4 text-emerald-300" />
                <span>Xuất Excel</span>
              </button>
            )}
          </div>
        </div>

        {/* Filters */}
        <div className="grid grid-cols-1 md:grid-cols-5 gap-2.5 pt-2 border-t border-slate-100">
          <div className="md:col-span-2 relative">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
            <input
              type="text"
              placeholder="Tìm Mã NV, Số CCCD, Họ tên, Số chứng từ..."
              value={searchTerm}
              onChange={e => setSearchTerm(e.target.value)}
              className="w-full pl-9 pr-3 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 focus:outline-none"
            />
          </div>

          <select
            value={scopeYear}
            onChange={e => setScopeYear(e.target.value)}
            className="w-full px-3 py-2 border border-slate-300 rounded-lg bg-white font-medium text-slate-800"
          >
            {availableYears.map(y => (
              <option key={y} value={String(y)}>
                Phạm vi: Năm {y}
              </option>
            ))}
            <option value="all">Phạm vi: Tất cả các năm</option>
          </select>

          <select
            value={filterDepartment}
            onChange={e => setFilterDepartment(e.target.value)}
            className="w-full px-3 py-2 border border-slate-300 rounded-lg bg-white"
          >
            <option value="all">Tất cả phòng ban</option>
            {departmentTree.map(item => (
              <option key={item.department.id} value={item.department.id}>
                {getDepartmentOptionLabel(item)}
              </option>
            ))}
          </select>

          <select
            value={debtFilter}
            onChange={e => setDebtFilter(e.target.value as DebtFilter)}
            className="w-full px-3 py-2 border border-slate-300 rounded-lg bg-white"
          >
            <option value="all">Mọi trạng thái công nợ</option>
            <option value="unpaid">Còn phải thanh toán (&gt; 0)</option>
            <option value="settled">Đã chi đủ</option>
            <option value="overpaid">Chi vượt thực lĩnh</option>
          </select>
        </div>
      </div>

      {/* Main Ledger Table */}
      <div className="bg-white rounded-xl border border-slate-200 overflow-hidden">
        <div className="overflow-x-auto">
          {subView === 'details' ? (
            <table className="w-full text-xs text-left border-collapse min-w-[1140px]">
              <thead className="bg-slate-50 text-slate-600 font-semibold border-b border-slate-200">
                <tr>
                  <th className="px-3.5 py-3 whitespace-nowrap">Ngày chi lương</th>
                  <th className="px-3 py-3 whitespace-nowrap">Mã NV</th>
                  <th className="px-3 py-3 whitespace-nowrap">Số căn cước</th>
                  <th className="px-3 py-3 min-w-[170px]">Họ tên người lao động</th>
                  <th className="px-3 py-3 min-w-[140px]">Phòng ban</th>
                  <th className="px-3 py-3 text-right whitespace-nowrap">Lương thực lĩnh các tháng</th>
                  <th className="px-3 py-3 text-right whitespace-nowrap">Số tiền đã thanh toán</th>
                  <th className="px-3 py-3 text-right whitespace-nowrap">Còn phải thanh toán</th>
                  <th className="px-3 py-3 min-w-[150px]">Chứng từ / Ghi chú</th>
                  {canModify && <th className="px-3 py-3 text-right whitespace-nowrap">Thao tác</th>}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {filteredDetails.length === 0 ? (
                  <tr>
                    <td colSpan={canModify ? 10 : 9} className="px-6 py-12 text-center">
                      <Wallet className="w-8 h-8 text-slate-300 mx-auto mb-2" />
                      <div className="text-sm font-semibold text-slate-700">
                        Chưa có dữ liệu chi lương nào trong phạm vi này
                      </div>
                      <p className="text-xs text-slate-500 mt-1 max-w-md mx-auto">
                        Hãy nhấn "Ghi nhận chi lương" hoặc nhập bảng chi lương từ tệp Excel để theo dõi công nợ lương tự động và đồng bộ lên Google Sheets.
                      </p>
                      {canModify && (
                        <div className="flex items-center justify-center gap-2 mt-4">
                          <button
                            type="button"
                            onClick={() => openAddModal()}
                            className="px-3.5 py-2 bg-emerald-600 hover:bg-emerald-700 text-white font-semibold rounded-lg text-xs cursor-pointer"
                          >
                            Ghi nhận đợt chi đầu tiên
                          </button>
                          <button
                            type="button"
                            onClick={() => fileInputRef.current?.click()}
                            className="px-3.5 py-2 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 font-semibold rounded-lg text-xs cursor-pointer"
                          >
                            Nhập từ Excel
                          </button>
                        </div>
                      )}
                    </td>
                  </tr>
                ) : (
                  filteredDetails.map(row => (
                    <tr key={row.item.id} className="hover:bg-slate-50/80 transition-colors">
                      <td className="px-3.5 py-3 font-mono font-semibold text-slate-900 whitespace-nowrap tabular-nums">
                        <div>{row.item.paymentDate || '—'}</div>
                        <div className="text-[11px] font-sans font-normal text-slate-500">
                          Kỳ: {formatShortMonth(row.item.payrollMonth || '')}
                        </div>
                      </td>
                      <td className="px-3 py-3 font-mono font-bold text-slate-800 whitespace-nowrap">
                        {row.employeeCode}
                      </td>
                      <td className="px-3 py-3 font-mono text-slate-700 whitespace-nowrap tabular-nums">
                        {row.idCardNumber}
                      </td>
                      <td className="px-3 py-3 font-semibold text-slate-900">
                        {row.fullName}
                      </td>
                      <td className="px-3 py-3 text-slate-600" title={row.departmentPath}>
                        {row.departmentName}
                      </td>
                      <td className="px-3 py-3 text-right font-mono tabular-nums whitespace-nowrap">
                        <div className="font-semibold text-slate-900">{formatVND(row.monthNetSalary)}</div>
                        <div className="text-[10px] font-sans text-slate-500">
                          Tổng kỳ lọc: {formatVND(row.totalNetAllMonths)}
                        </div>
                      </td>
                      <td className="px-3 py-3 text-right font-mono font-bold text-emerald-700 tabular-nums whitespace-nowrap">
                        {formatVND(row.item.paidAmount)}
                      </td>
                      <td className="px-3 py-3 text-right font-mono font-bold tabular-nums whitespace-nowrap">
                        <span
                          className={
                            row.remainingAfterPayment < -100
                              ? 'text-rose-700'
                              : row.remainingAfterPayment <= 100
                              ? 'text-emerald-700'
                              : 'text-amber-700'
                          }
                        >
                          {formatVND(row.remainingAfterPayment)}
                        </span>
                      </td>
                      <td className="px-3 py-3 text-[11px] text-slate-600">
                        <div>
                          {row.item.paymentMethod === 'cash' ? 'Tiền mặt' : 'Chuyển khoản'}
                          {row.item.referenceCode ? ` · ${row.item.referenceCode}` : ''}
                        </div>
                        {row.item.note && (
                          <div className="text-slate-400 truncate max-w-[180px]" title={row.item.note}>
                            {row.item.note}
                          </div>
                        )}
                      </td>
                      {canModify && (
                        <td className="px-3 py-3 text-right whitespace-nowrap">
                          <div className="inline-flex items-center gap-1">
                            <button
                              type="button"
                              onClick={() => openEditModal(row.item)}
                              title="Chỉnh sửa đợt chi"
                              className="p-1.5 text-slate-500 hover:text-slate-900 hover:bg-slate-100 rounded-md cursor-pointer"
                            >
                              <Edit3 className="w-3.5 h-3.5" />
                            </button>
                            <button
                              type="button"
                              onClick={() => setDeleteTarget(row.item)}
                              title="Xóa bản ghi chi lương"
                              className="p-1.5 text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded-md cursor-pointer"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </div>
                        </td>
                      )}
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          ) : (
            <table className="w-full text-xs text-left border-collapse min-w-[1120px]">
              <thead className="bg-slate-50 text-slate-600 font-semibold border-b border-slate-200">
                <tr>
                  <th className="w-9 px-2 py-3 text-center"></th>
                  <th className="px-3 py-3 whitespace-nowrap">Mã NV</th>
                  <th className="px-3 py-3 whitespace-nowrap">Số căn cước</th>
                  <th className="px-3 py-3 min-w-[170px]">Họ tên người lao động</th>
                  <th className="px-3 py-3 min-w-[130px]">Phòng ban</th>
                  <th className="px-3 py-3 min-w-[200px]">Lương thực lĩnh các tháng</th>
                  <th className="px-3 py-3 text-right whitespace-nowrap">Tổng đã thanh toán</th>
                  <th className="px-3 py-3 text-right whitespace-nowrap">Còn phải thanh toán</th>
                  <th className="px-3 py-3 whitespace-nowrap">Ngày chi gần nhất</th>
                  <th className="px-3 py-3 whitespace-nowrap">Trạng thái</th>
                  {canModify && <th className="px-3 py-3 text-right whitespace-nowrap">Thao tác</th>}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {filteredSummaries.length === 0 ? (
                  <tr>
                    <td colSpan={canModify ? 11 : 10} className="px-6 py-10 text-center text-slate-400">
                      Không có nhân sự phù hợp bộ lọc hiện tại.
                    </td>
                  </tr>
                ) : (
                  filteredSummaries.map(s => {
                    const isExpanded = expandedEmpIds.has(s.employee.id);
                    const empDisbs = scopedDisbursements
                      .filter(d => d.employeeId === s.employee.id)
                      .sort((a, b) => (b.paymentDate || '').localeCompare(a.paymentDate || ''));

                    return (
                      <React.Fragment key={s.employee.id}>
                        <tr className="hover:bg-slate-50/80 transition-colors">
                          <td className="px-2 py-3 text-center">
                            <button
                              type="button"
                              onClick={() => toggleExpandEmp(s.employee.id)}
                              title="Xem chi tiết từng tháng và lịch sử chi lương"
                              className="p-1 text-slate-400 hover:text-slate-700 rounded cursor-pointer"
                            >
                              {isExpanded ? <ChevronDown className="w-4 h-4" /> : <ChevronRight className="w-4 h-4" />}
                            </button>
                          </td>
                          <td className="px-3 py-3 font-mono font-bold text-slate-800 whitespace-nowrap">
                            {s.employee.employeeCode}
                          </td>
                          <td className="px-3 py-3 font-mono text-slate-700 whitespace-nowrap tabular-nums">
                            {s.employee.idCardNumber || '—'}
                          </td>
                          <td className="px-3 py-3 font-semibold text-slate-900">
                            {s.employee.fullName}
                          </td>
                          <td className="px-3 py-3 text-slate-600" title={s.departmentPath}>
                            {s.departmentName}
                          </td>
                          <td className="px-3 py-3">
                            <div className="font-mono font-bold text-slate-900 tabular-nums">
                              {formatVND(s.totalNetSalary)}
                            </div>
                            <div className="text-[11px] text-slate-500 mt-0.5 leading-snug">
                              {s.monthNetList.length > 0
                                ? s.monthNetList.slice(-3).map(m => `${formatShortMonth(m.monthKey)}: ${formatVND(m.netSalary)}`).join(' · ')
                                : 'Chưa phát sinh kỳ lương'}
                              {s.monthNetList.length > 3 ? ` (+${s.monthNetList.length - 3} tháng)` : ''}
                            </div>
                          </td>
                          <td className="px-3 py-3 text-right font-mono font-bold text-emerald-700 tabular-nums whitespace-nowrap">
                            <div>{formatVND(s.totalPaidAmount)}</div>
                            {s.paymentCount > 0 && (
                              <div className="text-[10px] font-sans font-normal text-slate-400">
                                {s.paymentCount} lượt chi
                              </div>
                            )}
                          </td>
                          <td className="px-3 py-3 text-right font-mono font-bold tabular-nums whitespace-nowrap">
                            <span
                              className={
                                s.remainingAmount < -100
                                  ? 'text-rose-700'
                                  : s.remainingAmount <= 100
                                  ? 'text-emerald-700'
                                  : 'text-amber-700'
                              }
                            >
                              {formatVND(s.remainingAmount)}
                            </span>
                          </td>
                          <td className="px-3 py-3 font-mono text-slate-600 whitespace-nowrap tabular-nums">
                            {s.lastPaymentDate || '—'}
                          </td>
                          <td className={`px-3 py-3 whitespace-nowrap ${statusTextClass(s.status)}`}>
                            {statusLabel(s.status)}
                          </td>
                          {canModify && (
                            <td className="px-3 py-3 text-right whitespace-nowrap">
                              <button
                                type="button"
                                onClick={() => openAddModal(s.employee.id)}
                                className="px-2.5 py-1 bg-white border border-slate-300 hover:border-emerald-500 hover:text-emerald-700 text-slate-700 font-semibold rounded-md transition-colors cursor-pointer"
                              >
                                Chi lương
                              </button>
                            </td>
                          )}
                        </tr>

                        {isExpanded && (
                          <tr className="bg-slate-50/70">
                            <td colSpan={canModify ? 11 : 10} className="px-8 py-4">
                              <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 text-xs">
                                <div>
                                  <div className="font-semibold text-slate-800 mb-2">
                                    Chi tiết lương thực lĩnh theo từng tháng
                                  </div>
                                  {s.monthNetList.length === 0 ? (
                                    <div className="text-slate-400">Chưa có tháng nào phát sinh lương thực lĩnh.</div>
                                  ) : (
                                    <div className="divide-y divide-slate-200/70 border-t border-b border-slate-200/70">
                                      {s.monthNetList.map(m => (
                                        <div key={m.monthKey} className="py-1.5 flex items-center justify-between gap-4">
                                          <span className="font-medium text-slate-700">{formatShortMonth(m.monthKey)}</span>
                                          <span className="font-mono font-semibold text-slate-900 tabular-nums">
                                            {formatVND(m.netSalary)}
                                          </span>
                                        </div>
                                      ))}
                                    </div>
                                  )}
                                </div>

                                <div>
                                  <div className="font-semibold text-slate-800 mb-2">
                                    Lịch sử các lần thanh toán lương
                                  </div>
                                  {empDisbs.length === 0 ? (
                                    <div className="text-slate-400">Chưa ghi nhận lần chi lương nào.</div>
                                  ) : (
                                    <div className="divide-y divide-slate-200/70 border-t border-b border-slate-200/70">
                                      {empDisbs.map(d => (
                                        <div key={d.id} className="py-1.5 flex items-center justify-between gap-3">
                                          <div className="min-w-0">
                                            <span className="font-mono text-slate-800 tabular-nums">{d.paymentDate}</span>
                                            <span className="mx-1.5 text-slate-400" aria-hidden="true">·</span>
                                            <span className="text-slate-600">Kỳ {formatShortMonth(d.payrollMonth || '')}</span>
                                            {d.referenceCode && (
                                              <>
                                                <span className="mx-1.5 text-slate-400" aria-hidden="true">·</span>
                                                <span className="text-slate-500">{d.referenceCode}</span>
                                              </>
                                            )}
                                          </div>
                                          <div className="flex items-center gap-2 shrink-0">
                                            <span className="font-mono font-bold text-emerald-700 tabular-nums">
                                              {formatVND(d.paidAmount)}
                                            </span>
                                            {canModify && (
                                              <button
                                                type="button"
                                                onClick={() => openEditModal(d)}
                                                className="text-slate-400 hover:text-slate-800 cursor-pointer"
                                                title="Sửa"
                                              >
                                                <Edit3 className="w-3.5 h-3.5" />
                                              </button>
                                            )}
                                          </div>
                                        </div>
                                      ))}
                                    </div>
                                  )}
                                </div>
                              </div>
                            </td>
                          </tr>
                        )}
                      </React.Fragment>
                    );
                  })
                )}
              </tbody>
            </table>
          )}
        </div>
      </div>

      {/* Add / Edit Disbursement Modal */}
      {formModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/60 backdrop-blur-xs p-4">
          <form
            onSubmit={handleSaveForm}
            className="bg-white rounded-2xl border border-slate-200 shadow-2xl max-w-lg w-full p-6 space-y-4 text-xs"
          >
            <div className="flex items-center justify-between border-b border-slate-200 pb-3">
              <h3 className="text-base font-bold text-slate-900">
                {formModal.mode === 'edit' ? 'Cập Nhật Đợt Chi Lương' : 'Ghi Nhận Chi Lương Mới'}
              </h3>
              <button
                type="button"
                onClick={() => setFormModal(null)}
                className="p-1 text-slate-400 hover:text-slate-700 rounded cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            {formError && (
              <div className="p-2.5 bg-rose-50 border border-rose-200 text-rose-800 rounded-lg font-medium">
                {formError}
              </div>
            )}

            <div className="space-y-3">
              <div>
                <label className="block font-semibold text-slate-700 mb-1">Người lao động *</label>
                <select
                  value={formModal.employeeId}
                  onChange={e => {
                    const nextId = e.target.value;
                    const remain = nextId ? Math.max(0, getEmployeeRemainingDebt(nextId)) : 0;
                    setFormModal({
                      ...formModal,
                      employeeId: nextId,
                      paidAmount: formModal.mode === 'add' && remain > 0 ? String(Math.round(remain)) : formModal.paidAmount
                    });
                  }}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg bg-white font-medium"
                  required
                >
                  <option value="">-- Chọn nhân viên --</option>
                  {employees.map(emp => (
                    <option key={emp.id} value={emp.id}>
                      {emp.employeeCode} · {emp.fullName} ({emp.idCardNumber || 'Chưa có CCCD'})
                    </option>
                  ))}
                </select>
                {formModal.employeeId && (() => {
                  const emp = empMap.get(formModal.employeeId);
                  if (!emp) return null;
                  const monthNet = getEmployeeMonthNet(emp.id, formModal.payrollMonth);
                  const remain = getEmployeeRemainingDebt(emp.id);
                  return (
                    <div className="mt-1.5 text-[11px] text-slate-600 flex flex-wrap items-center gap-x-3 gap-y-0.5">
                      <span>Phòng: <strong>{depMap.get(emp.departmentId) || '—'}</strong></span>
                      <span aria-hidden="true">·</span>
                      <span>Thực lĩnh {formatShortMonth(formModal.payrollMonth)}: <strong className="font-mono">{formatVND(monthNet)}</strong></span>
                      <span aria-hidden="true">·</span>
                      <span>Còn nợ hiện tại: <strong className="font-mono text-amber-700">{formatVND(remain)}</strong></span>
                    </div>
                  );
                })()}
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Ngày chi lương *</label>
                  <input
                    type="date"
                    value={formModal.paymentDate}
                    onChange={e => setFormModal({ ...formModal, paymentDate: e.target.value })}
                    className="w-full px-3 py-2 border border-slate-300 rounded-lg font-mono tabular-nums"
                    required
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Kỳ lương đối chiếu *</label>
                  <input
                    type="month"
                    value={formModal.payrollMonth}
                    onChange={e => setFormModal({ ...formModal, payrollMonth: e.target.value })}
                    className="w-full px-3 py-2 border border-slate-300 rounded-lg font-mono tabular-nums"
                    required
                  />
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Số tiền đã thanh toán (VNĐ) *</label>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={formModal.paidAmount}
                    onChange={e =>
                      setFormModal({
                        ...formModal,
                        paidAmount: formatThousandInput(e.target.value)
                      })
                    }
                    placeholder="VD: 12.000.000"
                    className="w-full px-3 py-2 border border-slate-300 rounded-lg font-mono font-bold text-slate-900 tabular-nums"
                    required
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Hình thức chi trả</label>
                  <select
                    value={formModal.paymentMethod}
                    onChange={e => setFormModal({ ...formModal, paymentMethod: e.target.value as DisbursementPaymentMethod })}
                    className="w-full px-3 py-2 border border-slate-300 rounded-lg bg-white"
                  >
                    <option value="transfer">Chuyển khoản ngân hàng</option>
                    <option value="cash">Tiền mặt</option>
                  </select>
                </div>
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Số chứng từ / UNC / Phiếu chi</label>
                <input
                  type="text"
                  value={formModal.referenceCode}
                  onChange={e => setFormModal({ ...formModal, referenceCode: e.target.value })}
                  placeholder="VD: UNC-2026-0915"
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg"
                />
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Ghi chú / Diễn giải</label>
                <textarea
                  rows={2}
                  value={formModal.note}
                  onChange={e => setFormModal({ ...formModal, note: e.target.value })}
                  placeholder="Nội dung chi lương..."
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg"
                />
              </div>
            </div>

            <div className="flex justify-end gap-2 pt-3 border-t border-slate-100">
              <button
                type="button"
                onClick={() => setFormModal(null)}
                className="px-4 py-2 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 font-semibold rounded-lg cursor-pointer"
              >
                Hủy
              </button>
              <button
                type="submit"
                className="px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white font-semibold rounded-lg cursor-pointer"
              >
                {formModal.mode === 'edit' ? 'Lưu thay đổi' : 'Xác nhận ghi nhận'}
              </button>
            </div>
          </form>
        </div>
      )}

      {/* Confirm Delete Modal */}
      {deleteTarget && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/60 backdrop-blur-xs p-4">
          <div className="bg-white rounded-2xl border border-slate-200 shadow-2xl max-w-sm w-full p-6 space-y-4 text-xs">
            <h3 className="text-base font-bold text-slate-900">Xóa bản ghi chi lương?</h3>
            <p className="text-slate-600 leading-relaxed">
              Bạn chắc chắn muốn xóa đợt chi lương ngày <strong className="font-mono">{deleteTarget.paymentDate}</strong> số tiền{' '}
              <strong className="font-mono text-rose-700">{formatVND(deleteTarget.paidAmount)}</strong> của{' '}
              <strong>{empMap.get(deleteTarget.employeeId)?.fullName || deleteTarget.fullName}</strong>? Công nợ lương sẽ được tính lại tự động.
            </p>
            <div className="flex justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setDeleteTarget(null)}
                className="px-4 py-2 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 font-semibold rounded-lg cursor-pointer"
              >
                Hủy
              </button>
              <button
                type="button"
                onClick={() => {
                  onDeleteDisbursement(deleteTarget.id);
                  setDeleteTarget(null);
                  showBanner('success', 'Đã xóa bản ghi chi lương và cập nhật công nợ.');
                }}
                className="px-4 py-2 bg-rose-600 hover:bg-rose-700 text-white font-semibold rounded-lg cursor-pointer"
              >
                Xóa bản ghi
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Excel Verification Preview Modal */}
      {importPreview && (
        <DisbursementImportPreviewModal
          isOpen={true}
          fileName={importPreview.fileName}
          initialRows={importPreview.rows}
          employees={employees}
          departments={settings.departments || []}
          existingDisbursements={salaryDisbursements}
          getEmployeeMonthNet={getEmployeeMonthNet}
          getEmployeeRemainingDebt={getEmployeeRemainingDebt}
          currentUsername={currentUsername}
          onClose={() => setImportPreview(null)}
          onConfirmImport={items => {
            onBatchAddDisbursements(items);
            setImportPreview(null);
            showBanner(
              'success',
              `Đã nhập thành công ${items.length} dòng chi lương (${formatVND(items.reduce((s, i) => s + i.paidAmount, 0))}) và tự động đồng bộ.`
            );
          }}
        />
      )}

      {/* Bulk Disbursement Modal */}
      {bulkModal && (
        <BulkDisbursementModal
          isOpen={true}
          employees={scopedEmployees}
          timekeepings={timekeepings}
          insurances={insurances}
          mealRegistrations={mealRegistrations}
          specialAllowances={specialAllowances}
          dependents={dependents}
          salaryDisbursements={salaryDisbursements}
          settings={settings}
          defaultCutoffMonth={currentMonthKey}
          prefillEmployeeId={bulkModal.prefillEmployeeId}
          currentUsername={currentUsername}
          onClose={() => setBulkModal(null)}
          onConfirm={items => {
            onBatchAddDisbursements(items);
            setBulkModal(null);
            showBanner(
              'success',
              `Đã ghi nhận chi lương hàng loạt cho ${items.length} người lao động (${formatVND(items.reduce((s, i) => s + i.paidAmount, 0))}) và tự động đồng bộ.`
            );
          }}
        />
      )}
    </div>
  );
};
