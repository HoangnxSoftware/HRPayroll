import React, { useMemo, useState } from 'react';
import { AlertCircle, RotateCcw, Search, X } from 'lucide-react';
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
  isEmployeeActiveInMonth,
  normalizeToMonthKey
} from '../utils/payrollCalculator';
import {
  buildDepartmentHierarchy,
  getDepartmentDescendantIdSet,
  getDepartmentFullPath,
  getDepartmentOptionLabel
} from '../utils/departmentHelper';

export const formatThousandInput = (value: string | number | null | undefined): string => {
  if (value === null || value === undefined || value === '') return '';
  const digits = String(value).replace(/[^\d]/g, '');
  if (!digits) return '';
  const num = Number(digits);
  if (!Number.isFinite(num)) return '';
  return new Intl.NumberFormat('vi-VN').format(num);
};

export const parseThousandInput = (value: string | number | null | undefined): number => {
  if (value === null || value === undefined || value === '') return 0;
  const digits = String(value).replace(/[^\d]/g, '');
  if (!digits) return 0;
  const num = Number(digits);
  return Number.isFinite(num) && num >= 0 ? Math.round(num) : 0;
};

const toTkMonthKey = (tk: TimekeepingRecord): string => {
  const normalized = normalizeToMonthKey(tk.month);
  if (/^\d{4}-\d{2}$/.test(normalized)) return normalized;
  const m = Number(tk.month);
  const y = Number(tk.year);
  if (Number.isFinite(y) && y >= 2000 && Number.isFinite(m) && m >= 1 && m <= 12) {
    return `${y}-${String(m).padStart(2, '0')}`;
  }
  return '';
};

const formatShortMonth = (monthKey: string): string => {
  if (!monthKey || !/^\d{4}-\d{2}$/.test(monthKey)) return monthKey || '—';
  const [y, m] = monthKey.split('-');
  return `T${Number(m)}/${y}`;
};

type AmountSourceMode = 'remaining' | 'total_net';

interface EmployeeCutoffSummary {
  employee: Employee;
  departmentName: string;
  departmentPath: string;
  monthCount: number;
  monthsLabel: string;
  totalNetUpToCutoff: number;
  paidUpToCutoff: number;
  remainingUpToCutoff: number;
}

export interface BulkDisbursementModalProps {
  isOpen: boolean;
  employees: Employee[];
  timekeepings: TimekeepingRecord[];
  insurances: InsuranceRecord[];
  mealRegistrations: MealRegistration[];
  specialAllowances: SpecialAllowance[];
  dependents: Dependent[];
  salaryDisbursements: SalaryDisbursement[];
  settings: SystemSettings;
  defaultCutoffMonth: string;
  prefillEmployeeId?: string;
  currentUsername?: string;
  onClose: () => void;
  onConfirm: (items: SalaryDisbursement[]) => void;
}

export const BulkDisbursementModal: React.FC<BulkDisbursementModalProps> = ({
  isOpen,
  employees,
  timekeepings,
  insurances,
  mealRegistrations,
  specialAllowances,
  dependents,
  salaryDisbursements,
  settings,
  defaultCutoffMonth,
  prefillEmployeeId,
  currentUsername,
  onClose,
  onConfirm
}) => {
  const [paymentDate, setPaymentDate] = useState<string>(() => new Date().toISOString().slice(0, 10));
  const [cutoffMonth, setCutoffMonth] = useState<string>(() =>
    /^\d{4}-\d{2}$/.test(defaultCutoffMonth)
      ? defaultCutoffMonth
      : `${settings.currentYear}-${String(settings.currentMonth).padStart(2, '0')}`
  );
  const [paymentMethod, setPaymentMethod] = useState<DisbursementPaymentMethod>('transfer');
  const [referenceCode, setReferenceCode] = useState('');
  const [note, setNote] = useState('');
  const [amountMode, setAmountMode] = useState<AmountSourceMode>('remaining');

  const [searchTerm, setSearchTerm] = useState('');
  const [filterDepartment, setFilterDepartment] = useState('all');
  const [showOnlySelected, setShowOnlySelected] = useState(false);

  // Số tiền người dùng tự chỉnh sửa theo từng nhân viên (lưu dạng số nguyên)
  const [editedAmounts, setEditedAmounts] = useState<Record<string, number>>({});
  const [submitError, setSubmitError] = useState<string | null>(null);

  const depMap = useMemo(
    () => new Map((settings?.departments || []).map(d => [d.id, d.name])),
    [settings?.departments]
  );
  const departmentTree = useMemo(
    () => buildDepartmentHierarchy(settings?.departments || []),
    [settings?.departments]
  );
  const filterDeptIdSet = useMemo(
    () =>
      filterDepartment === 'all'
        ? null
        : getDepartmentDescendantIdSet(settings?.departments || [], filterDepartment),
    [settings?.departments, filterDepartment]
  );

  // Tính lũy kế lương thực lĩnh và đã thanh toán của TOÀN BỘ lao động đến kỳ đã chọn
  const summaries: EmployeeCutoffSummary[] = useMemo(() => {
    const safeCutoff = /^\d{4}-\d{2}$/.test(cutoffMonth)
      ? cutoffMonth
      : `${settings.currentYear}-${String(settings.currentMonth).padStart(2, '0')}`;
    const [cutoffYearStr, cutoffMonthStr] = safeCutoff.split('-');
    const cutoffYear = Number(cutoffYearStr);
    const cutoffMonthNum = Number(cutoffMonthStr);

    const tkIndex = new Map<string, TimekeepingRecord>();
    const candidateYears = new Set<number>([cutoffYear, settings.currentYear]);
    const monthsWithActivity = new Set<string>([safeCutoff]);

    timekeepings.forEach(tk => {
      const mk = toTkMonthKey(tk);
      if (mk && mk <= safeCutoff) {
        tkIndex.set(`${tk.employeeId}|${mk}`, tk);
        monthsWithActivity.add(mk);
        const y = Number(mk.split('-')[0]);
        if (y >= 2000) candidateYears.add(y);
      }
    });

    salaryDisbursements.forEach(d => {
      if (d.payrollMonth && /^\d{4}-\d{2}$/.test(d.payrollMonth) && d.payrollMonth <= safeCutoff) {
        monthsWithActivity.add(d.payrollMonth);
        const y = Number(d.payrollMonth.split('-')[0]);
        if (y >= 2000) candidateYears.add(y);
      }
    });

    const sortedYears = Array.from(candidateYears)
      .filter(y => y <= cutoffYear)
      .sort((a, b) => a - b);

    const monthsToEvaluate: string[] = [];
    sortedYears.forEach(y => {
      const maxM = y === cutoffYear ? cutoffMonthNum : 12;
      for (let m = 1; m <= maxM; m++) {
        const mk = `${y}-${String(m).padStart(2, '0')}`;
        if (monthsWithActivity.has(mk) || y === cutoffYear) {
          monthsToEvaluate.push(mk);
        }
      }
    });

    const paidMap = new Map<string, number>();
    salaryDisbursements.forEach(d => {
      if (!d.payrollMonth || d.payrollMonth <= safeCutoff) {
        paidMap.set(d.employeeId, (paidMap.get(d.employeeId) || 0) + (d.paidAmount || 0));
      }
    });

    // Gom trước dữ liệu nhân sự để tính nhanh hơn
    const insByEmp = new Map<string, InsuranceRecord>();
    insurances.forEach(i => {
      if (!insByEmp.has(i.employeeId)) insByEmp.set(i.employeeId, i);
    });
    const mealsByEmp = new Map<string, MealRegistration[]>();
    mealRegistrations.forEach(mr => {
      const arr = mealsByEmp.get(mr.employeeId) || [];
      arr.push(mr);
      mealsByEmp.set(mr.employeeId, arr);
    });
    const allowByEmp = new Map<string, SpecialAllowance[]>();
    specialAllowances.forEach(a => {
      const arr = allowByEmp.get(a.employeeId) || [];
      arr.push(a);
      allowByEmp.set(a.employeeId, arr);
    });
    const depByEmp = new Map<string, Dependent[]>();
    dependents.forEach(d => {
      const arr = depByEmp.get(d.employeeId) || [];
      arr.push(d);
      depByEmp.set(d.employeeId, arr);
    });

    return employees.map(emp => {
      const ins = insByEmp.get(emp.id);
      const empMeals = mealsByEmp.get(emp.id) || [];
      const empAllows = allowByEmp.get(emp.id) || [];
      const empDeps = depByEmp.get(emp.id) || [];

      const activeMonthKeys: string[] = [];
      let totalNet = 0;

      monthsToEvaluate.forEach(mk => {
        const [yStr, mStr] = mk.split('-');
        const y = Number(yStr);
        const m = Number(mStr);
        if (!isEmployeeActiveInMonth(emp, m, y)) return;

        const tk = tkIndex.get(`${emp.id}|${mk}`);
        const meal = empMeals.find(mr => mr.month === mk || !mr.month);
        const monthAllows = empAllows.filter(a => a.month === mk || !a.month);

        const pr = calculateEmployeePayroll(
          emp,
          tk,
          ins,
          meal,
          monthAllows,
          empDeps,
          { ...settings, currentYear: y, currentMonth: m },
          0,
          0,
          timekeepings
        );

        if (pr.netSalary !== 0 || tk) {
          totalNet += pr.netSalary;
          if (pr.netSalary !== 0) activeMonthKeys.push(mk);
        }
      });

      const paid = paidMap.get(emp.id) || 0;
      const remaining = totalNet - paid;
      const monthsLabel =
        activeMonthKeys.length === 0
          ? 'Chưa phát sinh lương'
          : activeMonthKeys.length === 1
          ? formatShortMonth(activeMonthKeys[0])
          : `${formatShortMonth(activeMonthKeys[0])} – ${formatShortMonth(activeMonthKeys[activeMonthKeys.length - 1])}`;

      return {
        employee: emp,
        departmentName: depMap.get(emp.departmentId) || 'Chưa phân phòng',
        departmentPath: getDepartmentFullPath(settings?.departments || [], emp.departmentId),
        monthCount: activeMonthKeys.length,
        monthsLabel,
        totalNetUpToCutoff: Math.round(totalNet),
        paidUpToCutoff: Math.round(paid),
        remainingUpToCutoff: Math.round(remaining)
      };
    });
  }, [
    cutoffMonth,
    employees,
    timekeepings,
    insurances,
    mealRegistrations,
    specialAllowances,
    dependents,
    salaryDisbursements,
    settings,
    depMap
  ]);

  const summaryMap = useMemo(() => {
    const map = new Map<string, EmployeeCutoffSummary>();
    summaries.forEach(s => map.set(s.employee.id, s));
    return map;
  }, [summaries]);

  // Giá trị mặc định của từng lao động theo chế độ hiện tại
  const getDefaultAmount = (s: EmployeeCutoffSummary, mode: AmountSourceMode = amountMode): number => {
    if (mode === 'total_net') {
      return Math.max(0, Math.round(s.totalNetUpToCutoff));
    }
    return Math.max(0, Math.round(s.remainingUpToCutoff));
  };

  // Danh sách nhân viên được chọn ban đầu
  const [selectedIds, setSelectedIds] = useState<Set<string>>(() => {
    if (prefillEmployeeId) {
      return new Set([prefillEmployeeId]);
    }
    const init = new Set<string>();
    summaries.forEach(s => {
      if (s.remainingUpToCutoff > 0) init.add(s.employee.id);
    });
    return init;
  });

  if (!isOpen) return null;

  const getEffectiveAmount = (s: EmployeeCutoffSummary): number => {
    if (Object.prototype.hasOwnProperty.call(editedAmounts, s.employee.id)) {
      return editedAmounts[s.employee.id];
    }
    return getDefaultAmount(s);
  };

  const filteredSummaries = summaries.filter(s => {
    if (showOnlySelected && !selectedIds.has(s.employee.id)) return false;
    if (filterDeptIdSet && !filterDeptIdSet.has(s.employee.departmentId)) return false;
    const q = searchTerm.trim().toLowerCase();
    if (q) {
      const hit =
        s.employee.fullName.toLowerCase().includes(q) ||
        s.employee.employeeCode.toLowerCase().includes(q) ||
        (s.employee.idCardNumber || '').toLowerCase().includes(q) ||
        s.departmentName.toLowerCase().includes(q);
      if (!hit) return false;
    }
    return true;
  });

  const allFilteredSelected =
    filteredSummaries.length > 0 && filteredSummaries.every(s => selectedIds.has(s.employee.id));

  const toggleSelectOne = (empId: string) => {
    setSubmitError(null);
    setSelectedIds(prev => {
      const next = new Set(prev);
      if (next.has(empId)) next.delete(empId);
      else next.add(empId);
      return next;
    });
  };

  const toggleSelectAllFiltered = () => {
    setSubmitError(null);
    setSelectedIds(prev => {
      const next = new Set(prev);
      if (allFilteredSelected) {
        filteredSummaries.forEach(s => next.delete(s.employee.id));
      } else {
        filteredSummaries.forEach(s => next.add(s.employee.id));
      }
      return next;
    });
  };

  const handleSelectWithPositive = (mode: AmountSourceMode) => {
    setSubmitError(null);
    const next = new Set<string>();
    filteredSummaries.forEach(s => {
      const val = mode === 'total_net' ? s.totalNetUpToCutoff : s.remainingUpToCutoff;
      if (val > 0) next.add(s.employee.id);
    });
    setSelectedIds(next);
  };

  const handleSwitchAmountMode = (nextMode: AmountSourceMode) => {
    setAmountMode(nextMode);
    setEditedAmounts({});
    setSubmitError(null);
  };

  const handleAmountChange = (empId: string, rawInput: string) => {
    setSubmitError(null);
    const parsed = parseThousandInput(rawInput);
    setEditedAmounts(prev => ({
      ...prev,
      [empId]: parsed
    }));
  };

  const handleResetRowAmount = (empId: string) => {
    setSubmitError(null);
    setEditedAmounts(prev => {
      const next = { ...prev };
      delete next[empId];
      return next;
    });
  };

  const editedCount = Object.keys(editedAmounts).length;

  // Tổng hợp chân modal theo các lao động đã chọn
  let selectedTotalNet = 0;
  let selectedTotalPay = 0;
  let selectedZeroCount = 0;
  selectedIds.forEach(id => {
    const s = summaryMap.get(id);
    if (!s) return;
    selectedTotalNet += s.totalNetUpToCutoff;
    const pay = getEffectiveAmount(s);
    selectedTotalPay += pay;
    if (pay <= 0) selectedZeroCount += 1;
  });

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    setSubmitError(null);

    if (!/^\d{4}-\d{2}-\d{2}$/.test(paymentDate)) {
      setSubmitError('Vui lòng chọn ngày chi lương hợp lệ.');
      return;
    }
    if (!/^\d{4}-\d{2}$/.test(cutoffMonth)) {
      setSubmitError('Vui lòng chọn kỳ lương tính đến hợp lệ.');
      return;
    }
    if (selectedIds.size === 0) {
      setSubmitError('Vui lòng chọn ít nhất một người lao động để chi lương.');
      return;
    }
    if (selectedZeroCount > 0) {
      setSubmitError(
        `Có ${selectedZeroCount} lao động đang được chọn nhưng số tiền thanh toán bằng 0 đ. Vui lòng nhập số tiền hoặc bỏ chọn trước khi xác nhận.`
      );
      return;
    }

    const nowIso = new Date().toISOString();
    const refTrim = referenceCode.trim() || undefined;
    const noteTrim = note.trim() || undefined;

    const items: SalaryDisbursement[] = [];
    summaries.forEach(s => {
      if (!selectedIds.has(s.employee.id)) return;
      const paidAmount = getEffectiveAmount(s);
      if (paidAmount <= 0) return;
      items.push({
        id: `disb-${Date.now()}-${Math.random().toString(36).slice(2, 7)}-${items.length}`,
        paymentDate,
        payrollMonth: cutoffMonth,
        employeeId: s.employee.id,
        employeeCode: s.employee.employeeCode,
        idCardNumber: s.employee.idCardNumber || '',
        fullName: s.employee.fullName,
        departmentId: s.employee.departmentId,
        paidAmount,
        paymentMethod,
        referenceCode: refTrim,
        note: noteTrim,
        createdAt: nowIso,
        createdBy: currentUsername
      });
    });

    if (items.length === 0) {
      setSubmitError('Không có khoản chi nào hợp lệ để ghi nhận.');
      return;
    }

    onConfirm(items);
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/60 backdrop-blur-xs p-3 sm:p-5">
      <form
        onSubmit={handleSubmit}
        className="bg-white rounded-2xl border border-slate-200 shadow-2xl w-full max-w-6xl max-h-[92vh] flex flex-col overflow-hidden text-xs"
      >
        {/* Header */}
        <div className="px-5 py-4 border-b border-slate-200 flex items-start justify-between gap-4 shrink-0">
          <div>
            <h3 className="text-base font-bold text-slate-900">Ghi Nhận Chi Lương Hàng Loạt</h3>
            <p className="text-xs text-slate-500 mt-0.5">
              Chọn người lao động cần chi lương. Tổng lương thực lĩnh được cộng lũy kế đến hết{' '}
              <strong className="text-slate-800">{formatShortMonth(cutoffMonth)}</strong>; có thể sửa trực tiếp số tiền thanh toán từng người.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-400 hover:text-slate-700 hover:bg-slate-100 rounded-lg cursor-pointer shrink-0"
            title="Đóng"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Common batch parameters & filters */}
        <div className="px-5 py-3.5 bg-slate-50/70 border-b border-slate-200 space-y-3 shrink-0">
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-2.5">
            <div>
              <label className="block font-semibold text-slate-700 mb-1">Ngày chi lương *</label>
              <input
                type="date"
                value={paymentDate}
                onChange={e => setPaymentDate(e.target.value)}
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white font-mono tabular-nums"
                required
              />
            </div>
            <div>
              <label className="block font-semibold text-slate-700 mb-1">Lũy kế lương đến kỳ *</label>
              <input
                type="month"
                value={cutoffMonth}
                onChange={e => {
                  setCutoffMonth(e.target.value);
                  setSubmitError(null);
                }}
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white font-mono tabular-nums"
                required
              />
            </div>
            <div>
              <label className="block font-semibold text-slate-700 mb-1">Hình thức chi trả</label>
              <select
                value={paymentMethod}
                onChange={e => setPaymentMethod(e.target.value as DisbursementPaymentMethod)}
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white"
              >
                <option value="transfer">Chuyển khoản ngân hàng</option>
                <option value="cash">Tiền mặt</option>
              </select>
            </div>
            <div>
              <label className="block font-semibold text-slate-700 mb-1">Số chứng từ / UNC chung</label>
              <input
                type="text"
                value={referenceCode}
                onChange={e => setReferenceCode(e.target.value)}
                placeholder="VD: UNC-2026-1226"
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white"
              />
            </div>
            <div>
              <label className="block font-semibold text-slate-700 mb-1">Ghi chú chung</label>
              <input
                type="text"
                value={note}
                onChange={e => setNote(e.target.value)}
                placeholder="Nội dung chi lương đợt này..."
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white"
              />
            </div>
          </div>

          <div className="flex flex-col xl:flex-row xl:items-center xl:justify-between gap-2.5 pt-2.5 border-t border-slate-200/80">
            <div className="flex flex-wrap items-center gap-2 flex-1">
              <div className="relative flex-1 min-w-[200px] max-w-xs">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-2" />
                <input
                  type="text"
                  value={searchTerm}
                  onChange={e => setSearchTerm(e.target.value)}
                  placeholder="Tìm Mã NV, CCCD, Họ tên..."
                  className="w-full pl-8 pr-2.5 py-1.5 border border-slate-300 rounded-lg bg-white focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                />
              </div>

              <select
                value={filterDepartment}
                onChange={e => setFilterDepartment(e.target.value)}
                className="px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white max-w-[230px]"
              >
                <option value="all">Tất cả phòng ban</option>
                {departmentTree.map(item => (
                  <option key={item.department.id} value={item.department.id}>
                    {getDepartmentOptionLabel(item)}
                  </option>
                ))}
              </select>

              <label className="inline-flex items-center gap-1.5 text-slate-700 font-medium cursor-pointer whitespace-nowrap px-1">
                <input
                  type="checkbox"
                  checked={showOnlySelected}
                  onChange={e => setShowOnlySelected(e.target.checked)}
                  className="rounded border-slate-300 text-emerald-600 focus:ring-emerald-500 cursor-pointer"
                />
                <span>Chỉ hiện đã chọn ({selectedIds.size})</span>
              </label>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div className="inline-flex items-center gap-1 bg-slate-200/70 p-0.5 rounded-lg">
                <button
                  type="button"
                  onClick={() => handleSwitchAmountMode('remaining')}
                  title="Tự điền theo (Tổng thực lĩnh lũy kế − Đã thanh toán)"
                  className={`px-2.5 py-1 rounded-md font-semibold transition-colors whitespace-nowrap cursor-pointer ${
                    amountMode === 'remaining'
                      ? 'bg-white text-slate-900 shadow-2xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Lấy còn phải trả
                </button>
                <button
                  type="button"
                  onClick={() => handleSwitchAmountMode('total_net')}
                  title="Tự điền theo toàn bộ Tổng lương thực lĩnh đến kỳ chi lương"
                  className={`px-2.5 py-1 rounded-md font-semibold transition-colors whitespace-nowrap cursor-pointer ${
                    amountMode === 'total_net'
                      ? 'bg-white text-slate-900 shadow-2xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Lấy tổng thực lĩnh
                </button>
              </div>

              <button
                type="button"
                onClick={() => handleSelectWithPositive(amountMode)}
                className="px-2.5 py-1.5 bg-white border border-slate-300 hover:bg-slate-100 text-slate-700 font-semibold rounded-lg whitespace-nowrap cursor-pointer"
              >
                {amountMode === 'total_net' ? 'Chọn có thực lĩnh' : 'Chọn còn phải trả'}
              </button>
              <button
                type="button"
                onClick={() => {
                  setSubmitError(null);
                  setSelectedIds(new Set());
                }}
                className="px-2.5 py-1.5 bg-white border border-slate-300 hover:bg-slate-100 text-slate-600 font-semibold rounded-lg whitespace-nowrap cursor-pointer"
              >
                Bỏ chọn
              </button>
              {editedCount > 0 && (
                <button
                  type="button"
                  onClick={() => setEditedAmounts({})}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 text-amber-700 hover:bg-amber-50 border border-amber-200 font-semibold rounded-lg whitespace-nowrap cursor-pointer"
                >
                  <RotateCcw className="w-3 h-3" />
                  <span>Đặt lại ({editedCount})</span>
                </button>
              )}
            </div>
          </div>

          {submitError && (
            <div className="px-3 py-2 bg-rose-50 border border-rose-200 text-rose-800 rounded-lg font-medium flex items-center gap-2">
              <AlertCircle className="w-4 h-4 shrink-0 text-rose-600" />
              <span>{submitError}</span>
            </div>
          )}
        </div>

        {/* Employee Table */}
        <div className="flex-1 overflow-auto min-h-[260px]">
          <table className="w-full text-xs text-left border-collapse min-w-[960px]">
            <thead className="bg-slate-50 text-slate-600 font-semibold sticky top-0 z-10 border-b border-slate-200">
              <tr>
                <th className="w-10 px-3 py-2.5 text-center">
                  <input
                    type="checkbox"
                    checked={allFilteredSelected}
                    onChange={toggleSelectAllFiltered}
                    title="Chọn / bỏ chọn toàn bộ danh sách đang lọc"
                    className="rounded border-slate-300 text-emerald-600 focus:ring-emerald-500 cursor-pointer"
                  />
                </th>
                <th className="px-2.5 py-2.5 whitespace-nowrap">Mã NV</th>
                <th className="px-2.5 py-2.5 min-w-[180px]">Họ tên người lao động</th>
                <th className="px-2.5 py-2.5 min-w-[140px]">Phòng ban</th>
                <th className="px-2.5 py-2.5 text-right whitespace-nowrap">
                  Thực lĩnh đến {formatShortMonth(cutoffMonth)}
                </th>
                <th className="px-2.5 py-2.5 text-right whitespace-nowrap">Đã thanh toán</th>
                <th className="px-2.5 py-2.5 text-right whitespace-nowrap">Còn phải trả</th>
                <th className="px-3.5 py-2.5 text-right w-[195px] whitespace-nowrap">
                  Số tiền thanh toán (VNĐ)
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {filteredSummaries.length === 0 ? (
                <tr>
                  <td colSpan={8} className="px-6 py-10 text-center text-slate-400">
                    {employees.length === 0
                      ? 'Chưa có danh sách người lao động trong cơ sở dữ liệu.'
                      : 'Không tìm thấy người lao động phù hợp bộ lọc hiện tại.'}
                  </td>
                </tr>
              ) : (
                filteredSummaries.map(s => {
                  const isSelected = selectedIds.has(s.employee.id);
                  const isEdited = Object.prototype.hasOwnProperty.call(editedAmounts, s.employee.id);
                  const effectiveAmount = getEffectiveAmount(s);
                  const hasZeroWarning = isSelected && effectiveAmount <= 0;
                  const exceedsRemaining =
                    isSelected && effectiveAmount > Math.max(0, s.remainingUpToCutoff) + 100 && s.totalNetUpToCutoff >= 0;

                  return (
                    <tr
                      key={s.employee.id}
                      className={`transition-colors ${
                        isSelected ? 'bg-emerald-50/40 hover:bg-emerald-50/70' : 'hover:bg-slate-50/80'
                      }`}
                    >
                      <td className="px-3 py-2.5 text-center">
                        <input
                          type="checkbox"
                          checked={isSelected}
                          onChange={() => toggleSelectOne(s.employee.id)}
                          className="rounded border-slate-300 text-emerald-600 focus:ring-emerald-500 cursor-pointer"
                        />
                      </td>
                      <td className="px-2.5 py-2.5 font-mono font-bold text-slate-800 whitespace-nowrap">
                        {s.employee.employeeCode}
                      </td>
                      <td className="px-2.5 py-2.5">
                        <div className="font-semibold text-slate-900">{s.employee.fullName}</div>
                        <div className="text-[11px] font-mono text-slate-400 tabular-nums">
                          {s.employee.idCardNumber || 'Chưa có CCCD'}
                        </div>
                      </td>
                      <td className="px-2.5 py-2.5 text-slate-600" title={s.departmentPath}>
                        {s.departmentName}
                      </td>
                      <td className="px-2.5 py-2.5 text-right font-mono tabular-nums whitespace-nowrap">
                        <div className="font-semibold text-slate-900">
                          {formatVND(s.totalNetUpToCutoff)}
                        </div>
                        <div className="text-[10px] font-sans text-slate-400">
                          {s.monthCount > 0 ? `${s.monthCount} tháng · ${s.monthsLabel}` : s.monthsLabel}
                        </div>
                      </td>
                      <td className="px-2.5 py-2.5 text-right font-mono text-slate-600 tabular-nums whitespace-nowrap">
                        {formatVND(s.paidUpToCutoff)}
                      </td>
                      <td className="px-2.5 py-2.5 text-right font-mono font-bold tabular-nums whitespace-nowrap">
                        <span
                          className={
                            s.remainingUpToCutoff < -100
                              ? 'text-rose-700'
                              : s.remainingUpToCutoff <= 100
                              ? 'text-emerald-700'
                              : 'text-amber-700'
                          }
                        >
                          {formatVND(s.remainingUpToCutoff)}
                        </span>
                      </td>
                      <td className="px-3.5 py-2.5">
                        <div className="flex items-center justify-end gap-1.5">
                          {isEdited && (
                            <button
                              type="button"
                              onClick={() => handleResetRowAmount(s.employee.id)}
                              title={`Khôi phục về ${formatVND(getDefaultAmount(s))}`}
                              className="p-1 text-slate-400 hover:text-amber-700 rounded cursor-pointer shrink-0"
                            >
                              <RotateCcw className="w-3.5 h-3.5" />
                            </button>
                          )}
                          <input
                            type="text"
                            inputMode="numeric"
                            value={effectiveAmount > 0 ? formatThousandInput(effectiveAmount) : isEdited ? '0' : ''}
                            placeholder="0"
                            onChange={e => handleAmountChange(s.employee.id, e.target.value)}
                            className={`w-[140px] px-2.5 py-1.5 text-right font-mono font-bold tabular-nums border rounded-lg bg-white focus:outline-none focus:ring-2 ${
                              hasZeroWarning
                                ? 'border-amber-400 text-amber-800 focus:ring-amber-400'
                                : exceedsRemaining
                                ? 'border-rose-300 text-rose-800 focus:ring-rose-400'
                                : isSelected
                                ? 'border-emerald-400 text-slate-900 focus:ring-emerald-500'
                                : 'border-slate-300 text-slate-600 focus:ring-emerald-500'
                            }`}
                          />
                        </div>
                        {hasZeroWarning && (
                          <div className="text-[10px] text-amber-700 text-right mt-0.5">
                            Cần nhập số tiền &gt; 0
                          </div>
                        )}
                        {!hasZeroWarning && exceedsRemaining && s.paidUpToCutoff > 0 && (
                          <div className="text-[10px] text-rose-600 text-right mt-0.5">
                            Vượt số còn phải trả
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

        {/* Sticky Footer Summary */}
        <div className="px-5 py-3.5 bg-slate-50 border-t border-slate-200 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 shrink-0">
          <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-xs">
            <span className="text-slate-600">
              Đã chọn: <strong className="text-slate-900 tabular-nums">{selectedIds.size}</strong> / {employees.length} lao động
            </span>
            <span className="text-slate-300" aria-hidden="true">|</span>
            <span className="text-slate-600">
              Tổng thực lĩnh đã chọn:{' '}
              <strong className="font-mono text-slate-900 tabular-nums">{formatVND(selectedTotalNet)}</strong>
            </span>
            <span className="text-slate-300" aria-hidden="true">|</span>
            <span className="text-slate-700">
              Tổng tiền chi đợt này:{' '}
              <strong className="font-mono text-sm text-emerald-700 tabular-nums">
                {formatVND(selectedTotalPay)}
              </strong>
            </span>
          </div>

          <div className="flex items-center justify-end gap-2 shrink-0">
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-2 bg-white border border-slate-300 hover:bg-slate-100 text-slate-700 font-semibold rounded-lg cursor-pointer"
            >
              Hủy
            </button>
            <button
              type="submit"
              disabled={selectedIds.size === 0}
              className="px-4 py-2 bg-emerald-600 hover:bg-emerald-700 disabled:bg-slate-300 disabled:cursor-not-allowed text-white font-semibold rounded-lg cursor-pointer whitespace-nowrap"
            >
              Xác nhận chi lương ({selectedIds.size} NLĐ)
            </button>
          </div>
        </div>
      </form>
    </div>
  );
};
