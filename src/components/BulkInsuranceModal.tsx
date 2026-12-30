import React, { useMemo, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  Search,
  ShieldCheck,
  UserX,
  X
} from 'lucide-react';
import {
  Department,
  Employee,
  InsuranceRecord,
  InsuranceSalaryHistory
} from '../types';
import {
  findCandidatePeriodOverlaps,
  formatVND,
  normalizeToMonthKey
} from '../utils/payrollCalculator';
import {
  buildDepartmentHierarchy,
  getDepartmentDescendantIdSet,
  getDepartmentOptionLabel
} from '../utils/departmentHelper';
import { formatThousandInput, parseThousandInput } from './BulkDisbursementModal';

const getPrevMonthKey = (monthKey: string): string => {
  if (!/^\d{4}-\d{2}$/.test(monthKey)) return '';
  const [y, m] = monthKey.split('-').map(Number);
  const d = new Date(y, m - 2, 1);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
};

type SalarySourceMode = 'keep' | 'base_salary' | 'fixed';

interface BulkInsuranceModalProps {
  isOpen: boolean;
  employees: Employee[];
  insurances: InsuranceRecord[];
  departments: Department[];
  initialSelectedIds?: string[];
  defaultMonthKey: string;
  onClose: () => void;
  onConfirm: (updatedRecords: InsuranceRecord[], summaryDetail: string) => void;
}

export const BulkInsuranceModal: React.FC<BulkInsuranceModalProps> = ({
  isOpen,
  employees,
  insurances,
  departments,
  initialSelectedIds,
  defaultMonthKey,
  onClose,
  onConfirm
}) => {
  const [selectedIds, setSelectedIds] = useState<Set<string>>(() => {
    if (initialSelectedIds && initialSelectedIds.length > 0) {
      return new Set(initialSelectedIds);
    }
    const activeIds = employees.filter(e => e.workStatus !== 'resigned').map(e => e.id);
    return new Set(activeIds);
  });

  // Action 1: Participation status & start date
  const [applyParticipation, setApplyParticipation] = useState(true);
  const [isParticipating, setIsParticipating] = useState(true);
  const [applyStartDate, setApplyStartDate] = useState(false);
  const [startDate, setStartDate] = useState(
    /^\d{4}-\d{2}$/.test(defaultMonthKey) ? defaultMonthKey : new Date().toISOString().slice(0, 7)
  );

  // Action 2: Create insurance history period
  const [applyHistoryPeriod, setApplyHistoryPeriod] = useState(true);
  const [fromMonth, setFromMonth] = useState(
    /^\d{4}-\d{2}$/.test(defaultMonthKey) ? defaultMonthKey : new Date().toISOString().slice(0, 7)
  );
  const [toMonth, setToMonth] = useState('');
  const [isOngoing, setIsOngoing] = useState(true);
  const [autoClosePriorOngoing, setAutoClosePriorOngoing] = useState(true);
  const [salaryMode, setSalaryMode] = useState<SalarySourceMode>('keep');
  const [fixedSalaryInput, setFixedSalaryInput] = useState('5.500.000');
  const [note, setNote] = useState('');

  // List filters
  const [searchTerm, setSearchTerm] = useState('');
  const [filterDepartment, setFilterDepartment] = useState('all');
  const [filterStatus, setFilterStatus] = useState<'all' | 'active' | 'resigned' | 'participating' | 'not_participating'>('all');
  const [showOnlySelected, setShowOnlySelected] = useState(false);

  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [confirmOverlap, setConfirmOverlap] = useState(false);

  const depMap = useMemo(() => new Map(departments.map(d => [d.id, d.name])), [departments]);
  const insByEmpId = useMemo(
    () => new Map(insurances.map(i => [i.employeeId, i])),
    [insurances]
  );
  const departmentTree = useMemo(() => buildDepartmentHierarchy(departments), [departments]);
  const filterDeptIdSet = useMemo(
    () => (filterDepartment === 'all' ? null : getDepartmentDescendantIdSet(departments, filterDepartment)),
    [departments, filterDepartment]
  );

  const getOrCreateBaseIns = (emp: Employee): InsuranceRecord => {
    const existing = insByEmpId.get(emp.id);
    if (existing) return existing;
    return {
      id: `ins-${emp.id}`,
      employeeId: emp.id,
      isParticipating: true,
      insuranceSalary: emp.baseSalary || 0,
      startDate: '',
      history: [],
      note: ''
    };
  };

  const simulateHistory = (ins: InsuranceRecord, fromKey: string): InsuranceSalaryHistory[] => {
    const raw = ins.history ? [...ins.history] : [];
    if (!autoClosePriorOngoing || !/^\d{4}-\d{2}$/.test(fromKey)) return raw;
    const prevEnd = getPrevMonthKey(fromKey);
    return raw.map(h => {
      const hFrom = normalizeToMonthKey(h.fromMonth);
      if (!h.toMonth && hFrom && hFrom < fromKey) {
        return { ...h, toMonth: prevEnd };
      }
      return h;
    });
  };

  const rows = useMemo(() => {
    const fromKey = normalizeToMonthKey(fromMonth) || fromMonth;
    const fixedAmt = parseThousandInput(fixedSalaryInput);

    return employees.map(emp => {
      const ins = getOrCreateBaseIns(emp);
      const currentSalary = ins.insuranceSalary || emp.baseSalary || 0;
      const targetSalary =
        salaryMode === 'fixed'
          ? fixedAmt
          : salaryMode === 'base_salary'
          ? (emp.baseSalary || 0)
          : currentSalary;

      const simulated = simulateHistory(ins, fromKey);
      const overlap = applyHistoryPeriod
        ? findCandidatePeriodOverlaps(
            simulated,
            {
              id: null,
              fromMonth: fromKey,
              toMonth: isOngoing ? '' : toMonth,
              isOngoing
            },
            h => `${normalizeToMonthKey(h.fromMonth) || h.fromMonth} → ${h.toMonth ? (normalizeToMonthKey(h.toMonth) || h.toMonth) : 'Nay'}`
          )
        : { hasOverlap: false, conflicts: [], summaryMessage: '' };

      return {
        emp,
        ins,
        currentSalary,
        targetSalary,
        overlap
      };
    });
  }, [
    employees,
    insByEmpId,
    fromMonth,
    toMonth,
    isOngoing,
    autoClosePriorOngoing,
    applyHistoryPeriod,
    salaryMode,
    fixedSalaryInput
  ]);

  if (!isOpen) return null;

  const filteredRows = rows.filter(r => {
    if (showOnlySelected && !selectedIds.has(r.emp.id)) return false;
    if (filterDeptIdSet && !filterDeptIdSet.has(r.emp.departmentId)) return false;
    if (filterStatus === 'active' && r.emp.workStatus === 'resigned') return false;
    if (filterStatus === 'resigned' && r.emp.workStatus !== 'resigned') return false;
    if (filterStatus === 'participating' && !r.ins.isParticipating) return false;
    if (filterStatus === 'not_participating' && r.ins.isParticipating) return false;
    const q = searchTerm.trim().toLowerCase();
    if (q) {
      const hit =
        r.emp.fullName.toLowerCase().includes(q) ||
        r.emp.employeeCode.toLowerCase().includes(q) ||
        (r.emp.idCardNumber || '').toLowerCase().includes(q);
      if (!hit) return false;
    }
    return true;
  });

  const allFilteredSelected =
    filteredRows.length > 0 && filteredRows.every(r => selectedIds.has(r.emp.id));

  const selectedRows = rows.filter(r => selectedIds.has(r.emp.id));
  const overlapSelectedRows = selectedRows.filter(r => r.overlap.hasOverlap);

  const toggleSelectOne = (empId: string) => {
    setErrorMsg(null);
    setConfirmOverlap(false);
    setSelectedIds(prev => {
      const next = new Set(prev);
      if (next.has(empId)) next.delete(empId);
      else next.add(empId);
      return next;
    });
  };

  const toggleSelectAllFiltered = () => {
    setErrorMsg(null);
    setConfirmOverlap(false);
    setSelectedIds(prev => {
      const next = new Set(prev);
      if (allFilteredSelected) {
        filteredRows.forEach(r => next.delete(r.emp.id));
      } else {
        filteredRows.forEach(r => next.add(r.emp.id));
      }
      return next;
    });
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    setErrorMsg(null);

    if (selectedRows.length === 0) {
      setErrorMsg('Vui lòng chọn ít nhất 1 người lao động để áp dụng.');
      return;
    }
    if (!applyParticipation && !applyStartDate && !applyHistoryPeriod) {
      setErrorMsg('Vui lòng bật ít nhất một thiết lập (Trạng thái tham gia, Tháng bắt đầu, hoặc Quá trình tham gia BHXH).');
      return;
    }

    const fromKey = normalizeToMonthKey(fromMonth);
    const toKey = isOngoing ? '' : normalizeToMonthKey(toMonth);

    if (applyStartDate && !normalizeToMonthKey(startDate)) {
      setErrorMsg('Vui lòng chọn tháng bắt đầu đóng BHXH hợp lệ.');
      return;
    }

    if (applyHistoryPeriod) {
      if (!fromKey) {
        setErrorMsg('Vui lòng chọn tháng bắt đầu quá trình BHXH hợp lệ.');
        return;
      }
      if (!isOngoing && !toKey) {
        setErrorMsg('Vui lòng chọn tháng kết thúc hoặc tích "Đang áp dụng đến nay".');
        return;
      }
      if (toKey && toKey < fromKey) {
        setErrorMsg('Tháng kết thúc phải lớn hơn hoặc bằng tháng bắt đầu.');
        return;
      }
      if (overlapSelectedRows.length > 0 && !confirmOverlap) {
        setErrorMsg(
          `Có ${overlapSelectedRows.length} người lao động bị trùng thời gian trong quá trình đóng BHXH. Vui lòng tích xác nhận hoặc điều chỉnh lại tháng áp dụng.`
        );
        return;
      }
    }

    const nowTs = Date.now();
    const noteTrim = note.trim();
    const startKeyVal = applyStartDate ? normalizeToMonthKey(startDate) : '';

    const updatedRecords: InsuranceRecord[] = selectedRows.map((row, idx) => {
      let nextHistory = row.ins.history ? [...row.ins.history] : [];
      let nextSalary = row.ins.insuranceSalary;
      let nextStartDate = startKeyVal || row.ins.startDate || '';

      if (applyHistoryPeriod && fromKey) {
        const baseHist = simulateHistory(row.ins, fromKey);
        const newPeriod: InsuranceSalaryHistory = {
          id: `h-${row.emp.id}-${nowTs}-${idx}`,
          fromMonth: fromKey,
          toMonth: isOngoing ? '' : toKey,
          salary: row.targetSalary,
          note: noteTrim || undefined
        };
        nextHistory = [...baseHist, newPeriod].sort((a, b) =>
          (a.fromMonth || '').localeCompare(b.fromMonth || '')
        );

        if (isOngoing) {
          nextSalary = row.targetSalary;
        }
        const earliest = normalizeToMonthKey(nextHistory[0]?.fromMonth);
        if (!nextStartDate || (earliest && earliest < nextStartDate)) {
          nextStartDate = earliest;
        }
      }

      return {
        ...row.ins,
        isParticipating: applyParticipation ? isParticipating : row.ins.isParticipating,
        insuranceSalary: nextSalary,
        startDate: nextStartDate || undefined,
        history: nextHistory,
        note: noteTrim && !applyHistoryPeriod ? noteTrim : row.ins.note
      };
    });

    const parts: string[] = [];
    if (applyParticipation) parts.push(isParticipating ? 'Tham gia BHXH' : 'Ngừng tham gia BHXH');
    if (applyStartDate && startKeyVal) parts.push(`Bắt đầu: ${startKeyVal}`);
    if (applyHistoryPeriod && fromKey) {
      parts.push(`Quá trình: ${fromKey} → ${isOngoing ? 'Đến nay' : toKey}`);
    }
    onConfirm(updatedRecords, `${parts.join(' · ')} (${updatedRecords.length} NLĐ)`);
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/60 backdrop-blur-xs p-3 sm:p-5">
      <form
        onSubmit={handleSubmit}
        className="bg-white rounded-2xl border border-slate-200 shadow-2xl w-full max-w-6xl max-h-[92vh] flex flex-col overflow-hidden text-xs"
      >
        {/* Header */}
        <div className="px-5 py-4 border-b border-slate-200 flex items-start justify-between gap-4 shrink-0">
          <div className="flex items-start gap-3">
            <div className="p-2 bg-purple-50 text-purple-700 rounded-xl shrink-0">
              <ShieldCheck className="w-5 h-5" />
            </div>
            <div>
              <h3 className="text-base font-bold text-slate-900">
                Thiết Lập Trạng Thái & Tạo Quá Trình BHXH Hàng Loạt
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                Chọn người lao động cần thiết lập trạng thái tham gia BHXH và/hoặc tạo giai đoạn quá trình đóng bảo hiểm mới.
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-400 hover:text-slate-700 hover:bg-slate-100 rounded-lg cursor-pointer"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Batch Configuration */}
        <div className="px-5 py-3.5 bg-slate-50/70 border-b border-slate-200 space-y-3 shrink-0">
          {/* Action 1: Participation status */}
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-3 items-center">
            <div className="lg:col-span-5 flex flex-wrap items-center gap-3">
              <label className="inline-flex items-center gap-2 font-bold text-slate-800 cursor-pointer whitespace-nowrap">
                <input
                  type="checkbox"
                  checked={applyParticipation}
                  onChange={e => setApplyParticipation(e.target.checked)}
                  className="rounded border-slate-300 text-purple-600 focus:ring-purple-500 cursor-pointer"
                />
                <span>1. Trạng thái tham gia:</span>
              </label>

              <div className={`inline-flex items-center gap-1 p-0.5 rounded-lg bg-slate-200/70 ${!applyParticipation ? 'opacity-50 pointer-events-none' : ''}`}>
                <button
                  type="button"
                  onClick={() => setIsParticipating(true)}
                  className={`px-2.5 py-1 rounded-md font-semibold transition-colors cursor-pointer whitespace-nowrap ${
                    isParticipating ? 'bg-emerald-600 text-white' : 'text-slate-700 hover:text-slate-900'
                  }`}
                >
                  Tham gia
                </button>
                <button
                  type="button"
                  onClick={() => setIsParticipating(false)}
                  className={`px-2.5 py-1 rounded-md font-semibold transition-colors cursor-pointer whitespace-nowrap ${
                    !isParticipating ? 'bg-rose-600 text-white' : 'text-slate-700 hover:text-slate-900'
                  }`}
                >
                  Không tham gia
                </button>
              </div>
            </div>

            <div className="lg:col-span-7 flex flex-wrap items-center gap-2.5">
              <label className="inline-flex items-center gap-2 font-semibold text-slate-700 cursor-pointer whitespace-nowrap">
                <input
                  type="checkbox"
                  checked={applyStartDate}
                  onChange={e => setApplyStartDate(e.target.checked)}
                  className="rounded border-slate-300 text-purple-600 focus:ring-purple-500 cursor-pointer"
                />
                <span>Cập nhật tháng bắt đầu đóng:</span>
              </label>
              <input
                type="month"
                value={startDate}
                disabled={!applyStartDate}
                onChange={e => setStartDate(e.target.value)}
                className="px-2.5 py-1 border border-slate-300 rounded-lg bg-white font-mono tabular-nums disabled:bg-slate-100 disabled:text-slate-400"
              />
            </div>
          </div>

          {/* Action 2: History period */}
          <div className="pt-2.5 border-t border-slate-200/80 space-y-2.5">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <label className="inline-flex items-center gap-2 font-bold text-slate-800 cursor-pointer">
                <input
                  type="checkbox"
                  checked={applyHistoryPeriod}
                  onChange={e => {
                    setApplyHistoryPeriod(e.target.checked);
                    setConfirmOverlap(false);
                    setErrorMsg(null);
                  }}
                  className="rounded border-slate-300 text-purple-600 focus:ring-purple-500 cursor-pointer"
                />
                <span>2. Tạo giai đoạn quá trình đóng BHXH mới</span>
              </label>

              {applyHistoryPeriod && (
                <label className="inline-flex items-center gap-1.5 text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={autoClosePriorOngoing}
                    onChange={e => {
                      setAutoClosePriorOngoing(e.target.checked);
                      setConfirmOverlap(false);
                    }}
                    className="rounded border-slate-300 text-purple-600 cursor-pointer"
                  />
                  <span>Tự đóng giai đoạn cũ đang để &ldquo;Đến nay&rdquo;</span>
                </label>
              )}
            </div>

            {applyHistoryPeriod && (
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-12 gap-2.5 items-end">
                <div className="lg:col-span-2">
                  <label className="block font-semibold text-slate-700 mb-1">Từ tháng *</label>
                  <input
                    type="month"
                    value={fromMonth}
                    onChange={e => {
                      setFromMonth(e.target.value);
                      setConfirmOverlap(false);
                      setErrorMsg(null);
                    }}
                    className="w-full px-2 py-1.5 border border-slate-300 rounded-lg bg-white font-mono tabular-nums"
                  />
                </div>

                <div className="lg:col-span-2">
                  <label className="block font-semibold text-slate-700 mb-1">Đến tháng</label>
                  <input
                    type="month"
                    value={toMonth}
                    disabled={isOngoing}
                    onChange={e => {
                      setToMonth(e.target.value);
                      setConfirmOverlap(false);
                      setErrorMsg(null);
                    }}
                    className="w-full px-2 py-1.5 border border-slate-300 rounded-lg bg-white font-mono tabular-nums disabled:bg-slate-100 disabled:text-slate-400"
                  />
                </div>

                <div className="lg:col-span-2 pb-1.5">
                  <label className="inline-flex items-center gap-1.5 font-semibold text-slate-700 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={isOngoing}
                      onChange={e => {
                        setIsOngoing(e.target.checked);
                        setConfirmOverlap(false);
                      }}
                      className="rounded border-slate-300 text-purple-600 cursor-pointer"
                    />
                    <span>Đến nay</span>
                  </label>
                </div>

                <div className="lg:col-span-3">
                  <label className="block font-semibold text-slate-700 mb-1">Mức lương đóng BHXH</label>
                  <select
                    value={salaryMode}
                    onChange={e => setSalaryMode(e.target.value as SalarySourceMode)}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white"
                  >
                    <option value="keep">Giữ lương đóng hiện tại</option>
                    <option value="base_salary">Lấy theo lương cơ bản NV</option>
                    <option value="fixed">Áp dụng mức lương chung</option>
                  </select>
                </div>

                {salaryMode === 'fixed' ? (
                  <div className="lg:col-span-3">
                    <label className="block font-semibold text-slate-700 mb-1">Mức lương chung (VNĐ)</label>
                    <input
                      type="text"
                      inputMode="numeric"
                      value={fixedSalaryInput}
                      onChange={e => setFixedSalaryInput(formatThousandInput(e.target.value))}
                      placeholder="5.500.000"
                      className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white font-mono font-bold text-right tabular-nums"
                    />
                  </div>
                ) : (
                  <div className="lg:col-span-3">
                    <label className="block font-semibold text-slate-700 mb-1">Ghi chú / Lý do</label>
                    <input
                      type="text"
                      value={note}
                      onChange={e => setNote(e.target.value)}
                      placeholder="VD: Tăng lương tối thiểu vùng..."
                      className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white"
                    />
                  </div>
                )}

                {salaryMode === 'fixed' && (
                  <div className="lg:col-span-12">
                    <input
                      type="text"
                      value={note}
                      onChange={e => setNote(e.target.value)}
                      placeholder="Ghi chú / Lý do điều chỉnh (VD: Tăng lương tối thiểu vùng 2026...)"
                      className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white"
                    />
                  </div>
                )}
              </div>
            )}
          </div>

          {/* Search & filters */}
          <div className="flex flex-wrap items-center justify-between gap-2 pt-2.5 border-t border-slate-200/80">
            <div className="flex flex-wrap items-center gap-2 flex-1">
              <div className="relative min-w-[190px] flex-1 max-w-xs">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-2" />
                <input
                  type="text"
                  value={searchTerm}
                  onChange={e => setSearchTerm(e.target.value)}
                  placeholder="Tìm Mã NV, CCCD, Họ tên..."
                  className="w-full pl-8 pr-2.5 py-1.5 border border-slate-300 rounded-lg bg-white focus:ring-2 focus:ring-purple-500 focus:outline-none"
                />
              </div>

              <select
                value={filterDepartment}
                onChange={e => setFilterDepartment(e.target.value)}
                className="px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white max-w-[220px]"
              >
                <option value="all">Tất cả phòng ban</option>
                {departmentTree.map(item => (
                  <option key={item.department.id} value={item.department.id}>
                    {getDepartmentOptionLabel(item)}
                  </option>
                ))}
              </select>

              <select
                value={filterStatus}
                onChange={e => setFilterStatus(e.target.value as typeof filterStatus)}
                className="px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white"
              >
                <option value="all">Mọi trạng thái</option>
                <option value="active">Đang làm việc</option>
                <option value="resigned">Đã nghỉ việc</option>
                <option value="participating">Đang tham gia BHXH</option>
                <option value="not_participating">Chưa tham gia BHXH</option>
              </select>

              <label className="inline-flex items-center gap-1.5 font-medium text-slate-700 cursor-pointer whitespace-nowrap px-1">
                <input
                  type="checkbox"
                  checked={showOnlySelected}
                  onChange={e => setShowOnlySelected(e.target.checked)}
                  className="rounded border-slate-300 text-purple-600 cursor-pointer"
                />
                <span>Chỉ hiện đã chọn ({selectedIds.size})</span>
              </label>
            </div>

            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => {
                  setConfirmOverlap(false);
                  setSelectedIds(new Set(filteredRows.filter(r => r.emp.workStatus !== 'resigned').map(r => r.emp.id)));
                }}
                className="px-2.5 py-1.5 bg-white border border-slate-300 hover:bg-slate-100 text-slate-700 font-semibold rounded-lg whitespace-nowrap cursor-pointer"
              >
                Chọn đang làm việc
              </button>
              <button
                type="button"
                onClick={() => {
                  setConfirmOverlap(false);
                  setSelectedIds(new Set());
                }}
                className="px-2.5 py-1.5 bg-white border border-slate-300 hover:bg-slate-100 text-slate-600 font-semibold rounded-lg whitespace-nowrap cursor-pointer"
              >
                Bỏ chọn
              </button>
            </div>
          </div>

          {applyHistoryPeriod && overlapSelectedRows.length > 0 && (
            <div className="p-2.5 bg-amber-50 border border-amber-300 rounded-lg text-amber-950 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
              <div className="flex items-start gap-2">
                <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                <span>
                  Phát hiện <strong>{overlapSelectedRows.length}</strong> lao động bị trùng thời gian trong quá trình đóng BHXH.
                </span>
              </div>
              <label className="inline-flex items-center gap-1.5 font-semibold cursor-pointer whitespace-nowrap">
                <input
                  type="checkbox"
                  checked={confirmOverlap}
                  onChange={e => {
                    setConfirmOverlap(e.target.checked);
                    setErrorMsg(null);
                  }}
                  className="rounded border-amber-400 text-amber-600 cursor-pointer"
                />
                <span>Vẫn lưu dù bị trùng</span>
              </label>
            </div>
          )}

          {errorMsg && (
            <div className="p-2.5 bg-rose-50 border border-rose-200 rounded-lg text-rose-800 font-medium flex items-center gap-2">
              <AlertCircle className="w-4 h-4 text-rose-600 shrink-0" />
              <span>{errorMsg}</span>
            </div>
          )}
        </div>

        {/* Employee selection & preview table */}
        <div className="flex-1 overflow-auto min-h-[240px]">
          <table className="w-full text-xs text-left border-collapse min-w-[900px]">
            <thead className="bg-slate-50 text-slate-600 font-semibold sticky top-0 z-10 border-b border-slate-200">
              <tr>
                <th className="w-10 px-3 py-2.5 text-center">
                  <input
                    type="checkbox"
                    checked={allFilteredSelected}
                    onChange={toggleSelectAllFiltered}
                    className="rounded border-slate-300 text-purple-600 cursor-pointer"
                  />
                </th>
                <th className="px-2.5 py-2.5 whitespace-nowrap">Mã NV</th>
                <th className="px-2.5 py-2.5 min-w-[180px]">Họ và Tên</th>
                <th className="px-2.5 py-2.5">Phòng ban</th>
                <th className="px-2.5 py-2.5 text-center whitespace-nowrap">Trạng thái BHXH</th>
                <th className="px-2.5 py-2.5 text-right whitespace-nowrap">Lương đóng hiện tại</th>
                <th className="px-2.5 py-2.5 text-right whitespace-nowrap">Lương đóng áp dụng</th>
                <th className="px-3 py-2.5 whitespace-nowrap">Kiểm tra trùng</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {filteredRows.length === 0 ? (
                <tr>
                  <td colSpan={8} className="px-6 py-10 text-center text-slate-400">
                    Không có người lao động phù hợp bộ lọc hiện tại.
                  </td>
                </tr>
              ) : (
                filteredRows.map(row => {
                  const isSelected = selectedIds.has(row.emp.id);
                  const isResigned = row.emp.workStatus === 'resigned';
                  return (
                    <tr
                      key={row.emp.id}
                      className={`transition-colors ${
                        isSelected
                          ? row.overlap.hasOverlap
                            ? 'bg-amber-50/40 hover:bg-amber-50/70'
                            : 'bg-purple-50/35 hover:bg-purple-50/60'
                          : isResigned
                          ? 'bg-rose-50/25 hover:bg-rose-50/50'
                          : 'hover:bg-slate-50/80'
                      }`}
                    >
                      <td className="px-3 py-2.5 text-center">
                        <input
                          type="checkbox"
                          checked={isSelected}
                          onChange={() => toggleSelectOne(row.emp.id)}
                          className="rounded border-slate-300 text-purple-600 cursor-pointer"
                        />
                      </td>
                      <td className="px-2.5 py-2.5 font-mono font-bold text-slate-800 whitespace-nowrap">
                        {row.emp.employeeCode}
                      </td>
                      <td className="px-2.5 py-2.5">
                        <div className={`font-semibold ${isResigned ? 'text-slate-600' : 'text-slate-900'}`}>
                          {row.emp.fullName}
                        </div>
                        <div className="flex items-center gap-1.5 mt-0.5 flex-wrap">
                          <span className="text-[10px] font-mono text-slate-400">
                            {row.emp.idCardNumber || 'Chưa có CCCD'} · {(row.ins.history || []).length} giai đoạn
                          </span>
                          {isResigned && (
                            <span className="inline-flex items-center gap-0.5 px-1.5 py-0.2 rounded bg-rose-100 text-rose-800 font-bold text-[9px]">
                              <UserX className="w-2.5 h-2.5" />
                              Đã nghỉ việc
                            </span>
                          )}
                        </div>
                      </td>
                      <td className="px-2.5 py-2.5 text-slate-600">{depMap.get(row.emp.departmentId) || '—'}</td>
                      <td className="px-2.5 py-2.5 text-center whitespace-nowrap">
                        <span className={`font-semibold ${row.ins.isParticipating ? 'text-emerald-700' : 'text-slate-500'}`}>
                          {row.ins.isParticipating ? 'Tham gia' : 'Không'}
                        </span>
                        {applyParticipation && isSelected && isParticipating !== row.ins.isParticipating && (
                          <span className="ml-1 text-[10px] font-bold text-purple-700">
                            → {isParticipating ? 'Tham gia' : 'Ngừng'}
                          </span>
                        )}
                      </td>
                      <td className="px-2.5 py-2.5 text-right font-mono text-slate-600 tabular-nums whitespace-nowrap">
                        {formatVND(row.currentSalary)}
                      </td>
                      <td className="px-2.5 py-2.5 text-right font-mono font-bold text-slate-900 tabular-nums whitespace-nowrap">
                        {applyHistoryPeriod ? formatVND(row.targetSalary) : '—'}
                      </td>
                      <td className="px-3 py-2.5 whitespace-nowrap">
                        {!applyHistoryPeriod ? (
                          <span className="text-slate-400">—</span>
                        ) : row.overlap.hasOverlap ? (
                          <span
                            className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-amber-100 text-amber-900 font-semibold text-[11px]"
                            title={row.overlap.summaryMessage}
                          >
                            <AlertTriangle className="w-3 h-3 text-amber-700 shrink-0" />
                            Trùng thời gian
                          </span>
                        ) : (
                          <span className="inline-flex items-center gap-1 text-emerald-700 font-semibold text-[11px]">
                            <CheckCircle2 className="w-3 h-3 shrink-0" />
                            Hợp lệ
                          </span>
                        )}
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>

        {/* Footer */}
        <div className="px-5 py-3.5 bg-slate-50 border-t border-slate-200 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 shrink-0">
          <div className="text-slate-600">
            Đã chọn <strong className="text-slate-900 tabular-nums">{selectedIds.size}</strong> / {employees.length} người lao động
            {applyParticipation && (
              <span className="ml-2">
                · Thiết lập: <strong className={isParticipating ? 'text-emerald-700' : 'text-rose-700'}>{isParticipating ? 'Tham gia BHXH' : 'Không tham gia'}</strong>
              </span>
            )}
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
              className="px-4 py-2 bg-purple-600 hover:bg-purple-700 disabled:bg-slate-300 disabled:cursor-not-allowed text-white font-semibold rounded-lg cursor-pointer"
            >
              Áp dụng cho {selectedIds.size} NLĐ
            </button>
          </div>
        </div>
      </form>
    </div>
  );
};
