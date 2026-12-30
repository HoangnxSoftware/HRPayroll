import React, { useMemo, useState } from 'react';
import { AlertCircle, AlertTriangle, CheckCircle2, History, X } from 'lucide-react';
import {
  Department,
  Employee,
  Position,
  SalaryCalculationBasis,
  WorkHistoryItem,
  WorkStatus
} from '../types';
import {
  findCandidatePeriodOverlaps,
  formatVND,
  normalizeToMonthKey,
  syncEmployeeWorkHistory
} from '../utils/payrollCalculator';
import { buildDepartmentHierarchy, getDepartmentOptionLabel } from '../utils/departmentHelper';
import { formatThousandInput, parseThousandInput } from './BulkDisbursementModal';

const getPrevMonthKey = (monthKey: string): string => {
  if (!/^\d{4}-\d{2}$/.test(monthKey)) return '';
  const [y, m] = monthKey.split('-').map(Number);
  const d = new Date(y, m - 2, 1);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
};

const WORK_STATUS_LABEL: Record<WorkStatus, string> = {
  active: 'Chính thức',
  probation: 'Thử việc',
  transferred: 'Điều chuyển',
  maternity: 'Nghỉ thai sản',
  resigned: 'Đã nghỉ việc'
};

interface BulkWorkHistoryModalProps {
  isOpen: boolean;
  selectedEmployees: Employee[];
  departments: Department[];
  positions: Position[];
  defaultMonthKey: string;
  onClose: () => void;
  onConfirm: (updatedEmployees: Employee[], summaryDetail: string) => void;
}

export const BulkWorkHistoryModal: React.FC<BulkWorkHistoryModalProps> = ({
  isOpen,
  selectedEmployees,
  departments,
  positions,
  defaultMonthKey,
  onClose,
  onConfirm
}) => {
  const [checkedIds, setCheckedIds] = useState<Set<string>>(
    () => new Set(selectedEmployees.map(e => e.id))
  );

  const [fromMonth, setFromMonth] = useState(
    /^\d{4}-\d{2}$/.test(defaultMonthKey) ? defaultMonthKey : new Date().toISOString().slice(0, 7)
  );
  const [toMonth, setToMonth] = useState('');
  const [isOngoing, setIsOngoing] = useState(true);
  const [autoClosePriorOngoing, setAutoClosePriorOngoing] = useState(true);

  const [keepDepartment, setKeepDepartment] = useState(true);
  const [departmentId, setDepartmentId] = useState(departments[0]?.id || '');

  const [keepPosition, setKeepPosition] = useState(true);
  const [positionId, setPositionId] = useState(positions[0]?.id || '');

  const [keepWorkStatus, setKeepWorkStatus] = useState(false);
  const [workStatus, setWorkStatus] = useState<WorkStatus>('active');
  const [transferLocation, setTransferLocation] = useState('');

  const [keepSalary, setKeepSalary] = useState(true);
  const [salaryBasis, setSalaryBasis] = useState<SalaryCalculationBasis>('monthly');
  const [baseSalaryInput, setBaseSalaryInput] = useState('10.000.000');
  const [salaryPercent, setSalaryPercent] = useState('100');
  const [hourlyRateInput, setHourlyRateInput] = useState('50.000');

  const [note, setNote] = useState('');
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [confirmOverlap, setConfirmOverlap] = useState(false);

  const depMap = useMemo(() => new Map(departments.map(d => [d.id, d.name])), [departments]);
  const posMap = useMemo(() => new Map(positions.map(p => [p.id, p.name])), [positions]);
  const departmentTree = useMemo(() => buildDepartmentHierarchy(departments), [departments]);

  const simulateHistoryForEmployee = (emp: Employee, fromKey: string): WorkHistoryItem[] => {
    const raw = emp.workHistory ? [...emp.workHistory] : [];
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

  const previewRows = useMemo(() => {
    const fromKey = normalizeToMonthKey(fromMonth) || fromMonth;
    const parsedBase = parseThousandInput(baseSalaryInput);
    const parsedHourly = parseThousandInput(hourlyRateInput);
    const parsedPct = Math.max(0, Math.min(200, Number(salaryPercent) || 100));

    return selectedEmployees.map(emp => {
      const simulatedBase = simulateHistoryForEmployee(emp, fromKey);
      const overlap = findCandidatePeriodOverlaps(
        simulatedBase,
        {
          id: null,
          fromMonth: fromKey,
          toMonth: isOngoing ? '' : toMonth,
          isOngoing
        },
        h => `${normalizeToMonthKey(h.fromMonth) || h.fromMonth} → ${h.toMonth ? (normalizeToMonthKey(h.toMonth) || h.toMonth) : 'Nay'}`
      );

      const effDeptId = keepDepartment ? emp.departmentId : (departmentId || emp.departmentId);
      const effPosId = keepPosition ? emp.positionId : (positionId || emp.positionId);
      const effStatus: WorkStatus = keepWorkStatus ? emp.workStatus : workStatus;
      const effBasis: SalaryCalculationBasis = keepSalary ? emp.salaryBasis : salaryBasis;
      const effBaseSalary = keepSalary ? emp.baseSalary : parsedBase;
      const effPercent = keepSalary ? (emp.salaryPercent ?? 100) : parsedPct;
      const effHourly = keepSalary ? (emp.hourlyRate || 0) : parsedHourly;

      return {
        emp,
        effDeptId,
        effPosId,
        effStatus,
        effBasis,
        effBaseSalary,
        effPercent,
        effHourly,
        overlap
      };
    });
  }, [
    selectedEmployees,
    fromMonth,
    toMonth,
    isOngoing,
    autoClosePriorOngoing,
    keepDepartment,
    departmentId,
    keepPosition,
    positionId,
    keepWorkStatus,
    workStatus,
    keepSalary,
    salaryBasis,
    baseSalaryInput,
    salaryPercent,
    hourlyRateInput
  ]);

  if (!isOpen) return null;

  const checkedRows = previewRows.filter(r => checkedIds.has(r.emp.id));
  const overlapRows = checkedRows.filter(r => r.overlap.hasOverlap);
  const allChecked = selectedEmployees.length > 0 && checkedRows.length === selectedEmployees.length;

  const toggleAll = () => {
    setErrorMsg(null);
    setConfirmOverlap(false);
    if (allChecked) setCheckedIds(new Set());
    else setCheckedIds(new Set(selectedEmployees.map(e => e.id)));
  };

  const toggleOne = (id: string) => {
    setErrorMsg(null);
    setConfirmOverlap(false);
    setCheckedIds(prev => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    setErrorMsg(null);

    const fromKey = normalizeToMonthKey(fromMonth);
    const toKey = isOngoing ? '' : normalizeToMonthKey(toMonth);

    if (checkedRows.length === 0) {
      setErrorMsg('Vui lòng chọn ít nhất 1 người lao động để áp dụng.');
      return;
    }
    if (!fromKey) {
      setErrorMsg('Vui lòng chọn tháng bắt đầu hợp lệ.');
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
    if (overlapRows.length > 0 && !confirmOverlap) {
      setErrorMsg(
        `Có ${overlapRows.length} người lao động bị trùng thời gian trong quá trình làm việc. Vui lòng tích xác nhận bên dưới hoặc điều chỉnh lại tháng áp dụng.`
      );
      return;
    }

    const nowTs = Date.now();
    const noteTrim = note.trim() || undefined;
    const transferTrim = transferLocation.trim() || undefined;

    const updatedEmployees: Employee[] = checkedRows.map((row, idx) => {
      const baseHistory = simulateHistoryForEmployee(row.emp, fromKey);
      const newItem: WorkHistoryItem = {
        id: `wh-${row.emp.id}-${nowTs}-${idx}`,
        fromMonth: fromKey,
        toMonth: isOngoing ? undefined : toKey,
        departmentId: row.effDeptId,
        positionId: row.effPosId,
        workStatus: row.effStatus,
        salaryBasis: row.effBasis,
        baseSalary: row.effBaseSalary,
        salaryPercent: row.effPercent,
        hourlyRate: row.effHourly,
        transferLocation: row.effStatus === 'transferred' ? (transferTrim || row.emp.transferLocation) : undefined,
        note: noteTrim
      };

      const nextHistory = [...baseHistory, newItem].sort((a, b) =>
        (a.fromMonth || '').localeCompare(b.fromMonth || '')
      );

      const autoSyncedHistory = syncEmployeeWorkHistory({
        ...row.emp,
        workHistory: nextHistory
      });

      if (isOngoing) {
        return {
          ...row.emp,
          departmentId: newItem.departmentId,
          positionId: newItem.positionId,
          workStatus: newItem.workStatus,
          salaryBasis: newItem.salaryBasis,
          baseSalary: newItem.baseSalary,
          salaryPercent: newItem.salaryPercent,
          hourlyRate: newItem.hourlyRate,
          transferLocation: newItem.transferLocation,
          workHistory: autoSyncedHistory
        };
      }

      return {
        ...row.emp,
        workHistory: autoSyncedHistory
      };
    });

    const periodLabel = `${fromKey} → ${isOngoing ? 'Đến nay' : toKey}`;
    onConfirm(
      updatedEmployees,
      `Giai đoạn: ${periodLabel} · ${updatedEmployees.length} NLĐ${noteTrim ? ` · ${noteTrim}` : ''}`
    );
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/60 backdrop-blur-xs p-3 sm:p-5">
      <form
        onSubmit={handleSubmit}
        className="bg-white rounded-2xl border border-slate-200 shadow-2xl w-full max-w-5xl max-h-[92vh] flex flex-col overflow-hidden text-xs"
      >
        {/* Header */}
        <div className="px-5 py-4 border-b border-slate-200 flex items-start justify-between gap-4 shrink-0">
          <div className="flex items-start gap-3">
            <div className="p-2 bg-emerald-50 text-emerald-700 rounded-xl shrink-0">
              <History className="w-5 h-5" />
            </div>
            <div>
              <h3 className="text-base font-bold text-slate-900">
                Tạo Quá Trình Làm Việc Hàng Loạt
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                Áp dụng giai đoạn công tác mới cho <strong>{checkedRows.length}</strong> / {selectedEmployees.length} người lao động đã chọn. Kiểm tra trùng thời gian trước khi lưu.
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

        {/* Form config */}
        <div className="px-5 py-4 bg-slate-50/70 border-b border-slate-200 space-y-3.5 shrink-0">
          {/* Row 1: Period */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3 items-end">
            <div>
              <label className="block font-semibold text-slate-700 mb-1">Từ tháng *</label>
              <input
                type="month"
                value={fromMonth}
                onChange={e => {
                  setFromMonth(e.target.value);
                  setConfirmOverlap(false);
                  setErrorMsg(null);
                }}
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white font-mono tabular-nums"
                required
              />
            </div>

            <div>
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
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white font-mono tabular-nums disabled:bg-slate-100 disabled:text-slate-400"
              />
            </div>

            <label className="inline-flex items-center gap-2 py-2 font-semibold text-slate-800 cursor-pointer">
              <input
                type="checkbox"
                checked={isOngoing}
                onChange={e => {
                  setIsOngoing(e.target.checked);
                  setConfirmOverlap(false);
                  setErrorMsg(null);
                }}
                className="rounded border-slate-300 text-emerald-600 focus:ring-emerald-500 cursor-pointer"
              />
              <span>Đang áp dụng đến nay</span>
            </label>

            <label className="inline-flex items-center gap-2 py-2 text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={autoClosePriorOngoing}
                onChange={e => {
                  setAutoClosePriorOngoing(e.target.checked);
                  setConfirmOverlap(false);
                  setErrorMsg(null);
                }}
                className="rounded border-slate-300 text-emerald-600 focus:ring-emerald-500 cursor-pointer"
              />
              <span>Tự đóng giai đoạn cũ &ldquo;Đến nay&rdquo;</span>
            </label>
          </div>

          {/* Row 2: Dept / Position / Status */}
          <div className="grid grid-cols-1 md:grid-cols-3 gap-3 pt-2.5 border-t border-slate-200/80">
            <div className="space-y-1">
              <div className="flex items-center justify-between gap-2">
                <label className="font-semibold text-slate-700">Phòng ban</label>
                <label className="inline-flex items-center gap-1 text-[11px] text-slate-600 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={keepDepartment}
                    onChange={e => setKeepDepartment(e.target.checked)}
                    className="rounded border-slate-300 text-emerald-600 cursor-pointer"
                  />
                  <span>Giữ hiện tại</span>
                </label>
              </div>
              <select
                value={departmentId}
                disabled={keepDepartment}
                onChange={e => setDepartmentId(e.target.value)}
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white disabled:bg-slate-100 disabled:text-slate-400"
              >
                {departmentTree.map(item => (
                  <option key={item.department.id} value={item.department.id}>
                    {getDepartmentOptionLabel(item)}
                  </option>
                ))}
              </select>
            </div>

            <div className="space-y-1">
              <div className="flex items-center justify-between gap-2">
                <label className="font-semibold text-slate-700">Chức vụ</label>
                <label className="inline-flex items-center gap-1 text-[11px] text-slate-600 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={keepPosition}
                    onChange={e => setKeepPosition(e.target.checked)}
                    className="rounded border-slate-300 text-emerald-600 cursor-pointer"
                  />
                  <span>Giữ hiện tại</span>
                </label>
              </div>
              <select
                value={positionId}
                disabled={keepPosition}
                onChange={e => setPositionId(e.target.value)}
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white disabled:bg-slate-100 disabled:text-slate-400"
              >
                {positions.map(p => (
                  <option key={p.id} value={p.id}>{p.name}</option>
                ))}
              </select>
            </div>

            <div className="space-y-1">
              <div className="flex items-center justify-between gap-2">
                <label className="font-semibold text-slate-700">Trạng thái làm việc</label>
                <label className="inline-flex items-center gap-1 text-[11px] text-slate-600 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={keepWorkStatus}
                    onChange={e => setKeepWorkStatus(e.target.checked)}
                    className="rounded border-slate-300 text-emerald-600 cursor-pointer"
                  />
                  <span>Giữ hiện tại</span>
                </label>
              </div>
              <select
                value={workStatus}
                disabled={keepWorkStatus}
                onChange={e => setWorkStatus(e.target.value as WorkStatus)}
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white disabled:bg-slate-100 disabled:text-slate-400"
              >
                <option value="active">Chính thức</option>
                <option value="probation">Thử việc</option>
                <option value="maternity">Nghỉ thai sản</option>
                <option value="transferred">Điều chuyển</option>
                <option value="resigned">Đã nghỉ việc</option>
              </select>
            </div>
          </div>

          {!keepWorkStatus && workStatus === 'transferred' && (
            <div>
              <label className="block font-semibold text-slate-700 mb-1">Đơn vị / Chi nhánh điều chuyển đến</label>
              <input
                type="text"
                value={transferLocation}
                onChange={e => setTransferLocation(e.target.value)}
                placeholder="VD: Chi nhánh miền Nam / Nhà máy 2..."
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white"
              />
            </div>
          )}

          {/* Row 3: Salary & Note */}
          <div className="grid grid-cols-1 md:grid-cols-12 gap-3 pt-2.5 border-t border-slate-200/80 items-end">
            <div className="md:col-span-3 space-y-1">
              <div className="flex items-center justify-between gap-2">
                <label className="font-semibold text-slate-700">Mức lương</label>
                <label className="inline-flex items-center gap-1 text-[11px] text-slate-600 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={keepSalary}
                    onChange={e => setKeepSalary(e.target.checked)}
                    className="rounded border-slate-300 text-emerald-600 cursor-pointer"
                  />
                  <span>Giữ từng người</span>
                </label>
              </div>
              <select
                value={salaryBasis}
                disabled={keepSalary}
                onChange={e => setSalaryBasis(e.target.value as SalaryCalculationBasis)}
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white disabled:bg-slate-100 disabled:text-slate-400"
              >
                <option value="monthly">Lương tháng</option>
                <option value="daily">Lương ngày</option>
                <option value="hourly">Lương giờ</option>
                <option value="percent">% Doanh thu / khoán</option>
                <option value="department">Theo bộ phận</option>
              </select>
            </div>

            <div className="md:col-span-3">
              <label className="block font-semibold text-slate-700 mb-1">
                {salaryBasis === 'hourly' ? 'Đơn giá giờ (VNĐ)' : 'Lương cơ bản (VNĐ)'}
              </label>
              <input
                type="text"
                inputMode="numeric"
                disabled={keepSalary}
                value={salaryBasis === 'hourly' ? hourlyRateInput : baseSalaryInput}
                onChange={e => {
                  const fmt = formatThousandInput(e.target.value);
                  if (salaryBasis === 'hourly') setHourlyRateInput(fmt);
                  else setBaseSalaryInput(fmt);
                }}
                placeholder="10.000.000"
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white font-mono font-bold text-right tabular-nums disabled:bg-slate-100 disabled:text-slate-400"
              />
            </div>

            <div className="md:col-span-2">
              <label className="block font-semibold text-slate-700 mb-1">% hưởng lương</label>
              <input
                type="number"
                min={0}
                max={200}
                disabled={keepSalary}
                value={salaryPercent}
                onChange={e => setSalaryPercent(e.target.value)}
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white font-mono text-right tabular-nums disabled:bg-slate-100 disabled:text-slate-400"
              />
            </div>

            <div className="md:col-span-4">
              <label className="block font-semibold text-slate-700 mb-1">Ghi chú / Số quyết định</label>
              <input
                type="text"
                value={note}
                onChange={e => setNote(e.target.value)}
                placeholder="VD: QĐ tiếp nhận chính thức / Điều chuyển..."
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white"
              />
            </div>
          </div>

          {overlapRows.length > 0 && (
            <div className="p-2.5 bg-amber-50 border border-amber-300 rounded-lg text-amber-950 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
              <div className="flex items-start gap-2">
                <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                <span>
                  Phát hiện <strong>{overlapRows.length}</strong> lao động bị trùng thời gian với giai đoạn đã có sẵn.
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

        {/* Preview table */}
        <div className="flex-1 overflow-auto min-h-[220px]">
          <table className="w-full text-xs text-left border-collapse min-w-[820px]">
            <thead className="bg-slate-50 text-slate-600 font-semibold sticky top-0 z-10 border-b border-slate-200">
              <tr>
                <th className="w-10 px-3 py-2.5 text-center">
                  <input
                    type="checkbox"
                    checked={allChecked}
                    onChange={toggleAll}
                    className="rounded border-slate-300 text-emerald-600 cursor-pointer"
                  />
                </th>
                <th className="px-2.5 py-2.5 whitespace-nowrap">Mã NV</th>
                <th className="px-2.5 py-2.5 min-w-[170px]">Họ và Tên</th>
                <th className="px-2.5 py-2.5">Phòng ban áp dụng</th>
                <th className="px-2.5 py-2.5">Chức vụ áp dụng</th>
                <th className="px-2.5 py-2.5">Trạng thái</th>
                <th className="px-2.5 py-2.5 text-right whitespace-nowrap">Lương áp dụng</th>
                <th className="px-3 py-2.5 whitespace-nowrap">Kiểm tra trùng</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {previewRows.map(row => {
                const isChecked = checkedIds.has(row.emp.id);
                return (
                  <tr
                    key={row.emp.id}
                    className={`transition-colors ${
                      !isChecked
                        ? 'opacity-50 bg-slate-50/40'
                        : row.overlap.hasOverlap
                        ? 'bg-amber-50/40 hover:bg-amber-50/70'
                        : 'hover:bg-slate-50/80'
                    }`}
                  >
                    <td className="px-3 py-2.5 text-center">
                      <input
                        type="checkbox"
                        checked={isChecked}
                        onChange={() => toggleOne(row.emp.id)}
                        className="rounded border-slate-300 text-emerald-600 cursor-pointer"
                      />
                    </td>
                    <td className="px-2.5 py-2.5 font-mono font-bold text-slate-800 whitespace-nowrap">
                      {row.emp.employeeCode}
                    </td>
                    <td className="px-2.5 py-2.5">
                      <div className="font-semibold text-slate-900">{row.emp.fullName}</div>
                      <div className="text-[10px] text-slate-400">
                        Hiện có {(row.emp.workHistory || []).length} giai đoạn
                      </div>
                    </td>
                    <td className="px-2.5 py-2.5 text-slate-700">{depMap.get(row.effDeptId) || '—'}</td>
                    <td className="px-2.5 py-2.5 text-slate-700">{posMap.get(row.effPosId) || '—'}</td>
                    <td className="px-2.5 py-2.5 font-semibold text-slate-800 whitespace-nowrap">
                      {WORK_STATUS_LABEL[row.effStatus]}
                    </td>
                    <td className="px-2.5 py-2.5 text-right font-mono font-semibold text-slate-900 tabular-nums whitespace-nowrap">
                      {row.effBasis === 'hourly'
                        ? `${formatVND(row.effHourly)}/h`
                        : formatVND(row.effBaseSalary)}
                      {row.effPercent !== 100 && (
                        <span className="ml-1 text-[10px] text-slate-500">({row.effPercent}%)</span>
                      )}
                    </td>
                    <td className="px-3 py-2.5 whitespace-nowrap">
                      {row.overlap.hasOverlap ? (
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
              })}
            </tbody>
          </table>
        </div>

        {/* Footer */}
        <div className="px-5 py-3.5 bg-slate-50 border-t border-slate-200 flex items-center justify-between gap-3 shrink-0">
          <div className="text-slate-600">
            Giai đoạn mới: <strong className="font-mono text-slate-900">{fromMonth || '—'}</strong> →{' '}
            <strong className="font-mono text-slate-900">{isOngoing ? 'Đến nay' : (toMonth || '—')}</strong>
            {isOngoing && <span className="ml-2 text-slate-500">(sẽ đồng bộ lên hồ sơ hiện tại của NLĐ)</span>}
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-2 bg-white border border-slate-300 hover:bg-slate-100 text-slate-700 font-semibold rounded-lg cursor-pointer"
            >
              Hủy
            </button>
            <button
              type="submit"
              disabled={checkedRows.length === 0}
              className="px-4 py-2 bg-emerald-600 hover:bg-emerald-700 disabled:bg-slate-300 disabled:cursor-not-allowed text-white font-semibold rounded-lg cursor-pointer"
            >
              Áp dụng cho {checkedRows.length} NLĐ
            </button>
          </div>
        </div>
      </form>
    </div>
  );
};
