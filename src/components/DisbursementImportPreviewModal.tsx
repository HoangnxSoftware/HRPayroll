import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  FileSpreadsheet,
  ShieldAlert,
  Upload,
  X,
  XCircle
} from 'lucide-react';
import { Department, Employee, SalaryDisbursement } from '../types';
import { ParsedDisbursementImportRow } from '../utils/excelHelper';
import { formatVND } from '../utils/payrollCalculator';

interface DisbursementImportPreviewModalProps {
  isOpen: boolean;
  fileName: string;
  initialRows: ParsedDisbursementImportRow[];
  employees: Employee[];
  departments: Department[];
  existingDisbursements: SalaryDisbursement[];
  getEmployeeMonthNet: (empId: string, monthKey: string) => number;
  getEmployeeRemainingDebt: (empId: string) => number;
  currentUsername?: string;
  onClose: () => void;
  onConfirmImport: (items: SalaryDisbursement[]) => void;
}

type PreviewFilterMode = 'all' | 'issues' | 'valid';

const isValidDateStr = (val: string) => /^\d{4}-\d{2}-\d{2}$/.test(val.trim());
const isValidMonthStr = (val: string) => /^\d{4}-(0[1-9]|1[0-2])$/.test(val.trim());

export const DisbursementImportPreviewModal: React.FC<DisbursementImportPreviewModalProps> = ({
  isOpen,
  fileName,
  initialRows,
  employees,
  departments,
  existingDisbursements,
  getEmployeeMonthNet,
  getEmployeeRemainingDebt,
  currentUsername,
  onClose,
  onConfirmImport
}) => {
  const [rows, setRows] = useState<ParsedDisbursementImportRow[]>(initialRows);
  const [filterMode, setFilterMode] = useState<PreviewFilterMode>('all');

  useEffect(() => {
    if (isOpen) {
      setRows(initialRows);
      setFilterMode('all');
    }
  }, [isOpen, initialRows]);

  const empMap = useMemo(() => new Map(employees.map(e => [e.id, e])), [employees]);
  const depMap = useMemo(() => new Map(departments.map(d => [d.id, d.name])), [departments]);

  // Phát hiện trùng lặp với các đợt chi đã lưu trong hệ thống
  const existingDuplicateKeys = useMemo(() => {
    const set = new Set<string>();
    existingDisbursements.forEach(d => {
      const key = `${d.employeeId}|${d.paymentDate}|${d.payrollMonth || ''}|${d.paidAmount}`;
      set.add(key);
    });
    return set;
  }, [existingDisbursements]);

  const validatedRows = useMemo(() => {
    // Đếm trùng lặp trong cùng file Excel
    const fileKeyCounts = new Map<string, number>();
    // Cộng dồn tiền chi dự kiến theo nhân viên để phát hiện chi vượt công nợ
    const plannedPaidByEmp = new Map<string, number>();

    rows.forEach(r => {
      if (!r.selected) return;
      if (r.matchedEmployeeId && r.paidAmount > 0) {
        const key = `${r.matchedEmployeeId}|${r.paymentDate}|${r.payrollMonth}|${r.paidAmount}`;
        fileKeyCounts.set(key, (fileKeyCounts.get(key) || 0) + 1);
        plannedPaidByEmp.set(
          r.matchedEmployeeId,
          (plannedPaidByEmp.get(r.matchedEmployeeId) || 0) + r.paidAmount
        );
      }
    });

    return rows.map((row, index) => {
      const errors: string[] = [];
      const warnings: string[] = [];

      const matchedEmp = row.matchedEmployeeId ? empMap.get(row.matchedEmployeeId) : undefined;
      const byCodeEmp = row.matchedByCodeId ? empMap.get(row.matchedByCodeId) : undefined;
      const byCccdEmp = row.matchedByCccdId ? empMap.get(row.matchedByCccdId) : undefined;

      // 1. Kiểm tra định danh người lao động (chặn chi sai người)
      if (!matchedEmp) {
        if (!row.employeeCodeFromExcel && !row.idCardNumberFromExcel) {
          errors.push('Thiếu cả Mã NV và Số CCCD để đối chiếu lao động');
        } else {
          errors.push('Không tìm thấy nhân viên khớp Mã NV / Số CCCD trong hệ thống');
        }
      } else {
        if (row.matchConflict) {
          errors.push(
            `Xung đột danh tính: Mã NV khớp ${byCodeEmp?.fullName || row.employeeCodeFromExcel}, nhưng CCCD khớp ${byCccdEmp?.fullName || row.idCardNumberFromExcel}`
          );
        }
        if (row.nameMismatch) {
          warnings.push(
            `Tên Excel "${row.fullNameFromExcel}" khác hồ sơ "${matchedEmp.fullName}"`
          );
        }
        if (row.departmentMismatch) {
          const sysDep = depMap.get(matchedEmp.departmentId) || 'Chưa phân phòng';
          warnings.push(
            `Phòng ban Excel "${row.departmentFromExcel}" khác hồ sơ "${sysDep}"`
          );
        }
      }

      // 2. Kiểm tra ngày chi lương & kỳ lương
      if (!row.paymentDate || !isValidDateStr(row.paymentDate)) {
        errors.push('Ngày chi lương không hợp lệ (cần YYYY-MM-DD)');
      }
      if (!isValidMonthStr(row.payrollMonth)) {
        errors.push('Kỳ lương không hợp lệ (cần YYYY-MM)');
      } else if (row.payrollMonthMissing) {
        warnings.push(`File không có cột Kỳ lương, đang tạm gán ${row.payrollMonth}`);
      }

      // 3. Kiểm tra số tiền chi
      if (!row.paidAmount || row.paidAmount <= 0) {
        errors.push('Số tiền thanh toán phải lớn hơn 0 đ');
      }

      // 4. Đối chiếu lương thực lĩnh và công nợ còn lại
      const sysMonthNet = matchedEmp && isValidMonthStr(row.payrollMonth)
        ? getEmployeeMonthNet(matchedEmp.id, row.payrollMonth)
        : 0;
      const currentRemainDebt = matchedEmp ? getEmployeeRemainingDebt(matchedEmp.id) : 0;
      const plannedForEmp = matchedEmp ? (plannedPaidByEmp.get(matchedEmp.id) || 0) : 0;
      const projectedRemainAfterAll = currentRemainDebt - plannedForEmp;

      if (matchedEmp && row.excelNetSalary !== undefined && Math.abs(row.excelNetSalary - sysMonthNet) > 1000) {
        warnings.push(
          `Thực lĩnh Excel (${formatVND(row.excelNetSalary)}) lệch hệ thống kỳ ${row.payrollMonth} (${formatVND(sysMonthNet)})`
        );
      }

      if (matchedEmp && row.selected && row.paidAmount > 0 && projectedRemainAfterAll < -1000) {
        warnings.push(
          `Tổng chi vượt công nợ còn phải trả (${formatVND(Math.abs(projectedRemainAfterAll))})`
        );
      }

      // 5. Cảnh báo trùng lặp
      if (matchedEmp && row.paidAmount > 0) {
        const dupKey = `${matchedEmp.id}|${row.paymentDate}|${row.payrollMonth}|${row.paidAmount}`;
        if (existingDuplicateKeys.has(dupKey)) {
          warnings.push('Trùng với bản ghi chi lương đã có trong hệ thống');
        }
        if ((fileKeyCounts.get(dupKey) || 0) > 1) {
          warnings.push('Trùng dòng chi lương ngay trong file Excel này');
        }
      }

      return {
        index,
        row,
        matchedEmp,
        sysMonthNet,
        currentRemainDebt,
        projectedRemainAfterRow: currentRemainDebt - (row.selected ? row.paidAmount : 0),
        errors,
        warnings,
        hasError: errors.length > 0,
        hasWarning: warnings.length > 0
      };
    });
  }, [rows, empMap, depMap, existingDuplicateKeys, getEmployeeMonthNet, getEmployeeRemainingDebt]);

  if (!isOpen) return null;

  const totalCount = validatedRows.length;
  const selectedList = validatedRows.filter(v => v.row.selected);
  const selectedWithErrors = selectedList.filter(v => v.hasError);
  const allErrorCount = validatedRows.filter(v => v.hasError).length;
  const warningOnlyCount = validatedRows.filter(v => !v.hasError && v.hasWarning).length;
  const cleanValidCount = validatedRows.filter(v => !v.hasError && !v.hasWarning).length;
  const selectedTotalPaid = selectedList.reduce((s, v) => s + (v.row.paidAmount || 0), 0);

  const displayedRows = validatedRows.filter(v => {
    if (filterMode === 'issues') return v.hasError || v.hasWarning;
    if (filterMode === 'valid') return !v.hasError;
    return true;
  });

  const handleSelectEmployeeOverride = (rowIdx: number, empId: string) => {
    const emp = empMap.get(empId);
    setRows(prev =>
      prev.map((r, i) => {
        if (i !== rowIdx) return r;
        if (!emp) {
          return {
            ...r,
            matchedEmployeeId: '',
            matchConflict: false,
            nameMismatch: false,
            departmentMismatch: false
          };
        }
        return {
          ...r,
          matchedEmployeeId: emp.id,
          matchedByCodeId: emp.id,
          matchedByCccdId: emp.id,
          matchConflict: false,
          nameMismatch: false,
          departmentMismatch: false
        };
      })
    );
  };

  const handleUpdateField = <K extends keyof ParsedDisbursementImportRow>(
    rowIdx: number,
    field: K,
    value: ParsedDisbursementImportRow[K]
  ) => {
    setRows(prev =>
      prev.map((r, i) => {
        if (i !== rowIdx) return r;
        const next: ParsedDisbursementImportRow = { ...r, [field]: value };
        if (field === 'payrollMonth') next.payrollMonthMissing = false;
        return next;
      })
    );
  };

  const handleToggleAllDisplayed = (checked: boolean) => {
    const idxSet = new Set(displayedRows.map(d => d.index));
    setRows(prev => prev.map((r, i) => (idxSet.has(i) ? { ...r, selected: checked } : r)));
  };

  const handleUncheckErrorRows = () => {
    const errIdxSet = new Set(validatedRows.filter(v => v.hasError).map(v => v.index));
    setRows(prev => prev.map((r, i) => (errIdxSet.has(i) ? { ...r, selected: false } : r)));
  };

  const handleConfirm = () => {
    if (selectedList.length === 0 || selectedWithErrors.length > 0) return;
    const nowIso = new Date().toISOString();
    const items: SalaryDisbursement[] = selectedList.map((v, idx) => {
      const emp = v.matchedEmp!;
      return {
        id: `disb-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
        paymentDate: v.row.paymentDate.trim(),
        payrollMonth: v.row.payrollMonth.trim(),
        employeeId: emp.id,
        employeeCode: emp.employeeCode,
        idCardNumber: emp.idCardNumber || '',
        fullName: emp.fullName,
        departmentId: emp.departmentId,
        paidAmount: Math.round(v.row.paidAmount),
        paymentMethod: v.row.paymentMethod,
        referenceCode: v.row.referenceCode || undefined,
        note: v.row.note || undefined,
        createdAt: nowIso,
        createdBy: currentUsername || undefined
      };
    });
    onConfirmImport(items);
  };

  const allDisplayedSelected =
    displayedRows.length > 0 && displayedRows.every(d => d.row.selected);

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/60 backdrop-blur-xs p-3 sm:p-5">
      <div className="bg-white rounded-2xl border border-slate-200 shadow-2xl w-full max-w-[1400px] max-h-[92vh] flex flex-col overflow-hidden">
        {/* Header */}
        <div className="px-6 py-4 border-b border-slate-200 flex items-start justify-between gap-4 bg-white">
          <div className="flex items-start gap-3">
            <div className="p-2 bg-emerald-50 text-emerald-700 rounded-xl border border-emerald-200 shrink-0">
              <FileSpreadsheet className="w-5 h-5" />
            </div>
            <div>
              <h3 className="text-base font-bold text-slate-900">
                Kiểm Tra Thông Tin Trước Khi Nhập Bảng Chi Lương
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                Tệp nguồn: <span className="font-medium text-slate-700">{fileName}</span>
                <span className="mx-1.5" aria-hidden="true">·</span>
                Đối chiếu Mã NV, Số CCCD, Họ tên, Phòng ban và công nợ trước khi ghi sổ
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-400 hover:text-slate-700 hover:bg-slate-100 rounded-lg transition-colors cursor-pointer"
            title="Đóng"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Summary & Filter Bar */}
        <div className="px-6 py-3.5 border-b border-slate-200 bg-slate-50/70 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3 text-xs">
          <div className="flex flex-wrap items-center gap-x-5 gap-y-1.5">
            <div className="text-slate-600">
              Tổng dòng: <span className="font-bold text-slate-900 tabular-nums">{totalCount}</span>
            </div>
            <div className="text-emerald-700">
              Hợp lệ: <span className="font-bold tabular-nums">{cleanValidCount}</span>
            </div>
            <div className="text-amber-700">
              Cảnh báo: <span className="font-bold tabular-nums">{warningOnlyCount}</span>
            </div>
            <div className={allErrorCount > 0 ? 'text-rose-700 font-semibold' : 'text-slate-500'}>
              Lỗi chặn nhập: <span className="font-bold tabular-nums">{allErrorCount}</span>
            </div>
            <div className="text-slate-700">
              Tổng tiền sẽ chi:{' '}
              <span className="font-mono font-bold text-emerald-800 tabular-nums">
                {formatVND(selectedTotalPaid)}
              </span>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <div className="flex items-center gap-1 p-1 bg-slate-200/70 rounded-lg">
              <button
                type="button"
                onClick={() => setFilterMode('all')}
                className={`px-3 py-1 rounded-md font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  filterMode === 'all' ? 'bg-white text-slate-900 shadow-2xs' : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Tất cả ({totalCount})
              </button>
              <button
                type="button"
                onClick={() => setFilterMode('issues')}
                className={`px-3 py-1 rounded-md font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  filterMode === 'issues' ? 'bg-white text-rose-700 shadow-2xs' : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Cần kiểm tra ({allErrorCount + warningOnlyCount})
              </button>
              <button
                type="button"
                onClick={() => setFilterMode('valid')}
                className={`px-3 py-1 rounded-md font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  filterMode === 'valid' ? 'bg-white text-emerald-700 shadow-2xs' : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Đủ điều kiện ({totalCount - allErrorCount})
              </button>
            </div>

            {selectedWithErrors.length > 0 && (
              <button
                type="button"
                onClick={handleUncheckErrorRows}
                className="px-3 py-1.5 bg-white border border-rose-300 text-rose-700 hover:bg-rose-50 font-semibold rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                Bỏ chọn dòng lỗi ({selectedWithErrors.length})
              </button>
            )}
          </div>
        </div>

        {/* Table */}
        <div className="flex-1 overflow-auto">
          <table className="w-full text-xs text-left border-collapse min-w-[1160px]">
            <thead className="bg-slate-100 text-slate-700 font-semibold border-b border-slate-200 sticky top-0 z-10">
              <tr>
                <th className="w-10 px-3 py-2.5 text-center">
                  <input
                    type="checkbox"
                    checked={allDisplayedSelected}
                    onChange={e => handleToggleAllDisplayed(e.target.checked)}
                    className="w-4 h-4 text-emerald-600 rounded border-slate-300 cursor-pointer"
                  />
                </th>
                <th className="px-2.5 py-2.5 whitespace-nowrap">Dòng / KQ</th>
                <th className="px-2.5 py-2.5 whitespace-nowrap">Ngày chi lương</th>
                <th className="px-2.5 py-2.5 whitespace-nowrap">Kỳ lương</th>
                <th className="px-2.5 py-2.5 min-w-[230px]">Đối chiếu nhân viên (Excel → Hệ thống)</th>
                <th className="px-2.5 py-2.5 whitespace-nowrap">Phòng ban</th>
                <th className="px-2.5 py-2.5 text-right whitespace-nowrap">Thực lĩnh kỳ</th>
                <th className="px-2.5 py-2.5 text-right whitespace-nowrap">Số tiền chi</th>
                <th className="px-2.5 py-2.5 text-right whitespace-nowrap">Còn nợ sau chi</th>
                <th className="px-2.5 py-2.5 min-w-[240px]">Chi tiết kiểm tra</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {displayedRows.length === 0 ? (
                <tr>
                  <td colSpan={10} className="px-6 py-10 text-center text-slate-400">
                    Không có dòng nào phù hợp bộ lọc hiện tại.
                  </td>
                </tr>
              ) : (
                displayedRows.map(({ index, row, matchedEmp, sysMonthNet, currentRemainDebt, projectedRemainAfterRow, errors, warnings, hasError, hasWarning }) => {
                  const sysDepName = matchedEmp ? depMap.get(matchedEmp.departmentId) || '—' : '';
                  const rowBg = !row.selected
                    ? 'bg-slate-50/70 opacity-60'
                    : hasError
                    ? 'bg-rose-50/60'
                    : hasWarning
                    ? 'bg-amber-50/40'
                    : 'bg-white hover:bg-slate-50';

                  return (
                    <tr key={`${row.rowIndex}-${index}`} className={`${rowBg} transition-colors`}>
                      <td className="px-3 py-2.5 text-center align-top">
                        <input
                          type="checkbox"
                          checked={row.selected}
                          onChange={e => handleUpdateField(index, 'selected', e.target.checked)}
                          className="w-4 h-4 text-emerald-600 rounded border-slate-300 cursor-pointer mt-1"
                        />
                      </td>
                      <td className="px-2.5 py-2.5 align-top whitespace-nowrap">
                        <div className="font-mono text-slate-500 text-[11px] tabular-nums">#{row.rowIndex}</div>
                        <div className="mt-0.5 flex items-center gap-1 font-semibold">
                          {hasError ? (
                            <>
                              <XCircle className="w-3.5 h-3.5 text-rose-600 shrink-0" />
                              <span className="text-rose-700">Lỗi</span>
                            </>
                          ) : hasWarning ? (
                            <>
                              <AlertTriangle className="w-3.5 h-3.5 text-amber-600 shrink-0" />
                              <span className="text-amber-700">Lưu ý</span>
                            </>
                          ) : (
                            <>
                              <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                              <span className="text-emerald-700">Khớp</span>
                            </>
                          )}
                        </div>
                      </td>
                      <td className="px-2.5 py-2.5 align-top">
                        <input
                          type="date"
                          value={row.paymentDate}
                          onChange={e => handleUpdateField(index, 'paymentDate', e.target.value)}
                          className={`px-2 py-1 border rounded-md text-xs font-mono tabular-nums bg-white ${
                            !isValidDateStr(row.paymentDate) ? 'border-rose-400 bg-rose-50' : 'border-slate-300'
                          }`}
                        />
                        {!isValidDateStr(row.paymentDate) && row.rawPaymentDate && (
                          <div className="text-[10px] text-rose-700 mt-0.5">Excel: {row.rawPaymentDate}</div>
                        )}
                      </td>
                      <td className="px-2.5 py-2.5 align-top">
                        <input
                          type="month"
                          value={row.payrollMonth}
                          onChange={e => handleUpdateField(index, 'payrollMonth', e.target.value)}
                          className={`px-2 py-1 border rounded-md text-xs font-mono tabular-nums bg-white ${
                            !isValidMonthStr(row.payrollMonth) ? 'border-rose-400 bg-rose-50' : 'border-slate-300'
                          }`}
                        />
                      </td>
                      <td className="px-2.5 py-2.5 align-top space-y-1">
                        <div className="text-[11px] text-slate-500">
                          Excel: <span className="font-mono font-semibold text-slate-800">{row.employeeCodeFromExcel || '—'}</span>
                          <span className="mx-1" aria-hidden="true">·</span>
                          <span className="font-mono">{row.idCardNumberFromExcel || 'Thiếu CCCD'}</span>
                          <span className="mx-1" aria-hidden="true">·</span>
                          <span className="font-medium text-slate-700">{row.fullNameFromExcel || '—'}</span>
                        </div>
                        <select
                          value={row.matchedEmployeeId}
                          onChange={e => handleSelectEmployeeOverride(index, e.target.value)}
                          className={`w-full px-2 py-1 border rounded-md text-xs bg-white font-medium ${
                            !matchedEmp || row.matchConflict
                              ? 'border-rose-400 text-rose-900 bg-rose-50'
                              : row.nameMismatch
                              ? 'border-amber-400 text-amber-950'
                              : 'border-slate-300 text-slate-900'
                          }`}
                        >
                          <option value="">-- Chọn nhân viên đúng trong hệ thống --</option>
                          {employees.map(emp => (
                            <option key={emp.id} value={emp.id}>
                              {emp.employeeCode} · {emp.fullName} ({emp.idCardNumber || 'Chưa có CCCD'})
                            </option>
                          ))}
                        </select>
                      </td>
                      <td className="px-2.5 py-2.5 align-top">
                        <div className="text-slate-800 font-medium">{sysDepName || '—'}</div>
                        {row.departmentFromExcel && row.departmentMismatch && (
                          <div className="text-[10px] text-amber-700 mt-0.5">
                            Excel: {row.departmentFromExcel}
                          </div>
                        )}
                      </td>
                      <td className="px-2.5 py-2.5 align-top text-right font-mono tabular-nums whitespace-nowrap">
                        <div className="text-slate-800 font-medium">{matchedEmp ? formatVND(sysMonthNet) : '—'}</div>
                        {matchedEmp && (
                          <div className="text-[10px] text-slate-500 mt-0.5">
                            Nợ hiện tại: {formatVND(currentRemainDebt)}
                          </div>
                        )}
                      </td>
                      <td className="px-2.5 py-2.5 align-top text-right">
                        <input
                          type="text"
                          inputMode="numeric"
                          value={row.paidAmount > 0 ? row.paidAmount.toLocaleString('vi-VN') : ''}
                          onChange={e => {
                            const num = Number(e.target.value.replace(/[^\d]/g, '')) || 0;
                            handleUpdateField(index, 'paidAmount', num);
                          }}
                          className={`w-28 px-2 py-1 border rounded-md text-right font-mono font-bold tabular-nums bg-white ${
                            row.paidAmount <= 0 ? 'border-rose-400 bg-rose-50 text-rose-800' : 'border-slate-300 text-slate-900'
                          }`}
                        />
                        <div className="text-[10px] text-slate-500 mt-0.5">
                          {row.paymentMethod === 'cash' ? 'Tiền mặt' : 'Chuyển khoản'}
                          {row.referenceCode ? ` · ${row.referenceCode}` : ''}
                        </div>
                      </td>
                      <td className="px-2.5 py-2.5 align-top text-right font-mono font-semibold tabular-nums whitespace-nowrap">
                        {matchedEmp ? (
                          <span className={projectedRemainAfterRow < 0 ? 'text-rose-700' : projectedRemainAfterRow === 0 ? 'text-emerald-700' : 'text-slate-800'}>
                            {formatVND(projectedRemainAfterRow)}
                          </span>
                        ) : (
                          '—'
                        )}
                      </td>
                      <td className="px-2.5 py-2.5 align-top space-y-1 text-[11px]">
                        {errors.map((err, i) => (
                          <div key={`e-${i}`} className="text-rose-700 font-medium leading-snug">
                            • {err}
                          </div>
                        ))}
                        {warnings.map((warn, i) => (
                          <div key={`w-${i}`} className="text-amber-700 leading-snug">
                            • {warn}
                          </div>
                        ))}
                        {!hasError && !hasWarning && (
                          <div className="text-emerald-700">Đúng thông tin lao động và số tiền</div>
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
        <div className="px-6 py-3.5 border-t border-slate-200 bg-slate-50 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
          <div className="text-xs flex items-center gap-2">
            {selectedWithErrors.length > 0 ? (
              <>
                <ShieldAlert className="w-4 h-4 text-rose-600 shrink-0" />
                <span className="text-rose-700 font-medium">
                  Còn {selectedWithErrors.length} dòng lỗi đang được chọn. Hãy sửa hoặc bỏ chọn trước khi xác nhận nhập.
                </span>
              </>
            ) : (
              <span className="text-slate-600">
                Đã chọn <strong className="text-slate-900 tabular-nums">{selectedList.length}</strong> dòng chi lương · Tổng tiền{' '}
                <strong className="font-mono text-emerald-800 tabular-nums">{formatVND(selectedTotalPaid)}</strong>
              </span>
            )}
          </div>

          <div className="flex items-center justify-end gap-2">
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              Hủy bỏ
            </button>
            <button
              type="button"
              onClick={handleConfirm}
              disabled={selectedList.length === 0 || selectedWithErrors.length > 0}
              className="flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-emerald-600 hover:bg-emerald-700 disabled:bg-slate-300 disabled:cursor-not-allowed rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Upload className="w-4 h-4" />
              <span>Xác nhận nhập {selectedList.length} dòng chi lương</span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
