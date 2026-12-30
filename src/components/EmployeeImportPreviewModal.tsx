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
import { Department, Employee, Position, SalaryCalculationBasis, WorkStatus } from '../types';
import { ParsedEmployeeImportRow } from '../utils/excelHelper';
import { formatVND } from '../utils/payrollCalculator';
import { buildDepartmentHierarchy, getDepartmentOptionLabel } from '../utils/departmentHelper';

interface EmployeeImportPreviewModalProps {
  isOpen: boolean;
  fileName: string;
  initialRows: ParsedEmployeeImportRow[];
  existingEmployees: Employee[];
  departments: Department[];
  positions: Position[];
  onClose: () => void;
  onConfirmImport: (validEmployees: Partial<Employee>[]) => void;
}

type PreviewFilterMode = 'all' | 'issues' | 'valid';

export const EmployeeImportPreviewModal: React.FC<EmployeeImportPreviewModalProps> = ({
  isOpen,
  fileName,
  initialRows,
  existingEmployees,
  departments,
  positions,
  onClose,
  onConfirmImport
}) => {
  const [rows, setRows] = useState<ParsedEmployeeImportRow[]>(initialRows);
  const [filterMode, setFilterMode] = useState<PreviewFilterMode>('all');

  useEffect(() => {
    if (isOpen) {
      setRows(initialRows);
      setFilterMode('all');
    }
  }, [isOpen, initialRows]);

  const existingCccdSet = useMemo(() => {
    const set = new Set<string>();
    existingEmployees.forEach(e => {
      const c = (e.idCardNumber || '').trim();
      if (c) set.add(c);
    });
    return set;
  }, [existingEmployees]);

  const existingCodeSet = useMemo(() => {
    const set = new Set<string>();
    existingEmployees.forEach(e => {
      const code = (e.employeeCode || '').trim().toLowerCase();
      if (code) set.add(code);
    });
    return set;
  }, [existingEmployees]);

  const validatedRows = useMemo(() => {
    const fileCccdCounts = new Map<string, number>();
    const fileCodeCounts = new Map<string, number>();

    rows.forEach(r => {
      if (!r.selected) return;
      const cccd = (r.data.idCardNumber || '').trim();
      if (cccd) fileCccdCounts.set(cccd, (fileCccdCounts.get(cccd) || 0) + 1);
      const code = (r.data.employeeCode || '').trim().toLowerCase();
      if (code) fileCodeCounts.set(code, (fileCodeCounts.get(code) || 0) + 1);
    });

    const depIdSet = new Set(departments.map(d => d.id));
    const posIdSet = new Set(positions.map(p => p.id));

    return rows.map((row, index) => {
      const errors: string[] = [];
      const warnings: string[] = [];
      const cccd = (row.data.idCardNumber || '').trim();
      const fullName = (row.data.fullName || '').trim();
      const empCode = (row.data.employeeCode || '').trim();

      if (!cccd) {
        errors.push('Thiếu Số CCCD (Bắt buộc)');
      } else if (!/^\d{9,12}$/.test(cccd)) {
        warnings.push('Số CCCD nên gồm 9–12 chữ số');
      }

      if (!fullName) {
        errors.push('Thiếu Họ và Tên');
      }

      if (!row.data.departmentId || !depIdSet.has(row.data.departmentId)) {
        errors.push('Chưa khớp Phòng ban');
      }

      if (!row.data.positionId || !posIdSet.has(row.data.positionId)) {
        errors.push('Chưa khớp Chức vụ');
      }

      if (cccd && existingCccdSet.has(cccd)) {
        warnings.push('Trùng CCCD với nhân sự đã có');
      }
      if (cccd && (fileCccdCounts.get(cccd) || 0) > 1) {
        warnings.push('Trùng CCCD trong file Excel');
      }
      if (empCode && (existingCodeSet.has(empCode.toLowerCase()) || (fileCodeCounts.get(empCode.toLowerCase()) || 0) > 1)) {
        warnings.push('Trùng Mã NV');
      }

      if (!row.matchStatus.genderMatched && row.rawValues.gender) {
        warnings.push(`Giới tính Excel "${row.rawValues.gender}" chưa chuẩn`);
      }
      if (!row.matchStatus.workStatusMatched && row.rawValues.workStatus) {
        warnings.push(`Trạng thái Excel "${row.rawValues.workStatus}" chưa chuẩn`);
      }
      if (!row.matchStatus.salaryBasisMatched && row.rawValues.salaryBasis) {
        warnings.push(`Hình thức lương Excel "${row.rawValues.salaryBasis}" chưa chuẩn`);
      }

      return {
        index,
        row,
        errors,
        warnings,
        hasError: errors.length > 0,
        hasWarning: warnings.length > 0
      };
    });
  }, [rows, departments, positions, existingCccdSet, existingCodeSet]);

  if (!isOpen) return null;

  const totalCount = validatedRows.length;
  const selectedList = validatedRows.filter(v => v.row.selected);
  const selectedWithErrors = selectedList.filter(v => v.hasError);
  const allErrorRowsCount = validatedRows.filter(v => v.hasError).length;
  const warningOnlyCount = validatedRows.filter(v => !v.hasError && v.hasWarning).length;
  const cleanValidCount = validatedRows.filter(v => !v.hasError && !v.hasWarning).length;
  const missingCccdSelectedCount = selectedList.filter(v => !(v.row.data.idCardNumber || '').trim()).length;

  const displayedRows = validatedRows.filter(v => {
    if (filterMode === 'issues') return v.hasError || v.hasWarning;
    if (filterMode === 'valid') return !v.hasError;
    return true;
  });

  const updateRowField = <K extends keyof Employee>(
    rowIdx: number,
    field: K,
    value: Employee[K],
    clearMatchFlag?: keyof ParsedEmployeeImportRow['matchStatus']
  ) => {
    setRows(prev =>
      prev.map((r, i) => {
        if (i !== rowIdx) return r;
        const nextData: Partial<Employee> = {
          ...r.data,
          [field]: value
        };
        if (field === 'idCardNumber' && (!r.data.taxId || r.data.taxId === r.data.idCardNumber)) {
          nextData.taxId = String(value || '').trim();
        }
        return {
          ...r,
          data: nextData,
          matchStatus: clearMatchFlag
            ? { ...r.matchStatus, [clearMatchFlag]: true }
            : r.matchStatus
        };
      })
    );
  };

  const toggleRowSelect = (rowIdx: number) => {
    setRows(prev => prev.map((r, i) => (i === rowIdx ? { ...r, selected: !r.selected } : r)));
  };

  const toggleSelectAllDisplayed = () => {
    if (displayedRows.length === 0) return;
    const displayedIndices = new Set(displayedRows.map(v => v.index));
    const allSelected = displayedRows.every(v => v.row.selected);
    setRows(prev =>
      prev.map((r, i) => (displayedIndices.has(i) ? { ...r, selected: !allSelected } : r))
    );
  };

  const deselectErrorRows = () => {
    const errorIndices = new Set(validatedRows.filter(v => v.hasError).map(v => v.index));
    setRows(prev => prev.map((r, i) => (errorIndices.has(i) ? { ...r, selected: false } : r)));
  };

  const canConfirm = selectedList.length > 0 && selectedWithErrors.length === 0;

  const handleConfirm = () => {
    if (!canConfirm) return;
    const payload = selectedList.map(v => ({
      ...v.row.data,
      idCardNumber: (v.row.data.idCardNumber || '').trim(),
      fullName: (v.row.data.fullName || '').trim().toLocaleUpperCase('vi-VN')
    }));
    onConfirmImport(payload);
  };

  return (
    <div className="fixed inset-0 z-[75] flex items-center justify-center bg-slate-900/70 backdrop-blur-xs p-3 sm:p-5">
      <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-full max-w-[95vw] xl:max-w-7xl max-h-[92vh] flex flex-col overflow-hidden text-xs">
        {/* Header */}
        <div className="bg-slate-900 text-white px-5 py-4 flex items-center justify-between gap-4 shrink-0">
          <div className="flex items-center gap-3 min-w-0">
            <div className="p-2.5 bg-emerald-500/20 text-emerald-400 rounded-xl shrink-0">
              <FileSpreadsheet className="w-5 h-5" />
            </div>
            <div className="min-w-0">
              <h3 className="text-base font-bold text-white truncate">
                Kiểm Tra Thông Tin Người Lao Động Trước Khi Nhập Excel
              </h3>
              <p className="text-[11px] text-slate-300 truncate mt-0.5">
                Tệp đã đọc: <strong className="text-emerald-300">{fileName}</strong> • Vui lòng kiểm tra và chỉnh sửa trực tiếp nếu có sai lệch trước khi xác nhận tải lên
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-400 hover:text-white hover:bg-slate-800 rounded-lg transition-colors cursor-pointer shrink-0"
            title="Đóng"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Summary & Filter Bar */}
        <div className="px-5 py-3.5 bg-slate-50 border-b border-slate-200 space-y-3 shrink-0">
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5">
            <div className="bg-white p-2.5 rounded-xl border border-slate-200 flex items-center justify-between">
              <span className="text-slate-600 font-medium">Tổng số dòng đọc:</span>
              <span className="text-sm font-black text-slate-900">{totalCount}</span>
            </div>
            <div className="bg-emerald-50 p-2.5 rounded-xl border border-emerald-200 flex items-center justify-between">
              <span className="text-emerald-800 font-semibold">Đã chọn hợp lệ:</span>
              <span className="text-sm font-black text-emerald-700">
                {selectedList.length - selectedWithErrors.length} / {selectedList.length}
              </span>
            </div>
            <div className={`p-2.5 rounded-xl border flex items-center justify-between ${
              allErrorRowsCount > 0 ? 'bg-rose-50 border-rose-300 text-rose-900' : 'bg-white border-slate-200 text-slate-500'
            }`}>
              <span className="font-semibold">Lỗi bắt buộc (Thiếu CCCD/Tên/DM):</span>
              <span className="text-sm font-black">{allErrorRowsCount}</span>
            </div>
            <div className={`p-2.5 rounded-xl border flex items-center justify-between ${
              warningOnlyCount > 0 ? 'bg-amber-50 border-amber-300 text-amber-900' : 'bg-white border-slate-200 text-slate-500'
            }`}>
              <span className="font-semibold">Cảnh báo (Trùng / Chuẩn hóa):</span>
              <span className="text-sm font-black">{warningOnlyCount}</span>
            </div>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-2.5">
            <div className="flex flex-wrap items-center gap-1.5">
              <button
                type="button"
                onClick={() => setFilterMode('all')}
                className={`px-3 py-1.5 rounded-lg font-bold transition-colors cursor-pointer ${
                  filterMode === 'all'
                    ? 'bg-slate-900 text-white'
                    : 'bg-white text-slate-700 border border-slate-300 hover:bg-slate-100'
                }`}
              >
                Tất cả ({totalCount})
              </button>
              <button
                type="button"
                onClick={() => setFilterMode('issues')}
                className={`px-3 py-1.5 rounded-lg font-bold transition-colors cursor-pointer ${
                  filterMode === 'issues'
                    ? 'bg-rose-600 text-white'
                    : 'bg-white text-rose-700 border border-rose-200 hover:bg-rose-50'
                }`}
              >
                Lỗi & Cảnh báo ({allErrorRowsCount + warningOnlyCount})
              </button>
              <button
                type="button"
                onClick={() => setFilterMode('valid')}
                className={`px-3 py-1.5 rounded-lg font-bold transition-colors cursor-pointer ${
                  filterMode === 'valid'
                    ? 'bg-emerald-600 text-white'
                    : 'bg-white text-emerald-700 border border-emerald-200 hover:bg-emerald-50'
                }`}
              >
                Hợp lệ ({cleanValidCount + warningOnlyCount})
              </button>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div className="flex items-center gap-1.5 px-3 py-1.5 bg-blue-50 border border-blue-200 text-blue-900 rounded-lg text-[11px] font-semibold">
                <ShieldAlert className="w-3.5 h-3.5 text-blue-600 shrink-0" />
                <span>Chỉ tiêu <strong>Số CCCD</strong> là bắt buộc — Không thể tải lên dòng thiếu Số CCCD</span>
              </div>

              {selectedWithErrors.length > 0 && (
                <button
                  type="button"
                  onClick={deselectErrorRows}
                  className="px-3 py-1.5 bg-rose-600 hover:bg-rose-700 text-white font-bold rounded-lg shadow-2xs transition-colors cursor-pointer flex items-center gap-1.5"
                >
                  <XCircle className="w-3.5 h-3.5" />
                  <span>Bỏ chọn {selectedWithErrors.length} dòng lỗi</span>
                </button>
              )}
            </div>
          </div>
        </div>

        {/* Table Body */}
        <div className="flex-1 overflow-auto bg-white">
          <table className="w-full text-xs text-left border-collapse">
            <thead className="bg-slate-100 text-slate-700 uppercase font-bold sticky top-0 z-10 border-b border-slate-300 shadow-2xs">
              <tr>
                <th className="w-9 px-2.5 py-2.5 text-center">
                  <input
                    type="checkbox"
                    checked={displayedRows.length > 0 && displayedRows.every(v => v.row.selected)}
                    onChange={toggleSelectAllDisplayed}
                    className="rounded text-emerald-600 focus:ring-emerald-500 cursor-pointer"
                    title="Chọn / Bỏ chọn tất cả dòng đang hiển thị"
                  />
                </th>
                <th className="px-2.5 py-2.5 w-28">Dòng / Kiểm Tra</th>
                <th className="px-2.5 py-2.5 min-w-[105px]">Mã NV</th>
                <th className="px-2.5 py-2.5 min-w-[165px]">Họ và Tên *</th>
                <th className="px-2.5 py-2.5 min-w-[140px]">Số CCCD * (Bắt buộc)</th>
                <th className="px-2.5 py-2.5 min-w-[95px]">Giới Tính</th>
                <th className="px-2.5 py-2.5 min-w-[175px]">Phòng Ban</th>
                <th className="px-2.5 py-2.5 min-w-[165px]">Chức Vụ</th>
                <th className="px-2.5 py-2.5 min-w-[145px]">Trạng Thái</th>
                <th className="px-2.5 py-2.5 min-w-[140px]">Hình Thức Lương</th>
                <th className="px-2.5 py-2.5 min-w-[125px] text-right">Lương Cơ Bản</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {displayedRows.length === 0 ? (
                <tr>
                  <td colSpan={11} className="px-6 py-10 text-center text-slate-400">
                    Không có dòng dữ liệu nào phù hợp với bộ lọc hiện tại.
                  </td>
                </tr>
              ) : (
                displayedRows.map(({ index, row, errors, warnings, hasError, hasWarning }) => {
                  const missingCccd = !(row.data.idCardNumber || '').trim();
                  const missingName = !(row.data.fullName || '').trim();
                  const missingDep = !row.data.departmentId;
                  const missingPos = !row.data.positionId;

                  return (
                    <tr
                      key={`${row.rowIndex}-${index}`}
                      className={`align-top transition-colors ${
                        !row.selected
                          ? 'bg-slate-50/60 opacity-55'
                          : hasError
                            ? 'bg-rose-50/75 hover:bg-rose-50'
                            : hasWarning
                              ? 'bg-amber-50/50 hover:bg-amber-50/80'
                              : 'hover:bg-emerald-50/30'
                      }`}
                    >
                      <td className="px-2.5 py-2.5 text-center">
                        <input
                          type="checkbox"
                          checked={row.selected}
                          onChange={() => toggleRowSelect(index)}
                          className="rounded text-emerald-600 focus:ring-emerald-500 cursor-pointer mt-1"
                        />
                      </td>

                      {/* Trạng thái kiểm tra */}
                      <td className="px-2.5 py-2.5">
                        <div className="font-mono text-[11px] font-bold text-slate-600 mb-1">
                          Dòng #{row.rowIndex}
                        </div>
                        {hasError ? (
                          <div className="space-y-1">
                            <span className="inline-flex items-center gap-1 px-1.5 py-0.5 bg-rose-100 text-rose-800 border border-rose-300 rounded font-bold text-[10px]">
                              <XCircle className="w-3 h-3 shrink-0" />
                              <span>Lỗi</span>
                            </span>
                            {errors.map((err, eIdx) => (
                              <div key={eIdx} className="text-[10px] font-semibold text-rose-700 leading-tight">
                                • {err}
                              </div>
                            ))}
                          </div>
                        ) : hasWarning ? (
                          <div className="space-y-1">
                            <span className="inline-flex items-center gap-1 px-1.5 py-0.5 bg-amber-100 text-amber-800 border border-amber-300 rounded font-bold text-[10px]">
                              <AlertTriangle className="w-3 h-3 shrink-0" />
                              <span>Cảnh báo</span>
                            </span>
                            {warnings.map((w, wIdx) => (
                              <div key={wIdx} className="text-[10px] font-medium text-amber-800 leading-tight">
                                • {w}
                              </div>
                            ))}
                          </div>
                        ) : (
                          <span className="inline-flex items-center gap-1 px-1.5 py-0.5 bg-emerald-100 text-emerald-800 border border-emerald-300 rounded font-bold text-[10px]">
                            <CheckCircle2 className="w-3 h-3 shrink-0" />
                            <span>Hợp lệ</span>
                          </span>
                        )}
                      </td>

                      {/* Mã NV */}
                      <td className="px-2.5 py-2.5">
                        <input
                          type="text"
                          value={row.data.employeeCode || ''}
                          onChange={e => updateRowField(index, 'employeeCode', e.target.value)}
                          className="w-full px-2 py-1.5 border border-slate-300 rounded-lg bg-white font-mono font-bold text-slate-800 focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                        />
                      </td>

                      {/* Họ và Tên */}
                      <td className="px-2.5 py-2.5">
                        <input
                          type="text"
                          value={row.data.fullName || ''}
                          placeholder="NHẬP HỌ VÀ TÊN..."
                          onChange={e => updateRowField(index, 'fullName', e.target.value.toLocaleUpperCase('vi-VN'))}
                          className={`w-full px-2 py-1.5 border rounded-lg bg-white font-semibold uppercase focus:ring-2 focus:outline-none ${
                            missingName
                              ? 'border-rose-500 bg-rose-50 text-rose-900 focus:ring-rose-500'
                              : 'border-slate-300 text-slate-900 focus:ring-emerald-500'
                          }`}
                        />
                        <div className="text-[10px] text-slate-500 mt-1 truncate">
                          Sinh: {row.data.birthDate || '-'} {row.data.phoneNumber ? `• ${row.data.phoneNumber}` : ''}
                        </div>
                      </td>

                      {/* Số CCCD (Bắt buộc) */}
                      <td className="px-2.5 py-2.5">
                        <input
                          type="text"
                          value={row.data.idCardNumber || ''}
                          placeholder="Bắt buộc nhập CCCD"
                          onChange={e => updateRowField(index, 'idCardNumber', e.target.value.replace(/\s+/g, ''))}
                          className={`w-full px-2 py-1.5 border rounded-lg font-mono font-bold focus:ring-2 focus:outline-none ${
                            missingCccd
                              ? 'border-2 border-rose-500 bg-rose-50 text-rose-900 placeholder:text-rose-400 focus:ring-rose-500'
                              : 'border-slate-300 bg-white text-slate-900 focus:ring-emerald-500'
                          }`}
                        />
                        {missingCccd && (
                          <div className="text-[10px] font-bold text-rose-700 mt-0.5">
                            Bắt buộc phải có Số CCCD
                          </div>
                        )}
                      </td>

                      {/* Giới Tính */}
                      <td className="px-2.5 py-2.5">
                        <select
                          value={row.data.gender || 'Nam'}
                          onChange={e => updateRowField(index, 'gender', e.target.value, 'genderMatched')}
                          className={`w-full px-2 py-1.5 border rounded-lg bg-white font-medium focus:ring-2 focus:ring-emerald-500 focus:outline-none ${
                            !row.matchStatus.genderMatched ? 'border-amber-400 bg-amber-50' : 'border-slate-300'
                          }`}
                        >
                          <option value="Nam">Nam</option>
                          <option value="Nữ">Nữ</option>
                          <option value="Khác">Khác</option>
                        </select>
                        {!row.matchStatus.genderMatched && row.rawValues.gender && (
                          <div className="text-[10px] text-amber-700 mt-0.5 truncate" title={row.rawValues.gender}>
                            Excel: {row.rawValues.gender}
                          </div>
                        )}
                      </td>

                      {/* Phòng Ban */}
                      <td className="px-2.5 py-2.5">
                        <select
                          value={row.data.departmentId || ''}
                          onChange={e => updateRowField(index, 'departmentId', e.target.value, 'departmentMatched')}
                          className={`w-full px-2 py-1.5 border rounded-lg bg-white font-medium focus:ring-2 focus:outline-none ${
                            missingDep
                              ? 'border-2 border-rose-500 bg-rose-50 text-rose-900 focus:ring-rose-500'
                              : 'border-slate-300 text-slate-800 focus:ring-emerald-500'
                          }`}
                        >
                          {missingDep && <option value="">-- Chọn phòng ban --</option>}
                          {buildDepartmentHierarchy(departments).map(item => (
                            <option key={item.department.id} value={item.department.id}>
                              {getDepartmentOptionLabel(item)}
                            </option>
                          ))}
                        </select>
                        {row.rawValues.department && (!row.matchStatus.departmentMatched || missingDep) && (
                          <div className="text-[10px] text-rose-700 font-medium mt-0.5 truncate" title={row.rawValues.department}>
                            Excel: "{row.rawValues.department}"
                          </div>
                        )}
                      </td>

                      {/* Chức Vụ */}
                      <td className="px-2.5 py-2.5">
                        <select
                          value={row.data.positionId || ''}
                          onChange={e => updateRowField(index, 'positionId', e.target.value, 'positionMatched')}
                          className={`w-full px-2 py-1.5 border rounded-lg bg-white font-medium focus:ring-2 focus:outline-none ${
                            missingPos
                              ? 'border-2 border-rose-500 bg-rose-50 text-rose-900 focus:ring-rose-500'
                              : 'border-slate-300 text-slate-800 focus:ring-emerald-500'
                          }`}
                        >
                          {missingPos && <option value="">-- Chọn chức vụ --</option>}
                          {positions.map(p => (
                            <option key={p.id} value={p.id}>
                              {p.name}
                            </option>
                          ))}
                        </select>
                        {row.rawValues.position && (!row.matchStatus.positionMatched || missingPos) && (
                          <div className="text-[10px] text-rose-700 font-medium mt-0.5 truncate" title={row.rawValues.position}>
                            Excel: "{row.rawValues.position}"
                          </div>
                        )}
                      </td>

                      {/* Trạng Thái */}
                      <td className="px-2.5 py-2.5">
                        <select
                          value={row.data.workStatus || 'active'}
                          onChange={e => updateRowField(index, 'workStatus', e.target.value as WorkStatus, 'workStatusMatched')}
                          className={`w-full px-2 py-1.5 border rounded-lg bg-white font-medium focus:ring-2 focus:ring-emerald-500 focus:outline-none ${
                            !row.matchStatus.workStatusMatched ? 'border-amber-400 bg-amber-50' : 'border-slate-300'
                          }`}
                        >
                          <option value="active">Đang làm việc</option>
                          <option value="probation">Thử việc</option>
                          <option value="resigned">Đã nghỉ việc</option>
                          <option value="transferred">Điều chuyển</option>
                          <option value="maternity">Nghỉ thai sản</option>
                        </select>
                        {!row.matchStatus.workStatusMatched && row.rawValues.workStatus && (
                          <div className="text-[10px] text-amber-700 mt-0.5 truncate" title={row.rawValues.workStatus}>
                            Excel: {row.rawValues.workStatus}
                          </div>
                        )}
                      </td>

                      {/* Hình Thức Lương */}
                      <td className="px-2.5 py-2.5">
                        <select
                          value={row.data.salaryBasis || 'monthly'}
                          onChange={e =>
                            updateRowField(index, 'salaryBasis', e.target.value as SalaryCalculationBasis, 'salaryBasisMatched')
                          }
                          className={`w-full px-2 py-1.5 border rounded-lg bg-white font-medium focus:ring-2 focus:ring-emerald-500 focus:outline-none ${
                            !row.matchStatus.salaryBasisMatched ? 'border-amber-400 bg-amber-50' : 'border-slate-300'
                          }`}
                        >
                          <option value="monthly">Lương tháng</option>
                          <option value="daily">Theo ngày công</option>
                          <option value="hourly">Theo giờ</option>
                          <option value="percent">Theo % (KPI)</option>
                          <option value="department">Theo bộ phận</option>
                        </select>
                        {!row.matchStatus.salaryBasisMatched && row.rawValues.salaryBasis && (
                          <div className="text-[10px] text-amber-700 mt-0.5 truncate" title={row.rawValues.salaryBasis}>
                            Excel: {row.rawValues.salaryBasis}
                          </div>
                        )}
                      </td>

                      {/* Lương Cơ Bản */}
                      <td className="px-2.5 py-2.5 text-right">
                        <input
                          type="number"
                          min={0}
                          step={1}
                          value={row.data.baseSalary ?? 0}
                          onChange={e => updateRowField(index, 'baseSalary', Number(e.target.value) || 0)}
                          className="w-full px-2 py-1.5 border border-slate-300 rounded-lg bg-white font-mono font-bold text-right text-slate-900 focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                        />
                        <div className="text-[10px] text-emerald-700 font-mono mt-0.5">
                          {formatVND(row.data.baseSalary || 0)}
                          {row.data.salaryBasis === 'percent' ? ` (${row.data.salaryPercent || 100}%)` : ''}
                        </div>
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>

        {/* Footer */}
        <div className="px-5 py-3.5 bg-slate-50 border-t border-slate-200 flex flex-wrap items-center justify-between gap-3 shrink-0">
          <div className="text-xs">
            {selectedList.length === 0 ? (
              <span className="text-rose-700 font-semibold">
                Vui lòng tích chọn ít nhất 1 dòng dữ liệu để tải lên.
              </span>
            ) : selectedWithErrors.length > 0 ? (
              <span className="text-rose-700 font-bold flex items-center gap-1.5">
                <AlertTriangle className="w-4 h-4 shrink-0" />
                <span>
                  Còn {selectedWithErrors.length} dòng đã chọn chưa hợp lệ
                  {missingCccdSelectedCount > 0 ? ` (${missingCccdSelectedCount} dòng thiếu Số CCCD bắt buộc)` : ''}. Hãy bổ sung trực tiếp hoặc bỏ tích dòng lỗi.
                </span>
              </span>
            ) : (
              <span className="text-emerald-800 font-semibold flex items-center gap-1.5">
                <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
                <span>
                  Sẵn sàng nhập <strong>{selectedList.length}</strong> người lao động vào danh sách.
                </span>
              </span>
            )}
          </div>

          <div className="flex items-center gap-2.5">
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-2 bg-white hover:bg-slate-100 text-slate-700 border border-slate-300 font-bold rounded-xl transition-colors cursor-pointer"
            >
              Hủy Bỏ
            </button>
            <button
              type="button"
              disabled={!canConfirm}
              onClick={handleConfirm}
              className={`px-5 py-2 rounded-xl font-bold flex items-center gap-2 transition-all ${
                canConfirm
                  ? 'bg-emerald-600 hover:bg-emerald-700 text-white shadow-xs cursor-pointer'
                  : 'bg-slate-200 text-slate-400 cursor-not-allowed'
              }`}
            >
              <Upload className="w-4 h-4" />
              <span>Xác Nhận Nhập ({canConfirm ? selectedList.length : 0} Nhân Viên)</span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
