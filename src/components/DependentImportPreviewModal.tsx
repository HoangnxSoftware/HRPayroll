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
import { Dependent, Employee, RelationshipType } from '../types';
import { ParsedDependentImportRow } from '../utils/excelHelper';
import { formatVND } from '../utils/payrollCalculator';

interface DependentImportPreviewModalProps {
  isOpen: boolean;
  fileName: string;
  initialRows: ParsedDependentImportRow[];
  existingDependents: Dependent[];
  employees: Employee[];
  defaultDeduction: number;
  onClose: () => void;
  onConfirmImport: (validDependents: Dependent[]) => void;
}

type PreviewFilterMode = 'all' | 'issues' | 'valid';

const RELATIONSHIP_OPTIONS: RelationshipType[] = [
  'Con đẻ/Con nuôi',
  'Vợ/Chồng',
  'Cha mẹ ruột',
  'Cha mẹ vợ/chồng',
  'Người không nơi nương tựa',
  'Khác'
];

export const DependentImportPreviewModal: React.FC<DependentImportPreviewModalProps> = ({
  isOpen,
  fileName,
  initialRows,
  existingDependents,
  employees,
  defaultDeduction,
  onClose,
  onConfirmImport
}) => {
  const [rows, setRows] = useState<ParsedDependentImportRow[]>(initialRows);
  const [filterMode, setFilterMode] = useState<PreviewFilterMode>('all');

  useEffect(() => {
    if (isOpen) {
      setRows(initialRows);
      setFilterMode('all');
    }
  }, [isOpen, initialRows]);

  const empMap = useMemo(() => new Map(employees.map(e => [e.id, e])), [employees]);

  const existingDepIdSet = useMemo(() => {
    const set = new Set<string>();
    existingDependents.forEach(d => {
      const tax = (d.taxCodeOrId || '').trim();
      if (tax) set.add(tax.toLowerCase());
    });
    return set;
  }, [existingDependents]);

  const validatedRows = useMemo(() => {
    const fileDepIdCounts = new Map<string, number>();
    rows.forEach(r => {
      if (!r.selected) return;
      const tax = (r.taxCodeOrId || '').trim().toLowerCase();
      if (tax) fileDepIdCounts.set(tax, (fileDepIdCounts.get(tax) || 0) + 1);
    });

    return rows.map((row, index) => {
      const errors: string[] = [];
      const warnings: string[] = [];

      const empCccd = (row.employeeCccd || '').trim();
      const depTaxId = (row.taxCodeOrId || '').trim();
      const depName = (row.fullName || '').trim();
      const matchedEmp = row.employeeId ? empMap.get(row.employeeId) : undefined;

      if (!empCccd) {
        errors.push('Thiếu Số CCCD Người lao động (Bắt buộc)');
      } else if (!matchedEmp) {
        errors.push('Số CCCD NLĐ không khớp nhân viên nào trong danh sách');
      }

      if (!depTaxId) {
        errors.push('Thiếu Số CCCD/MST Người phụ thuộc (Bắt buộc)');
      } else if (!/^\d{9,13}$/.test(depTaxId.replace(/-/g, ''))) {
        warnings.push('CCCD/MST NPT nên gồm 9–12 số (CCCD) hoặc 10 số (MST)');
      }

      if (!depName) {
        errors.push('Thiếu Họ và Tên Người phụ thuộc');
      }

      if (depTaxId && existingDepIdSet.has(depTaxId.toLowerCase())) {
        warnings.push('Trùng CCCD/MST với người phụ thuộc đã có');
      }
      if (depTaxId && (fileDepIdCounts.get(depTaxId.toLowerCase()) || 0) > 1) {
        warnings.push('Trùng CCCD/MST NPT trong file Excel');
      }

      if (!row.relationshipMatched && row.rawRelationship) {
        warnings.push(`Quan hệ Excel "${row.rawRelationship}" chưa chuẩn`);
      }

      return {
        index,
        row,
        matchedEmp,
        errors,
        warnings,
        hasError: errors.length > 0,
        hasWarning: warnings.length > 0
      };
    });
  }, [rows, empMap, existingDepIdSet]);

  if (!isOpen) return null;

  const totalCount = validatedRows.length;
  const selectedList = validatedRows.filter(v => v.row.selected);
  const selectedWithErrors = selectedList.filter(v => v.hasError);
  const allErrorRowsCount = validatedRows.filter(v => v.hasError).length;
  const warningOnlyCount = validatedRows.filter(v => !v.hasError && v.hasWarning).length;
  const cleanValidCount = validatedRows.filter(v => !v.hasError && !v.hasWarning).length;

  const missingEmpCccdCount = selectedList.filter(v => !(v.row.employeeCccd || '').trim()).length;
  const missingDepIdCount = selectedList.filter(v => !(v.row.taxCodeOrId || '').trim()).length;

  const displayedRows = validatedRows.filter(v => {
    if (filterMode === 'issues') return v.hasError || v.hasWarning;
    if (filterMode === 'valid') return !v.hasError;
    return true;
  });

  const handleEmpCccdChange = (rowIdx: number, rawVal: string) => {
    const clean = rawVal.replace(/\s+/g, '');
    const cccdTrim = clean.trim();
    const matches = cccdTrim
      ? employees.filter(e => (e.idCardNumber || '').trim() === cccdTrim)
      : [];

    setRows(prev =>
      prev.map((r, i) => {
        if (i !== rowIdx) return r;
        let matched: Employee | undefined;
        if (matches.length === 1) {
          matched = matches[0];
        } else if (matches.length > 1) {
          matched =
            matches.find(
              e =>
                r.employeeCodeFromExcel &&
                e.employeeCode.trim().toLowerCase() === r.employeeCodeFromExcel.toLowerCase()
            ) || matches[0];
        }
        return {
          ...r,
          employeeCccd: clean,
          employeeId: matched?.id || '',
          employeeMatchedByCccd: Boolean(matched)
        };
      })
    );
  };

  const handleEmployeeSelect = (rowIdx: number, empId: string) => {
    const emp = empMap.get(empId);
    setRows(prev =>
      prev.map((r, i) => {
        if (i !== rowIdx) return r;
        return {
          ...r,
          employeeId: empId,
          employeeCccd: emp ? (emp.idCardNumber || '').trim() : r.employeeCccd,
          employeeMatchedByCccd: Boolean(emp && (emp.idCardNumber || '').trim())
        };
      })
    );
  };

  const updateRowField = <K extends keyof ParsedDependentImportRow>(
    rowIdx: number,
    field: K,
    value: ParsedDependentImportRow[K]
  ) => {
    setRows(prev =>
      prev.map((r, i) => {
        if (i !== rowIdx) return r;
        return {
          ...r,
          [field]: value,
          ...(field === 'relationship' ? { relationshipMatched: true } : {})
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
    const baseTs = Date.now();
    const payload: Dependent[] = selectedList.map((v, idx) => {
      const r = v.row;
      const depId = `dep-${baseTs}-${idx}-${Math.random().toString(36).slice(2, 6)}`;
      const amount = Number(r.deductionAmount) || defaultDeduction;
      return {
        id: depId,
        employeeId: r.employeeId,
        fullName: r.fullName.trim().toLocaleUpperCase('vi-VN'),
        taxCodeOrId: r.taxCodeOrId.trim(),
        relationship: r.relationship,
        birthDate: r.birthDate || '2018-01-01',
        startDate: r.startDate,
        endDate: r.endDate || '',
        deductionAmount: amount,
        note: r.note || '',
        deductionHistory: [
          {
            id: `dh-${depId}-imp`,
            fromMonth: r.startDate,
            toMonth: r.endDate || '',
            deductionAmount: amount,
            status: 'active',
            note: r.note || 'Nhập từ Excel'
          }
        ]
      };
    });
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
                Kiểm Tra Thông Tin Người Phụ Thuộc Trước Khi Nhập Excel
              </h3>
              <p className="text-[11px] text-slate-300 truncate mt-0.5">
                Tệp đã đọc: <strong className="text-emerald-300">{fileName}</strong> • Đối chiếu Số CCCD Người lao động & Số CCCD/MST Người phụ thuộc trước khi lưu vào hệ thống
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
              <span className="font-semibold">Lỗi bắt buộc (CCCD NLĐ / NPT):</span>
              <span className="text-sm font-black">{allErrorRowsCount}</span>
            </div>
            <div className={`p-2.5 rounded-xl border flex items-center justify-between ${
              warningOnlyCount > 0 ? 'bg-amber-50 border-amber-300 text-amber-900' : 'bg-white border-slate-200 text-slate-500'
            }`}>
              <span className="font-semibold">Cảnh báo (Trùng / Định dạng):</span>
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
                <span>
                  Bắt buộc: <strong>Số CCCD Người lao động</strong> và <strong>Số CCCD/MST Người phụ thuộc</strong>
                </span>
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

        {/* Table */}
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
                <th className="px-2.5 py-2.5 w-32">Dòng / Kiểm Tra</th>
                <th className="px-2.5 py-2.5 min-w-[155px]">Số CCCD NLĐ * (Bắt buộc)</th>
                <th className="px-2.5 py-2.5 min-w-[190px]">Người Lao Động (Khớp HS)</th>
                <th className="px-2.5 py-2.5 min-w-[170px]">Họ & Tên NPT *</th>
                <th className="px-2.5 py-2.5 min-w-[155px]">Số CCCD/MST NPT * (Bắt buộc)</th>
                <th className="px-2.5 py-2.5 min-w-[155px]">Mối Quan Hệ</th>
                <th className="px-2.5 py-2.5 min-w-[165px]">Thời Gian Giảm Trừ</th>
                <th className="px-2.5 py-2.5 min-w-[125px] text-right">Mức Giảm Trừ</th>
                <th className="px-2.5 py-2.5 min-w-[130px]">Ghi Chú</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {displayedRows.length === 0 ? (
                <tr>
                  <td colSpan={10} className="px-6 py-10 text-center text-slate-400">
                    Không có dòng dữ liệu nào phù hợp với bộ lọc hiện tại.
                  </td>
                </tr>
              ) : (
                displayedRows.map(({ index, row, matchedEmp, errors, warnings, hasError, hasWarning }) => {
                  const missingEmpCccd = !(row.employeeCccd || '').trim();
                  const unmatchedEmp = !missingEmpCccd && !matchedEmp;
                  const missingDepId = !(row.taxCodeOrId || '').trim();
                  const missingDepName = !(row.fullName || '').trim();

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

                      {/* Kiểm tra */}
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

                      {/* Số CCCD Người Lao Động */}
                      <td className="px-2.5 py-2.5">
                        <input
                          type="text"
                          value={row.employeeCccd}
                          placeholder="Bắt buộc CCCD NLĐ"
                          onChange={e => handleEmpCccdChange(index, e.target.value)}
                          className={`w-full px-2 py-1.5 border rounded-lg font-mono font-bold focus:ring-2 focus:outline-none ${
                            missingEmpCccd || unmatchedEmp
                              ? 'border-2 border-rose-500 bg-rose-50 text-rose-900 placeholder:text-rose-400 focus:ring-rose-500'
                              : 'border-slate-300 bg-white text-slate-900 focus:ring-emerald-500'
                          }`}
                        />
                        {(row.employeeNameFromExcel || row.employeeCodeFromExcel) && (
                          <div className="text-[10px] text-slate-500 mt-0.5 truncate">
                            Excel: {row.employeeNameFromExcel || ''} {row.employeeCodeFromExcel ? `(${row.employeeCodeFromExcel})` : ''}
                          </div>
                        )}
                      </td>

                      {/* Người Lao Động khớp */}
                      <td className="px-2.5 py-2.5">
                        <select
                          value={row.employeeId}
                          onChange={e => handleEmployeeSelect(index, e.target.value)}
                          className={`w-full px-2 py-1.5 border rounded-lg bg-white font-medium focus:ring-2 focus:outline-none ${
                            !matchedEmp
                              ? 'border-2 border-rose-500 bg-rose-50 text-rose-900 focus:ring-rose-500'
                              : 'border-slate-300 text-slate-800 focus:ring-emerald-500'
                          }`}
                        >
                          <option value="">-- Chọn nhân viên để khớp CCCD --</option>
                          {employees.map(emp => (
                            <option key={emp.id} value={emp.id}>
                              {emp.fullName} ({emp.employeeCode}) - {emp.idCardNumber || 'Chưa có CCCD'}
                            </option>
                          ))}
                        </select>
                        {matchedEmp && (
                          <div className="text-[10px] text-emerald-700 font-semibold mt-0.5 truncate">
                            ✓ Khớp: {matchedEmp.fullName} ({matchedEmp.employeeCode})
                          </div>
                        )}
                      </td>

                      {/* Họ và tên NPT */}
                      <td className="px-2.5 py-2.5">
                        <input
                          type="text"
                          value={row.fullName}
                          placeholder="NHẬP HỌ TÊN NPT..."
                          onChange={e => updateRowField(index, 'fullName', e.target.value.toLocaleUpperCase('vi-VN'))}
                          className={`w-full px-2 py-1.5 border rounded-lg bg-white font-semibold uppercase focus:ring-2 focus:outline-none ${
                            missingDepName
                              ? 'border-2 border-rose-500 bg-rose-50 text-rose-900 focus:ring-rose-500'
                              : 'border-slate-300 text-slate-900 focus:ring-emerald-500'
                          }`}
                        />
                        <div className="mt-1 flex items-center gap-1">
                          <span className="text-[10px] text-slate-500">Sinh:</span>
                          <input
                            type="date"
                            value={row.birthDate}
                            onChange={e => updateRowField(index, 'birthDate', e.target.value)}
                            className="px-1.5 py-0.5 border border-slate-200 rounded text-[10px] font-mono bg-white text-slate-700"
                          />
                        </div>
                      </td>

                      {/* Số CCCD / MST NPT (Bắt buộc) */}
                      <td className="px-2.5 py-2.5">
                        <input
                          type="text"
                          value={row.taxCodeOrId}
                          placeholder="Bắt buộc CCCD/MST NPT"
                          onChange={e => updateRowField(index, 'taxCodeOrId', e.target.value.replace(/\s+/g, ''))}
                          className={`w-full px-2 py-1.5 border rounded-lg font-mono font-bold focus:ring-2 focus:outline-none ${
                            missingDepId
                              ? 'border-2 border-rose-500 bg-rose-50 text-rose-900 placeholder:text-rose-400 focus:ring-rose-500'
                              : 'border-slate-300 bg-white text-slate-900 focus:ring-emerald-500'
                          }`}
                        />
                        {missingDepId && (
                          <div className="text-[10px] font-bold text-rose-700 mt-0.5">
                            Bắt buộc có Số CCCD/MST NPT
                          </div>
                        )}
                      </td>

                      {/* Mối quan hệ */}
                      <td className="px-2.5 py-2.5">
                        <select
                          value={row.relationship}
                          onChange={e => updateRowField(index, 'relationship', e.target.value as RelationshipType)}
                          className={`w-full px-2 py-1.5 border rounded-lg bg-white font-medium focus:ring-2 focus:ring-emerald-500 focus:outline-none ${
                            !row.relationshipMatched ? 'border-amber-400 bg-amber-50' : 'border-slate-300'
                          }`}
                        >
                          {RELATIONSHIP_OPTIONS.map(rel => (
                            <option key={rel} value={rel}>
                              {rel}
                            </option>
                          ))}
                        </select>
                        {!row.relationshipMatched && row.rawRelationship && (
                          <div className="text-[10px] text-amber-700 mt-0.5 truncate">
                            Excel: "{row.rawRelationship}"
                          </div>
                        )}
                      </td>

                      {/* Thời gian giảm trừ */}
                      <td className="px-2.5 py-2.5 space-y-1">
                        <div className="flex items-center gap-1">
                          <span className="text-[10px] text-slate-500 w-7 shrink-0">Từ:</span>
                          <input
                            type="month"
                            value={row.startDate}
                            onChange={e => updateRowField(index, 'startDate', e.target.value)}
                            className="w-full px-1.5 py-1 border border-slate-300 rounded font-mono text-[11px] bg-white"
                          />
                        </div>
                        <div className="flex items-center gap-1">
                          <span className="text-[10px] text-slate-500 w-7 shrink-0">Đến:</span>
                          <input
                            type="month"
                            value={row.endDate}
                            onChange={e => updateRowField(index, 'endDate', e.target.value)}
                            className="w-full px-1.5 py-1 border border-slate-300 rounded font-mono text-[11px] bg-white"
                          />
                        </div>
                      </td>

                      {/* Mức giảm trừ */}
                      <td className="px-2.5 py-2.5 text-right">
                        <input
                          type="number"
                          min={0}
                          step={100000}
                          value={row.deductionAmount}
                          onChange={e => updateRowField(index, 'deductionAmount', Number(e.target.value) || 0)}
                          className="w-full px-2 py-1.5 border border-slate-300 rounded-lg bg-white font-mono font-bold text-right text-slate-900 focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                        />
                        <div className="text-[10px] text-emerald-700 font-mono mt-0.5">
                          {formatVND(row.deductionAmount)}
                        </div>
                      </td>

                      {/* Ghi chú */}
                      <td className="px-2.5 py-2.5">
                        <input
                          type="text"
                          value={row.note}
                          placeholder="Ghi chú..."
                          onChange={e => updateRowField(index, 'note', e.target.value)}
                          className="w-full px-2 py-1.5 border border-slate-300 rounded-lg bg-white text-slate-700 focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                        />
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
                  {missingEmpCccdCount > 0 ? ` (${missingEmpCccdCount} thiếu CCCD NLĐ)` : ''}
                  {missingDepIdCount > 0 ? ` (${missingDepIdCount} thiếu CCCD/MST NPT)` : ''}. Hãy bổ sung trực tiếp hoặc bỏ tích dòng lỗi.
                </span>
              </span>
            ) : (
              <span className="text-emerald-800 font-semibold flex items-center gap-1.5">
                <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
                <span>
                  Sẵn sàng nhập <strong>{selectedList.length}</strong> người phụ thuộc vào danh sách.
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
              <span>Xác Nhận Nhập ({canConfirm ? selectedList.length : 0} Người Phụ Thuộc)</span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
