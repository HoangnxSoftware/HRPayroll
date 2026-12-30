import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  FileSpreadsheet,
  GitCompareArrows,
  MinusCircle,
  PlusCircle,
  RefreshCw,
  ShieldAlert,
  Upload,
  X,
  XCircle
} from 'lucide-react';
import { Department, Employee, Position, SalaryCalculationBasis, WorkStatus } from '../types';
import { ParsedEmployeeImportRow } from '../utils/excelHelper';
import { formatVND } from '../utils/payrollCalculator';
import { buildDepartmentHierarchy, getDepartmentOptionLabel } from '../utils/departmentHelper';

export interface EmployeeFieldDiff {
  field: keyof Employee;
  label: string;
  oldValue: unknown;
  newValue: unknown;
  oldDisplay: string;
  newDisplay: string;
}

export interface EmployeeImportUpdateItem {
  existingId: string;
  data: Partial<Employee>;
  changedFields: EmployeeFieldDiff[];
}

export interface EmployeeImportConfirmPayload {
  newEmployees: Partial<Employee>[];
  updatedEmployees: EmployeeImportUpdateItem[];
}

interface EmployeeImportPreviewModalProps {
  isOpen: boolean;
  fileName: string;
  initialRows: ParsedEmployeeImportRow[];
  existingEmployees: Employee[];
  departments: Department[];
  positions: Position[];
  onClose: () => void;
  onConfirmImport: (payload: EmployeeImportConfirmPayload) => void;
}

type PreviewFilterMode = 'all' | 'new' | 'changed' | 'unchanged' | 'issues';
type RowCompareStatus = 'new' | 'changed' | 'unchanged' | 'conflict';

const WORK_STATUS_LABELS: Record<WorkStatus, string> = {
  active: 'Đang làm việc',
  probation: 'Thử việc',
  resigned: 'Đã nghỉ việc',
  transferred: 'Điều chuyển',
  maternity: 'Nghỉ thai sản'
};

const SALARY_BASIS_LABELS: Record<SalaryCalculationBasis, string> = {
  monthly: 'Lương tháng',
  daily: 'Theo ngày công',
  hourly: 'Theo giờ',
  percent: 'Theo % (KPI)',
  department: 'Theo bộ phận'
};

const COMPARABLE_FIELDS: Array<{
  field: keyof Employee;
  label: string;
  type: 'text' | 'upper' | 'date' | 'currency' | 'percent' | 'department' | 'position' | 'workStatus' | 'salaryBasis';
}> = [
  { field: 'employeeCode', label: 'Mã nhân viên', type: 'text' },
  { field: 'fullName', label: 'Họ và tên', type: 'upper' },
  { field: 'idCardNumber', label: 'Số CCCD', type: 'text' },
  { field: 'gender', label: 'Giới tính', type: 'text' },
  { field: 'birthDate', label: 'Ngày sinh', type: 'date' },
  { field: 'nationality', label: 'Quốc tịch', type: 'text' },
  { field: 'issueDate', label: 'Ngày cấp CCCD', type: 'date' },
  { field: 'issuePlace', label: 'Nơi cấp CCCD', type: 'text' },
  { field: 'address', label: 'Địa chỉ', type: 'text' },
  { field: 'phoneNumber', label: 'Số điện thoại', type: 'text' },
  { field: 'email', label: 'Email', type: 'text' },
  { field: 'departmentId', label: 'Phòng ban', type: 'department' },
  { field: 'positionId', label: 'Chức vụ', type: 'position' },
  { field: 'workStatus', label: 'Trạng thái làm việc', type: 'workStatus' },
  { field: 'startDate', label: 'Ngày vào làm', type: 'date' },
  { field: 'salaryBasis', label: 'Hình thức lương', type: 'salaryBasis' },
  { field: 'baseSalary', label: 'Lương cơ bản', type: 'currency' },
  { field: 'salaryPercent', label: '% Lương', type: 'percent' },
  { field: 'hourlyRate', label: 'Đơn giá giờ', type: 'currency' },
  { field: 'bankAccount', label: 'Số tài khoản', type: 'text' },
  { field: 'bankName', label: 'Ngân hàng', type: 'text' },
  { field: 'taxId', label: 'Mã số thuế', type: 'text' }
];

const formatDateVi = (val: string): string => {
  const m = val.trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? `${m[3]}/${m[2]}/${m[1]}` : val;
};

const normalizeStr = (val: unknown): string => String(val ?? '').trim();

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
  const [expandedIndices, setExpandedIndices] = useState<Set<number>>(new Set());

  const { existingByCccd, existingByCode } = useMemo(() => {
    const byCccd = new Map<string, Employee>();
    const byCode = new Map<string, Employee>();
    existingEmployees.forEach(e => {
      const c = (e.idCardNumber || '').trim();
      if (c && !byCccd.has(c)) byCccd.set(c, e);
      const code = (e.employeeCode || '').trim().toLowerCase();
      if (code && !byCode.has(code)) byCode.set(code, e);
    });
    return { existingByCccd: byCccd, existingByCode: byCode };
  }, [existingEmployees]);

  const deptHierarchy = useMemo(() => buildDepartmentHierarchy(departments), [departments]);

  const deptLabelMap = useMemo(() => {
    const map = new Map<string, string>();
    deptHierarchy.forEach(item => {
      map.set(item.department.id, item.pathNames.join(' › '));
    });
    return map;
  }, [deptHierarchy]);

  const posLabelMap = useMemo(() => {
    const map = new Map<string, string>();
    positions.forEach(p => map.set(p.id, p.name));
    return map;
  }, [positions]);

  const formatFieldValue = (
    type: (typeof COMPARABLE_FIELDS)[number]['type'],
    val: unknown
  ): string => {
    if (val === undefined || val === null || val === '') return '(Trống)';
    switch (type) {
      case 'currency':
        return formatVND(Number(val) || 0);
      case 'percent':
        return `${Number(val) || 0}%`;
      case 'date':
        return formatDateVi(String(val));
      case 'department':
        return deptLabelMap.get(String(val)) || String(val);
      case 'position':
        return posLabelMap.get(String(val)) || String(val);
      case 'workStatus':
        return WORK_STATUS_LABELS[val as WorkStatus] || String(val);
      case 'salaryBasis':
        return SALARY_BASIS_LABELS[val as SalaryCalculationBasis] || String(val);
      case 'upper':
        return normalizeStr(val).toLocaleUpperCase('vi-VN') || '(Trống)';
      default:
        return normalizeStr(val) || '(Trống)';
    }
  };

  const computeRowDiffs = (
    row: ParsedEmployeeImportRow,
    existing: Employee
  ): EmployeeFieldDiff[] => {
    const diffs: EmployeeFieldDiff[] = [];
    const present = row.presentFields;

    COMPARABLE_FIELDS.forEach(({ field, label, type }) => {
      // Nếu file Excel không có cột hoặc để trống cột này thì bỏ qua, không báo thay đổi giả từ giá trị mặc định
      if (present && !present[field]) return;

      const rawOld = existing[field];
      const rawNew = row.data[field];

      if (type === 'currency' || type === 'percent') {
        const numOld = Number(rawOld ?? 0) || 0;
        const numNew = Number(rawNew ?? 0) || 0;
        if (numOld !== numNew) {
          diffs.push({
            field,
            label,
            oldValue: numOld,
            newValue: numNew,
            oldDisplay: formatFieldValue(type, numOld),
            newDisplay: formatFieldValue(type, numNew)
          });
        }
        return;
      }

      if (type === 'upper') {
        const strOld = normalizeStr(rawOld).toLocaleUpperCase('vi-VN');
        const strNew = normalizeStr(rawNew).toLocaleUpperCase('vi-VN');
        if (strOld !== strNew) {
          diffs.push({
            field,
            label,
            oldValue: strOld,
            newValue: strNew,
            oldDisplay: formatFieldValue(type, strOld),
            newDisplay: formatFieldValue(type, strNew)
          });
        }
        return;
      }

      const strOld = normalizeStr(rawOld);
      const strNew = normalizeStr(rawNew);
      if (strOld !== strNew) {
        // Với các trường chuỗi tùy chọn, tránh ghi đè dữ liệu cũ bằng rỗng nếu Excel không có giá trị
        if (
          strNew === '' &&
          ['nationality', 'birthDate', 'issueDate', 'issuePlace', 'startDate', 'departmentId', 'positionId'].includes(field)
        ) {
          return;
        }
        diffs.push({
          field,
          label,
          oldValue: rawOld,
          newValue: rawNew,
          oldDisplay: formatFieldValue(type, rawOld),
          newDisplay: formatFieldValue(type, rawNew)
        });
      }
    });

    return diffs;
  };

  // Khởi tạo trạng thái chọn mặc định khi mở modal: chọn sẵn dòng Mới & Có thay đổi, bỏ chọn dòng Không đổi
  useEffect(() => {
    if (!isOpen) return;

    const autoExpanded = new Set<number>();
    const changedIndices: number[] = [];

    const initialized = initialRows.map((row, idx) => {
      const cccd = normalizeStr(row.data.idCardNumber);
      const codePresent = !row.presentFields || Boolean(row.presentFields.employeeCode);
      const code = codePresent ? normalizeStr(row.data.employeeCode).toLowerCase() : '';

      const byCccd = cccd ? existingByCccd.get(cccd) : undefined;
      const byCode = code ? existingByCode.get(code) : undefined;

      if (byCccd && byCode && byCccd.id !== byCode.id) {
        return { ...row, selected: false };
      }

      const matched = byCccd || byCode;
      if (matched) {
        const diffs = computeRowDiffs(row, matched);
        if (diffs.length === 0) {
          return { ...row, selected: false };
        }
        changedIndices.push(idx);
        return { ...row, selected: true };
      }

      return { ...row, selected: true };
    });

    if (changedIndices.length > 0 && changedIndices.length <= 3) {
      changedIndices.forEach(i => autoExpanded.add(i));
    }

    setRows(initialized);
    setFilterMode('all');
    setExpandedIndices(autoExpanded);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isOpen, initialRows]);

  const validatedRows = useMemo(() => {
    const fileCccdCounts = new Map<string, number>();
    const fileCodeCounts = new Map<string, number>();

    rows.forEach(r => {
      if (!r.selected) return;
      const cccd = normalizeStr(r.data.idCardNumber);
      if (cccd) fileCccdCounts.set(cccd, (fileCccdCounts.get(cccd) || 0) + 1);
      const codePresent = !r.presentFields || Boolean(r.presentFields.employeeCode);
      const code = codePresent ? normalizeStr(r.data.employeeCode).toLowerCase() : '';
      if (code) fileCodeCounts.set(code, (fileCodeCounts.get(code) || 0) + 1);
    });

    const depIdSet = new Set(departments.map(d => d.id));
    const posIdSet = new Set(positions.map(p => p.id));

    return rows.map((row, index) => {
      const errors: string[] = [];
      const warnings: string[] = [];
      const cccd = normalizeStr(row.data.idCardNumber);
      const fullName = normalizeStr(row.data.fullName);
      const codePresent = !row.presentFields || Boolean(row.presentFields.employeeCode);
      const empCode = codePresent ? normalizeStr(row.data.employeeCode) : '';

      const byCccd = cccd ? existingByCccd.get(cccd) : undefined;
      const byCode = empCode ? existingByCode.get(empCode.toLowerCase()) : undefined;

      let compareStatus: RowCompareStatus = 'new';
      let matchedEmployee: Employee | undefined;
      let matchBy: 'cccd' | 'code' | undefined;
      let diffs: EmployeeFieldDiff[] = [];

      if (byCccd && byCode && byCccd.id !== byCode.id) {
        compareStatus = 'conflict';
        errors.push(
          `Xung đột: CCCD khớp "${byCccd.fullName}" (${byCccd.employeeCode}), nhưng Mã NV khớp "${byCode.fullName}" (${byCode.employeeCode})`
        );
      } else if (byCccd || byCode) {
        matchedEmployee = byCccd || byCode;
        matchBy = byCccd ? 'cccd' : 'code';
        diffs = computeRowDiffs(row, matchedEmployee!);
        compareStatus = diffs.length > 0 ? 'changed' : 'unchanged';
      }

      if (!cccd) {
        errors.push('Thiếu Số CCCD (Bắt buộc)');
      } else if (!/^\d{9,12}$/.test(cccd)) {
        warnings.push('Số CCCD nên gồm 9–12 chữ số');
      }

      const nameSupplied = !row.presentFields || Boolean(row.presentFields.fullName);
      if (!fullName && (!matchedEmployee || nameSupplied)) {
        errors.push('Thiếu Họ và Tên');
      }

      const depSupplied = !row.presentFields || Boolean(row.presentFields.departmentId);
      if (depSupplied && (!row.data.departmentId || !depIdSet.has(row.data.departmentId))) {
        errors.push('Chưa khớp Phòng ban');
      } else if (!matchedEmployee && (!row.data.departmentId || !depIdSet.has(row.data.departmentId))) {
        errors.push('Chưa khớp Phòng ban');
      }

      const posSupplied = !row.presentFields || Boolean(row.presentFields.positionId);
      if (posSupplied && (!row.data.positionId || !posIdSet.has(row.data.positionId))) {
        errors.push('Chưa khớp Chức vụ');
      } else if (!matchedEmployee && (!row.data.positionId || !posIdSet.has(row.data.positionId))) {
        errors.push('Chưa khớp Chức vụ');
      }

      if (cccd && (fileCccdCounts.get(cccd) || 0) > 1) {
        warnings.push('Trùng CCCD trong file Excel');
      }
      if (empCode && (fileCodeCounts.get(empCode.toLowerCase()) || 0) > 1) {
        warnings.push('Trùng Mã NV trong file Excel');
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
        compareStatus,
        matchedEmployee,
        matchBy,
        diffs,
        errors,
        warnings,
        hasError: errors.length > 0,
        hasWarning: warnings.length > 0
      };
    });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [rows, departments, positions, existingByCccd, existingByCode, deptLabelMap, posLabelMap]);

  if (!isOpen) return null;

  const totalCount = validatedRows.length;
  const newRowsCount = validatedRows.filter(v => v.compareStatus === 'new').length;
  const changedRowsList = validatedRows.filter(v => v.compareStatus === 'changed');
  const changedRowsCount = changedRowsList.length;
  const unchangedRowsCount = validatedRows.filter(v => v.compareStatus === 'unchanged').length;
  const allErrorRowsCount = validatedRows.filter(v => v.hasError).length;
  const warningOnlyCount = validatedRows.filter(v => !v.hasError && v.hasWarning).length;

  const selectedList = validatedRows.filter(v => v.row.selected);
  const selectedWithErrors = selectedList.filter(v => v.hasError);
  const selectedNewList = selectedList.filter(v => v.compareStatus === 'new');
  const selectedChangedList = selectedList.filter(v => v.compareStatus === 'changed');
  const selectedUnchangedList = selectedList.filter(v => v.compareStatus === 'unchanged');
  const missingCccdSelectedCount = selectedList.filter(v => !normalizeStr(v.row.data.idCardNumber)).length;

  const displayedRows = validatedRows.filter(v => {
    if (filterMode === 'new') return v.compareStatus === 'new';
    if (filterMode === 'changed') return v.compareStatus === 'changed';
    if (filterMode === 'unchanged') return v.compareStatus === 'unchanged';
    if (filterMode === 'issues') return v.hasError || v.hasWarning;
    return true;
  });

  const allChangedExpanded =
    changedRowsList.length > 0 && changedRowsList.every(v => expandedIndices.has(v.index));

  const toggleExpand = (rowIdx: number) => {
    setExpandedIndices(prev => {
      const next = new Set(prev);
      if (next.has(rowIdx)) next.delete(rowIdx);
      else next.add(rowIdx);
      return next;
    });
  };

  const toggleExpandAllChanged = () => {
    if (allChangedExpanded) {
      setExpandedIndices(new Set());
    } else {
      setExpandedIndices(new Set(changedRowsList.map(v => v.index)));
    }
  };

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
        const nextPresent: Partial<Record<keyof Employee, boolean>> = {
          ...(r.presentFields || {}),
          [field]: true
        };
        if (field === 'idCardNumber' && (!r.data.taxId || r.data.taxId === r.data.idCardNumber)) {
          nextData.taxId = String(value || '').trim();
        }
        return {
          ...r,
          data: nextData,
          presentFields: r.presentFields ? nextPresent : undefined,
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

  const selectNewAndChangedOnly = () => {
    const targetIndices = new Set(
      validatedRows
        .filter(v => (v.compareStatus === 'new' || v.compareStatus === 'changed') && !v.hasError)
        .map(v => v.index)
    );
    setRows(prev => prev.map((r, i) => ({ ...r, selected: targetIndices.has(i) })));
  };

  const deselectUnchangedRows = () => {
    const unchangedIndices = new Set(
      validatedRows.filter(v => v.compareStatus === 'unchanged').map(v => v.index)
    );
    setRows(prev =>
      prev.map((r, i) => (unchangedIndices.has(i) ? { ...r, selected: false } : r))
    );
  };

  const deselectErrorRows = () => {
    const errorIndices = new Set(validatedRows.filter(v => v.hasError).map(v => v.index));
    setRows(prev => prev.map((r, i) => (errorIndices.has(i) ? { ...r, selected: false } : r)));
  };

  const actionableCount = selectedNewList.length + selectedChangedList.length;
  const canConfirm = actionableCount > 0 && selectedWithErrors.length === 0;

  const handleConfirm = () => {
    if (!canConfirm) return;

    const newEmployees: Partial<Employee>[] = selectedNewList.map(v => ({
      ...v.row.data,
      idCardNumber: normalizeStr(v.row.data.idCardNumber),
      fullName: normalizeStr(v.row.data.fullName).toLocaleUpperCase('vi-VN')
    }));

    const updatedEmployees: EmployeeImportUpdateItem[] = selectedChangedList
      .filter(v => v.matchedEmployee)
      .map(v => {
        const patch: Partial<Employee> = {};
        v.diffs.forEach(d => {
          (patch as Record<string, unknown>)[d.field] = d.newValue;
        });
        if (patch.fullName !== undefined) {
          patch.fullName = normalizeStr(patch.fullName).toLocaleUpperCase('vi-VN');
        }
        if (patch.idCardNumber !== undefined) {
          patch.idCardNumber = normalizeStr(patch.idCardNumber);
        }
        return {
          existingId: v.matchedEmployee!.id,
          data: patch,
          changedFields: v.diffs
        };
      });

    onConfirmImport({ newEmployees, updatedEmployees });
  };

  const confirmButtonLabel = (() => {
    if (!canConfirm) return 'Xác Nhận Nhập (0)';
    if (selectedNewList.length > 0 && selectedChangedList.length > 0) {
      return `Xác Nhận (Thêm ${selectedNewList.length} · Cập nhật ${selectedChangedList.length})`;
    }
    if (selectedChangedList.length > 0) {
      return `Xác Nhận Cập Nhật (${selectedChangedList.length} NV)`;
    }
    return `Xác Nhận Thêm Mới (${selectedNewList.length} NV)`;
  })();

  return (
    <div className="fixed inset-0 z-[75] flex items-center justify-center bg-slate-900/70 backdrop-blur-xs p-3 sm:p-5">
      <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-full max-w-[96vw] xl:max-w-[1440px] max-h-[92vh] flex flex-col overflow-hidden text-xs">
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
                Tệp: <strong className="text-emerald-300">{fileName}</strong> • Tự động đối chiếu với phần mềm theo <strong>Số CCCD</strong> / <strong>Mã NV</strong> để phát hiện thông tin thay đổi trước khi cập nhật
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
          <div className="grid grid-cols-2 sm:grid-cols-5 gap-2.5">
            <div className="bg-white p-2.5 rounded-xl border border-slate-200 flex items-center justify-between">
              <span className="text-slate-600 font-medium">Tổng dòng đọc:</span>
              <span className="text-sm font-black text-slate-900 tabular-nums">{totalCount}</span>
            </div>
            <div className="bg-emerald-50 p-2.5 rounded-xl border border-emerald-200 flex items-center justify-between">
              <span className="text-emerald-800 font-semibold flex items-center gap-1">
                <PlusCircle className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                <span>Thêm mới:</span>
              </span>
              <span className="text-sm font-black text-emerald-700 tabular-nums">{newRowsCount}</span>
            </div>
            <div className={`p-2.5 rounded-xl border flex items-center justify-between ${
              changedRowsCount > 0 ? 'bg-blue-50 border-blue-300 text-blue-900' : 'bg-white border-slate-200 text-slate-500'
            }`}>
              <span className="font-semibold flex items-center gap-1">
                <GitCompareArrows className="w-3.5 h-3.5 shrink-0" />
                <span>Có thay đổi:</span>
              </span>
              <span className="text-sm font-black tabular-nums">{changedRowsCount}</span>
            </div>
            <div className="bg-slate-100 p-2.5 rounded-xl border border-slate-200 flex items-center justify-between text-slate-600">
              <span className="font-semibold flex items-center gap-1">
                <MinusCircle className="w-3.5 h-3.5 text-slate-500 shrink-0" />
                <span>Không đổi:</span>
              </span>
              <span className="text-sm font-black text-slate-700 tabular-nums">{unchangedRowsCount}</span>
            </div>
            <div className={`p-2.5 rounded-xl border flex items-center justify-between ${
              allErrorRowsCount > 0 ? 'bg-rose-50 border-rose-300 text-rose-900' : 'bg-white border-slate-200 text-slate-500'
            }`}>
              <span className="font-semibold flex items-center gap-1">
                <XCircle className="w-3.5 h-3.5 shrink-0" />
                <span>Lỗi / Xung đột:</span>
              </span>
              <span className="text-sm font-black tabular-nums">{allErrorRowsCount}</span>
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
                onClick={() => setFilterMode('new')}
                className={`px-3 py-1.5 rounded-lg font-bold transition-colors cursor-pointer ${
                  filterMode === 'new'
                    ? 'bg-emerald-600 text-white'
                    : 'bg-white text-emerald-700 border border-emerald-200 hover:bg-emerald-50'
                }`}
              >
                Thêm mới ({newRowsCount})
              </button>
              <button
                type="button"
                onClick={() => setFilterMode('changed')}
                className={`px-3 py-1.5 rounded-lg font-bold transition-colors cursor-pointer ${
                  filterMode === 'changed'
                    ? 'bg-blue-600 text-white'
                    : 'bg-white text-blue-700 border border-blue-200 hover:bg-blue-50'
                }`}
              >
                Có thay đổi ({changedRowsCount})
              </button>
              <button
                type="button"
                onClick={() => setFilterMode('unchanged')}
                className={`px-3 py-1.5 rounded-lg font-bold transition-colors cursor-pointer ${
                  filterMode === 'unchanged'
                    ? 'bg-slate-600 text-white'
                    : 'bg-white text-slate-600 border border-slate-300 hover:bg-slate-100'
                }`}
              >
                Không đổi ({unchangedRowsCount})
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
            </div>

            <div className="flex flex-wrap items-center gap-2">
              {changedRowsCount > 0 && (
                <button
                  type="button"
                  onClick={toggleExpandAllChanged}
                  className="px-2.5 py-1.5 bg-blue-50 hover:bg-blue-100 text-blue-800 border border-blue-200 font-bold rounded-lg transition-colors cursor-pointer flex items-center gap-1"
                >
                  {allChangedExpanded ? <ChevronUp className="w-3.5 h-3.5" /> : <ChevronDown className="w-3.5 h-3.5" />}
                  <span>{allChangedExpanded ? 'Thu gọn chi tiết' : 'Mở tất cả thay đổi'}</span>
                </button>
              )}

              <button
                type="button"
                onClick={selectNewAndChangedOnly}
                className="px-2.5 py-1.5 bg-white hover:bg-emerald-50 text-emerald-700 border border-emerald-300 font-bold rounded-lg transition-colors cursor-pointer"
                title="Chọn tự động các dòng thêm mới và có thay đổi hợp lệ, bỏ qua dòng không đổi hoặc lỗi"
              >
                Chọn mới & thay đổi
              </button>

              {selectedUnchangedList.length > 0 && (
                <button
                  type="button"
                  onClick={deselectUnchangedRows}
                  className="px-2.5 py-1.5 bg-white hover:bg-slate-100 text-slate-700 border border-slate-300 font-bold rounded-lg transition-colors cursor-pointer"
                >
                  Bỏ chọn {selectedUnchangedList.length} không đổi
                </button>
              )}

              {selectedWithErrors.length > 0 && (
                <button
                  type="button"
                  onClick={deselectErrorRows}
                  className="px-3 py-1.5 bg-rose-600 hover:bg-rose-700 text-white font-bold rounded-lg shadow-2xs transition-colors cursor-pointer flex items-center gap-1.5"
                >
                  <XCircle className="w-3.5 h-3.5" />
                  <span>Bỏ chọn {selectedWithErrors.length} lỗi</span>
                </button>
              )}
            </div>
          </div>

          {changedRowsCount > 0 && (
            <div className="flex items-center gap-2 px-3 py-2 bg-blue-50 border border-blue-200 text-blue-900 rounded-lg text-[11px]">
              <RefreshCw className="w-3.5 h-3.5 text-blue-600 shrink-0" />
              <span>
                Phát hiện <strong>{changedRowsCount}</strong> nhân viên đã có trên phần mềm có thông tin thay đổi trong file Excel. Tích chọn dòng để <strong>cập nhật thông tin mới</strong> (giữ nguyên quá trình làm việc cũ), hoặc bỏ tích để <strong>giữ nguyên thông tin hiện tại</strong>.
              </span>
            </div>
          )}
        </div>

        {/* Table Body */}
        <div className="flex-1 overflow-auto bg-white">
          <table className="w-full text-xs text-left border-collapse">
            <thead className="bg-slate-100 text-slate-700 uppercase font-bold sticky top-0 z-10 border-b border-slate-300 shadow-2xs">
              <tr>
                <th className="w-10 px-2.5 py-2.5 text-center">
                  <input
                    type="checkbox"
                    checked={displayedRows.length > 0 && displayedRows.every(v => v.row.selected)}
                    onChange={toggleSelectAllDisplayed}
                    className="rounded text-emerald-600 focus:ring-emerald-500 cursor-pointer"
                    title="Chọn / Bỏ chọn tất cả dòng đang hiển thị"
                  />
                </th>
                <th className="px-2.5 py-2.5 min-w-[185px]">Dòng / Đối Chiếu</th>
                <th className="px-2.5 py-2.5 min-w-[105px]">Mã NV</th>
                <th className="px-2.5 py-2.5 min-w-[170px]">Họ và Tên *</th>
                <th className="px-2.5 py-2.5 min-w-[138px]">Số CCCD *</th>
                <th className="px-2.5 py-2.5 min-w-[90px]">Giới Tính</th>
                <th className="px-2.5 py-2.5 min-w-[175px]">Phòng Ban</th>
                <th className="px-2.5 py-2.5 min-w-[160px]">Chức Vụ</th>
                <th className="px-2.5 py-2.5 min-w-[140px]">Trạng Thái</th>
                <th className="px-2.5 py-2.5 min-w-[135px]">Hình Thức Lương</th>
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
                displayedRows.map(item => {
                  const { index, row, compareStatus, matchedEmployee, matchBy, diffs, errors, warnings, hasError, hasWarning } = item;
                  const changedFieldSet = new Set(diffs.map(d => d.field));
                  const isExpanded = expandedIndices.has(index);

                  const effVal = <K extends keyof Employee>(field: K, fallback?: Employee[K]): Employee[K] | undefined => {
                    const supplied = !row.presentFields || Boolean(row.presentFields[field]);
                    if (supplied) return row.data[field] as Employee[K];
                    return matchedEmployee ? matchedEmployee[field] : (row.data[field] as Employee[K] ?? fallback);
                  };

                  const effName = String(effVal('fullName') || '');
                  const effCode = String(effVal('employeeCode') || '');
                  const effGender = String(effVal('gender', 'Nam') || 'Nam');
                  const effDepId = String(effVal('departmentId') || '');
                  const effPosId = String(effVal('positionId') || '');
                  const effStatus = (effVal('workStatus', 'active') || 'active') as WorkStatus;
                  const effSalaryBasis = (effVal('salaryBasis', 'monthly') || 'monthly') as SalaryCalculationBasis;
                  const effBaseSalary = Number(effVal('baseSalary', 0) ?? 0);
                  const effSalaryPercent = Number(effVal('salaryPercent', 100) ?? 100);
                  const effBirthDate = String(effVal('birthDate') || '-');
                  const effPhone = String(effVal('phoneNumber') || '');

                  const missingCccd = !normalizeStr(row.data.idCardNumber);
                  const missingName = !effName.trim();
                  const missingDep = !effDepId;
                  const missingPos = !effPosId;

                  const fieldRing = (field: keyof Employee) =>
                    changedFieldSet.has(field)
                      ? 'border-blue-500 ring-1 ring-blue-300 bg-blue-50/40'
                      : 'border-slate-300 bg-white';

                  return (
                    <React.Fragment key={`${row.rowIndex}-${index}`}>
                      <tr
                        className={`align-top transition-colors ${
                          !row.selected
                            ? compareStatus === 'unchanged'
                              ? 'bg-slate-50/70 opacity-65'
                              : 'bg-slate-50/60 opacity-60'
                            : hasError
                              ? 'bg-rose-50/75 hover:bg-rose-50'
                              : compareStatus === 'changed'
                                ? 'bg-blue-50/35 hover:bg-blue-50/60'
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
                            title={
                              compareStatus === 'changed'
                                ? (row.selected ? 'Sẽ cập nhật nhân viên này' : 'Bỏ qua không cập nhật')
                                : compareStatus === 'new'
                                  ? (row.selected ? 'Sẽ thêm mới nhân viên này' : 'Bỏ qua không thêm')
                                  : 'Chọn / bỏ chọn dòng'
                            }
                          />
                        </td>

                        {/* Dòng / Đối chiếu */}
                        <td className="px-2.5 py-2.5">
                          <div className="flex items-center justify-between gap-1 mb-1">
                            <span className="font-mono text-[11px] font-bold text-slate-600">
                              Dòng #{row.rowIndex}
                            </span>
                            {matchBy && (
                              <span className="text-[9px] font-semibold text-slate-500">
                                Khớp {matchBy === 'cccd' ? 'CCCD' : 'Mã NV'}
                              </span>
                            )}
                          </div>

                          <div className="flex flex-wrap items-center gap-1">
                            {hasError ? (
                              <span className="inline-flex items-center gap-1 px-1.5 py-0.5 bg-rose-100 text-rose-800 border border-rose-300 rounded font-bold text-[10px]">
                                <XCircle className="w-3 h-3 shrink-0" />
                                <span>{compareStatus === 'conflict' ? 'Xung đột' : 'Lỗi'}</span>
                              </span>
                            ) : compareStatus === 'changed' ? (
                              <span className="inline-flex items-center gap-1 px-1.5 py-0.5 bg-blue-100 text-blue-800 border border-blue-300 rounded font-bold text-[10px]">
                                <RefreshCw className="w-3 h-3 shrink-0" />
                                <span>Thay đổi ({diffs.length})</span>
                              </span>
                            ) : compareStatus === 'unchanged' ? (
                              <span className="inline-flex items-center gap-1 px-1.5 py-0.5 bg-slate-200 text-slate-700 border border-slate-300 rounded font-bold text-[10px]">
                                <MinusCircle className="w-3 h-3 shrink-0" />
                                <span>Không đổi</span>
                              </span>
                            ) : (
                              <span className="inline-flex items-center gap-1 px-1.5 py-0.5 bg-emerald-100 text-emerald-800 border border-emerald-300 rounded font-bold text-[10px]">
                                <PlusCircle className="w-3 h-3 shrink-0" />
                                <span>Thêm mới</span>
                              </span>
                            )}

                            {compareStatus === 'changed' && (
                              <button
                                type="button"
                                onClick={() => toggleRowSelect(index)}
                                className={`px-1.5 py-0.5 rounded text-[10px] font-bold border transition-colors cursor-pointer ${
                                  row.selected
                                    ? 'bg-blue-600 text-white border-blue-700 hover:bg-blue-700'
                                    : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-100'
                                }`}
                              >
                                {row.selected ? 'Cập nhật' : 'Bỏ qua'}
                              </button>
                            )}
                          </div>

                          {compareStatus === 'changed' && (
                            <button
                              type="button"
                              onClick={() => toggleExpand(index)}
                              className="mt-1.5 inline-flex items-center gap-1 text-[10px] font-bold text-blue-700 hover:text-blue-900 underline decoration-blue-300 underline-offset-2 cursor-pointer"
                            >
                              {isExpanded ? <ChevronUp className="w-3 h-3" /> : <ChevronDown className="w-3 h-3" />}
                              <span>{isExpanded ? 'Ẩn thay đổi' : `Xem ${diffs.length} trường đổi`}</span>
                            </button>
                          )}

                          {hasError && (
                            <div className="space-y-0.5 mt-1">
                              {errors.map((err, eIdx) => (
                                <div key={eIdx} className="text-[10px] font-semibold text-rose-700 leading-tight">
                                  • {err}
                                </div>
                              ))}
                            </div>
                          )}

                          {hasWarning && (
                            <div className="space-y-0.5 mt-1">
                              {warnings.map((w, wIdx) => (
                                <div key={wIdx} className="text-[10px] font-medium text-amber-800 leading-tight flex items-start gap-0.5">
                                  <AlertTriangle className="w-2.5 h-2.5 shrink-0 mt-0.5 text-amber-600" />
                                  <span>{w}</span>
                                </div>
                              ))}
                            </div>
                          )}
                        </td>

                        {/* Mã NV */}
                        <td className="px-2.5 py-2.5">
                          <input
                            type="text"
                            value={effCode}
                            onChange={e => updateRowField(index, 'employeeCode', e.target.value)}
                            className={`w-full px-2 py-1.5 border rounded-lg font-mono font-bold text-slate-800 focus:ring-2 focus:ring-emerald-500 focus:outline-none ${fieldRing('employeeCode')}`}
                          />
                        </td>

                        {/* Họ và Tên */}
                        <td className="px-2.5 py-2.5">
                          <input
                            type="text"
                            value={effName}
                            placeholder="NHẬP HỌ VÀ TÊN..."
                            onChange={e => updateRowField(index, 'fullName', e.target.value.toLocaleUpperCase('vi-VN'))}
                            className={`w-full px-2 py-1.5 border rounded-lg font-semibold uppercase focus:ring-2 focus:outline-none ${
                              missingName
                                ? 'border-rose-500 bg-rose-50 text-rose-900 focus:ring-rose-500'
                                : changedFieldSet.has('fullName')
                                  ? 'border-blue-500 ring-1 ring-blue-300 bg-blue-50/40 text-slate-900 focus:ring-blue-500'
                                  : 'border-slate-300 bg-white text-slate-900 focus:ring-emerald-500'
                            }`}
                          />
                          <div className="text-[10px] text-slate-500 mt-1 truncate">
                            Sinh: {effBirthDate} {effPhone ? `• ${effPhone}` : ''}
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
                                : changedFieldSet.has('idCardNumber')
                                  ? 'border-blue-500 ring-1 ring-blue-300 bg-blue-50/40 text-slate-900 focus:ring-blue-500'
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
                            value={effGender}
                            onChange={e => updateRowField(index, 'gender', e.target.value, 'genderMatched')}
                            className={`w-full px-2 py-1.5 border rounded-lg font-medium focus:ring-2 focus:ring-emerald-500 focus:outline-none ${
                              !row.matchStatus.genderMatched
                                ? 'border-amber-400 bg-amber-50'
                                : fieldRing('gender')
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
                            value={effDepId}
                            onChange={e => updateRowField(index, 'departmentId', e.target.value, 'departmentMatched')}
                            className={`w-full px-2 py-1.5 border rounded-lg font-medium focus:ring-2 focus:outline-none ${
                              missingDep
                                ? 'border-2 border-rose-500 bg-rose-50 text-rose-900 focus:ring-rose-500'
                                : changedFieldSet.has('departmentId')
                                  ? 'border-blue-500 ring-1 ring-blue-300 bg-blue-50/40 text-slate-900 focus:ring-blue-500'
                                  : 'border-slate-300 bg-white text-slate-800 focus:ring-emerald-500'
                            }`}
                          >
                            {missingDep && <option value="">-- Chọn phòng ban --</option>}
                            {deptHierarchy.map(h => (
                              <option key={h.department.id} value={h.department.id}>
                                {getDepartmentOptionLabel(h)}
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
                            value={effPosId}
                            onChange={e => updateRowField(index, 'positionId', e.target.value, 'positionMatched')}
                            className={`w-full px-2 py-1.5 border rounded-lg font-medium focus:ring-2 focus:outline-none ${
                              missingPos
                                ? 'border-2 border-rose-500 bg-rose-50 text-rose-900 focus:ring-rose-500'
                                : changedFieldSet.has('positionId')
                                  ? 'border-blue-500 ring-1 ring-blue-300 bg-blue-50/40 text-slate-900 focus:ring-blue-500'
                                  : 'border-slate-300 bg-white text-slate-800 focus:ring-emerald-500'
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
                            value={effStatus}
                            onChange={e => updateRowField(index, 'workStatus', e.target.value as WorkStatus, 'workStatusMatched')}
                            className={`w-full px-2 py-1.5 border rounded-lg font-medium focus:ring-2 focus:ring-emerald-500 focus:outline-none ${
                              !row.matchStatus.workStatusMatched
                                ? 'border-amber-400 bg-amber-50'
                                : fieldRing('workStatus')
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
                            value={effSalaryBasis}
                            onChange={e =>
                              updateRowField(index, 'salaryBasis', e.target.value as SalaryCalculationBasis, 'salaryBasisMatched')
                            }
                            className={`w-full px-2 py-1.5 border rounded-lg font-medium focus:ring-2 focus:ring-emerald-500 focus:outline-none ${
                              !row.matchStatus.salaryBasisMatched
                                ? 'border-amber-400 bg-amber-50'
                                : fieldRing('salaryBasis')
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
                            value={effBaseSalary}
                            onChange={e => updateRowField(index, 'baseSalary', Number(e.target.value) || 0)}
                            className={`w-full px-2 py-1.5 border rounded-lg font-mono font-bold text-right text-slate-900 focus:ring-2 focus:ring-emerald-500 focus:outline-none ${fieldRing('baseSalary')}`}
                          />
                          <div className="text-[10px] text-emerald-700 font-mono mt-0.5 tabular-nums">
                            {formatVND(effBaseSalary)}
                            {effSalaryBasis === 'percent' ? ` (${effSalaryPercent}%)` : ''}
                          </div>
                        </td>
                      </tr>

                      {/* Expandable Diff Sub-row */}
                      {compareStatus === 'changed' && isExpanded && matchedEmployee && (
                        <tr className="bg-blue-50/50">
                          <td colSpan={11} className="px-4 py-3 border-t border-blue-200">
                            <div className="bg-white rounded-xl border border-blue-200 overflow-hidden shadow-2xs">
                              <div className="px-3.5 py-2 bg-blue-50 border-b border-blue-200 flex flex-wrap items-center justify-between gap-2">
                                <div className="flex items-center gap-2 text-[11px] font-bold text-blue-900">
                                  <GitCompareArrows className="w-3.5 h-3.5 text-blue-600 shrink-0" />
                                  <span>
                                    Chi tiết thay đổi của <strong>{matchedEmployee.fullName}</strong> ({matchedEmployee.employeeCode}) — {diffs.length} trường khác biệt
                                  </span>
                                </div>
                                <div className="flex items-center gap-2">
                                  <button
                                    type="button"
                                    onClick={() => toggleRowSelect(index)}
                                    className={`px-2.5 py-1 rounded-lg text-[10px] font-bold transition-colors cursor-pointer ${
                                      row.selected
                                        ? 'bg-slate-200 hover:bg-slate-300 text-slate-700'
                                        : 'bg-blue-600 hover:bg-blue-700 text-white'
                                    }`}
                                  >
                                    {row.selected ? 'Chuyển sang Bỏ qua' : 'Chọn Cập nhật nhân viên này'}
                                  </button>
                                </div>
                              </div>

                              <table className="w-full text-[11px] border-collapse">
                                <thead>
                                  <tr className="bg-slate-50 text-slate-600 border-b border-slate-200">
                                    <th className="px-3.5 py-1.5 text-left font-bold w-48">Trường thông tin</th>
                                    <th className="px-3.5 py-1.5 text-left font-bold">Hiện tại (Phần mềm)</th>
                                    <th className="px-2 py-1.5 w-8"></th>
                                    <th className="px-3.5 py-1.5 text-left font-bold">Mới (File Excel)</th>
                                  </tr>
                                </thead>
                                <tbody className="divide-y divide-slate-100">
                                  {diffs.map(d => (
                                    <tr key={d.field} className="hover:bg-blue-50/30">
                                      <td className="px-3.5 py-1.5 font-semibold text-slate-700">{d.label}</td>
                                      <td className="px-3.5 py-1.5 text-rose-700 line-through decoration-rose-300 bg-rose-50/40 tabular-nums">
                                        {d.oldDisplay}
                                      </td>
                                      <td className="px-2 py-1.5 text-center text-slate-400">
                                        <ArrowRight className="w-3.5 h-3.5 inline" />
                                      </td>
                                      <td className="px-3.5 py-1.5 font-bold text-emerald-800 bg-emerald-50/40 tabular-nums">
                                        {d.newDisplay}
                                      </td>
                                    </tr>
                                  ))}
                                </tbody>
                              </table>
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
        </div>

        {/* Footer */}
        <div className="px-5 py-3.5 bg-slate-50 border-t border-slate-200 flex flex-wrap items-center justify-between gap-3 shrink-0">
          <div className="text-xs">
            {selectedWithErrors.length > 0 ? (
              <span className="text-rose-700 font-bold flex items-center gap-1.5">
                <AlertTriangle className="w-4 h-4 shrink-0" />
                <span>
                  Còn {selectedWithErrors.length} dòng đã chọn bị lỗi / xung đột
                  {missingCccdSelectedCount > 0 ? ` (${missingCccdSelectedCount} dòng thiếu Số CCCD bắt buộc)` : ''}. Hãy sửa trực tiếp hoặc bỏ tích dòng lỗi.
                </span>
              </span>
            ) : actionableCount === 0 ? (
              <span className="text-slate-600 font-semibold flex items-center gap-1.5">
                <ShieldAlert className="w-4 h-4 text-slate-500 shrink-0" />
                <span>
                  Chưa có dòng thêm mới hoặc thay đổi nào được chọn để thực hiện.
                  {unchangedRowsCount > 0 ? ` (${unchangedRowsCount} dòng trùng khớp không đổi sẽ được giữ nguyên.)` : ''}
                </span>
              </span>
            ) : (
              <span className="text-emerald-800 font-semibold flex items-center gap-1.5 flex-wrap">
                <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
                <span>
                  Sẵn sàng thực hiện:{' '}
                  {selectedNewList.length > 0 && (
                    <strong className="text-emerald-700">Thêm mới {selectedNewList.length}</strong>
                  )}
                  {selectedNewList.length > 0 && selectedChangedList.length > 0 && ' • '}
                  {selectedChangedList.length > 0 && (
                    <strong className="text-blue-700">Cập nhật {selectedChangedList.length}</strong>
                  )}
                  {' '}người lao động
                  {selectedUnchangedList.length > 0 && (
                    <span className="text-slate-500 font-normal">
                      {' '}(bỏ qua {selectedUnchangedList.length} dòng không đổi)
                    </span>
                  )}
                  .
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
              <span>{confirmButtonLabel}</span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
