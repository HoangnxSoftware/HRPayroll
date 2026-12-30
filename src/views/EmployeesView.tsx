import React, { useState, useRef, useMemo, useEffect } from 'react';
import { 
  Users, 
  UserPlus, 
  Search, 
  Filter, 
  Download, 
  Upload, 
  Edit3, 
  Trash2, 
  FileSpreadsheet, 
  CheckCircle2, 
  CreditCard,
  Building,
  Phone,
  Mail,
  Printer,
  Check,
  X,
  AlertTriangle,
  FileText,
  History,
  Clock,
  Plus,
  Save,
  TrendingUp,
  ArrowUpDown,
  ArrowUp,
  ArrowDown,
  ChevronUp,
  ChevronDown,
  MoveVertical,
  ShieldAlert
} from 'lucide-react';
import { Employee, Department, Position, SystemSettings, WorkHistoryItem, WorkStatus, SalaryCalculationBasis, InsuranceRecord } from '../types';
import { buildDepartmentHierarchy, getDepartmentDescendantIdSet, getDepartmentOptionLabel } from '../utils/departmentHelper';
import {
  formatVND,
  getEmployeeWorkStatusDetails,
  syncEmployeeWorkHistory,
  getEffectiveInsuranceSalaryForPeriod,
  normalizeToMonthKey,
  findPeriodOverlaps,
  findCandidatePeriodOverlaps,
  PeriodOverlapAnalysis
} from '../utils/payrollCalculator';
import { exportEmployeesToExcel, downloadEmployeeTemplate, readEmployeeExcel, ParsedEmployeeImportRow } from '../utils/excelHelper';
import { useAuthRole } from '../context/AuthRoleContext';
import { PrintEmployeesModal } from '../components/PrintEmployeesModal';
import { PrintBatchContractsModal, DocumentType } from '../components/PrintBatchContractsModal';
import { EmployeeImportPreviewModal, EmployeeImportConfirmPayload } from '../components/EmployeeImportPreviewModal';
import { PeriodOverlapAlert } from '../components/PeriodOverlapAlert';
import { BulkWorkHistoryModal } from '../components/BulkWorkHistoryModal';

interface EmployeesViewProps {
  employees: Employee[];
  departments: Department[];
  positions: Position[];
  settings?: SystemSettings;
  insurances?: InsuranceRecord[];
  onAddEmployee: () => void;
  onEditEmployee: (employee: Employee) => void;
  onDeleteEmployee: (id: string) => void;
  onBatchDeleteEmployees?: (ids: string[]) => void;
  onImportEmployees: (payload: EmployeeImportConfirmPayload) => void;
  onUpdateEmployeeSalary?: (employeeId: string, newSalary: number) => void;
  onUpdateEmployee?: (employee: Employee) => void;
  onBatchUpdateEmployees?: (employees: Employee[], summaryDetail?: string) => void;
  onUpdateSettings?: (newSettings: SystemSettings) => void;
  onReorderEmployees?: (newEmployees: Employee[]) => void;
}

export const EmployeesView: React.FC<EmployeesViewProps> = ({
  employees,
  departments,
  positions,
  settings,
  insurances,
  onAddEmployee,
  onEditEmployee,
  onDeleteEmployee,
  onBatchDeleteEmployees,
  onImportEmployees,
  onUpdateEmployeeSalary,
  onUpdateEmployee,
  onBatchUpdateEmployees,
  onUpdateSettings,
  onReorderEmployees
}) => {
  const { currentUserRole, canEditEmployees, canExportData } = useAuthRole();
  const isAdmin = currentUserRole === 'admin';
  const fileInputRef = useRef<HTMLInputElement>(null);

  const [isPrintModalOpen, setIsPrintModalOpen] = useState(false);
  const [searchTerm, setSearchTerm] = useState('');
  const [filterDepartment, setFilterDepartment] = useState('all');
  const [filterStatus, setFilterStatus] = useState('all');
  const [filterDuplicateCccdOnly, setFilterDuplicateCccdOnly] = useState(false);
  const [importNotification, setImportNotification] = useState<string | null>(null);
  const [batchErrorNotice, setBatchErrorNotice] = useState<string | null>(null);
  const [isBatchDeleteModalOpen, setIsBatchDeleteModalOpen] = useState(false);
  const [hasDownloadedEmpBackup, setHasDownloadedEmpBackup] = useState(false);
  const [importPreviewState, setImportPreviewState] = useState<{
    isOpen: boolean;
    fileName: string;
    rows: ParsedEmployeeImportRow[];
  }>({
    isOpen: false,
    fileName: '',
    rows: []
  });

  // In hàng loạt hợp đồng lao động & cam kết thu nhập
  const [isBatchContractsModalOpen, setIsBatchContractsModalOpen] = useState(false);
  const [batchModalSelectedIds, setBatchModalSelectedIds] = useState<string[]>([]);
  const [batchModalInitialDocType, setBatchModalInitialDocType] = useState<DocumentType>('contract');
  const [selectedEmpIds, setSelectedEmpIds] = useState<Set<string>>(new Set());
  const [isBulkWorkHistoryOpen, setIsBulkWorkHistoryOpen] = useState(false);
  const [bulkNotice, setBulkNotice] = useState<string | null>(null);
  const [periodContractOverride, setPeriodContractOverride] = useState<{
    item: WorkHistoryItem;
    matchedInsSalary: number;
  } | null>(null);

  // Chỉnh sửa nhanh mức lương đến hàng đơn vị (vd: 525.454 hoặc 525454)
  const [editingSalaryEmpId, setEditingSalaryEmpId] = useState<string | null>(null);
  const [salaryInputText, setSalaryInputText] = useState<string>('');

  // Sắp xếp danh sách người lao động
  type EmployeeSortField = 'none' | 'employeeCode' | 'fullName' | 'idCardNumber' | 'department' | 'position' | 'workStatus';
  const [sortField, setSortField] = useState<EmployeeSortField>('none');
  const [sortDirection, setSortDirection] = useState<'asc' | 'desc'>('asc');

  const handleToggleSort = (field: EmployeeSortField) => {
    if (sortField === field) {
      if (sortDirection === 'asc') {
        setSortDirection('desc');
      } else {
        setSortField('none');
        setSortDirection('asc');
      }
    } else {
      setSortField(field);
      setSortDirection('asc');
    }
  };

  // Thay đổi vị trí người lao động
  const handleMoveEmployee = (empId: string, direction: 'up' | 'down') => {
    const currentIndex = employees.findIndex(e => e.id === empId);
    if (currentIndex === -1) return;
    const targetIndex = direction === 'up' ? currentIndex - 1 : currentIndex + 1;
    if (targetIndex < 0 || targetIndex >= employees.length) return;

    const newEmployees = [...employees];
    const [moved] = newEmployees.splice(currentIndex, 1);
    newEmployees.splice(targetIndex, 0, moved);

    // Khi di chuyển thủ công, trả về thứ tự tùy chỉnh
    setSortField('none');
    onReorderEmployees?.(newEmployees);
  };

  const handleSaveCurrentSortAsDefault = (sortedList: Employee[]) => {
    if (onReorderEmployees) {
      onReorderEmployees(sortedList);
      setSortField('none');
      setImportNotification('Đã lưu thứ tự sắp xếp hiện tại làm vị trí mặc định của danh sách nhân sự!');
      setTimeout(() => setImportNotification(null), 3500);
    }
  };

  // 1. PHÁT HIỆN LAO ĐỘNG TRÙNG SỐ CĂN CƯỚC CÔNG DÂN (CCCD)
  const duplicateCccdMap = useMemo(() => {
    const counts = new Map<string, number>();
    employees.forEach(emp => {
      const cccd = (emp.idCardNumber || '').trim();
      if (cccd) {
        counts.set(cccd, (counts.get(cccd) || 0) + 1);
      }
    });
    return counts;
  }, [employees]);

  const duplicateCccdSet = useMemo(() => {
    const set = new Set<string>();
    duplicateCccdMap.forEach((count, cccd) => {
      if (count > 1) set.add(cccd);
    });
    return set;
  }, [duplicateCccdMap]);

  const totalDuplicateEmployees = useMemo(() => {
    return employees.filter(e => {
      const cccd = (e.idCardNumber || '').trim();
      return cccd && duplicateCccdSet.has(cccd);
    }).length;
  }, [employees, duplicateCccdSet]);

  const startEditSalary = (emp: Employee) => {
    setEditingSalaryEmpId(emp.id);
    setSalaryInputText(new Intl.NumberFormat('vi-VN').format(emp.baseSalary || 0));
  };

  const cancelEditSalary = () => {
    setEditingSalaryEmpId(null);
    setSalaryInputText('');
  };

  const saveEditSalary = (empId: string) => {
    const digitsOnly = salaryInputText.replace(/[^\d]/g, '');
    const newSalary = digitsOnly ? parseInt(digitsOnly, 10) : 0;
    if (onUpdateEmployeeSalary) {
      onUpdateEmployeeSalary(empId, newSalary);
    } else {
      const target = employees.find(e => e.id === empId);
      if (target) {
        onEditEmployee({ ...target, baseSalary: newSalary });
      }
    }
    setEditingSalaryEmpId(null);
  };

  const depMap = new Map(departments.map(d => [d.id, d.name]));
  const posMap = new Map(positions.map(p => [p.id, p.name]));

  // Quản lý quá trình làm việc / lịch sử công tác qua các thời kỳ (tương tự Quá trình đóng BHXH)
  const [workHistoryTarget, setWorkHistoryTarget] = useState<Employee | null>(null);
  const [workHistoryForm, setWorkHistoryForm] = useState<{
    editingId: string | null;
    fromMonth: string;
    toMonth: string;
    isOngoing: boolean;
    departmentId: string;
    positionId: string;
    workStatus: WorkStatus;
    salaryBasis: SalaryCalculationBasis;
    baseSalary: number;
    salaryPercent: number;
    hourlyRate: number;
    transferLocation: string;
    note: string;
  }>({
    editingId: null,
    fromMonth: new Date().toISOString().slice(0, 7),
    toMonth: '',
    isOngoing: true,
    departmentId: departments[0]?.id || '',
    positionId: positions[0]?.id || '',
    workStatus: 'active',
    salaryBasis: 'monthly',
    baseSalary: 10000000,
    salaryPercent: 100,
    hourlyRate: 50000,
    transferLocation: '',
    note: ''
  });
  const [workHistorySuccessMsg, setWorkHistorySuccessMsg] = useState<string | null>(null);
  const [workHistoryErrorMsg, setWorkHistoryErrorMsg] = useState<string | null>(null);
  const [confirmWorkHistoryOverlap, setConfirmWorkHistoryOverlap] = useState(false);
  const [deleteWorkHistoryModal, setDeleteWorkHistoryModal] = useState<{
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

  // Phát hiện trùng thời gian trong quá trình làm việc của từng người lao động
  const employeeWorkHistoryOverlapMap = useMemo(() => {
    const map = new Map<string, PeriodOverlapAnalysis<WorkHistoryItem>>();
    employees.forEach(emp => {
      if (emp.workHistory && emp.workHistory.length >= 2) {
        const analysis = findPeriodOverlaps(
          emp.workHistory,
          h => `${normalizeToMonthKey(h.fromMonth) || h.fromMonth} → ${h.toMonth ? (normalizeToMonthKey(h.toMonth) || h.toMonth) : 'Nay'}`
        );
        if (analysis.hasOverlap) {
          map.set(emp.id, analysis);
        }
      }
    });
    return map;
  }, [employees]);

  const employeesWithOverlappingHistory = useMemo(
    () => employees.filter(e => employeeWorkHistoryOverlapMap.has(e.id)),
    [employees, employeeWorkHistoryOverlapMap]
  );

  useEffect(() => {
    if (workHistoryTarget) {
      const fresh = employees.find(e => e.id === workHistoryTarget.id);
      if (fresh && fresh !== workHistoryTarget) {
        setWorkHistoryTarget(fresh);
      }
    }
  }, [employees]);

  const targetHistory: WorkHistoryItem[] = useMemo(() => {
    if (!workHistoryTarget) return [];
    if (workHistoryTarget.workHistory && workHistoryTarget.workHistory.length > 0) {
      return [...workHistoryTarget.workHistory].sort((a, b) => (a.fromMonth || '').localeCompare(b.fromMonth || ''));
    }
    return [];
  }, [workHistoryTarget]);

  const workHistoryTableOverlaps = useMemo(
    () => findPeriodOverlaps(
      targetHistory,
      h => `${normalizeToMonthKey(h.fromMonth) || h.fromMonth} → ${h.toMonth ? (normalizeToMonthKey(h.toMonth) || h.toMonth) : 'Nay'}`
    ),
    [targetHistory]
  );

  const workHistoryCandidateOverlaps = useMemo(() => {
    if (!workHistoryTarget) return { hasOverlap: false, conflicts: [], summaryMessage: '' };
    return findCandidatePeriodOverlaps(
      workHistoryTarget.workHistory,
      {
        id: workHistoryForm.editingId,
        fromMonth: workHistoryForm.fromMonth,
        toMonth: workHistoryForm.toMonth,
        isOngoing: workHistoryForm.isOngoing
      },
      h => `${normalizeToMonthKey(h.fromMonth) || h.fromMonth} → ${h.toMonth ? (normalizeToMonthKey(h.toMonth) || h.toMonth) : 'Nay'}`
    );
  }, [workHistoryTarget, workHistoryForm.editingId, workHistoryForm.fromMonth, workHistoryForm.toMonth, workHistoryForm.isOngoing]);

  const resetWorkHistoryForm = () => {
    if (!workHistoryTarget) return;
    setWorkHistoryErrorMsg(null);
    setConfirmWorkHistoryOverlap(false);
    setWorkHistoryForm({
      editingId: null,
      fromMonth: new Date().toISOString().slice(0, 7),
      toMonth: '',
      isOngoing: true,
      departmentId: workHistoryTarget.departmentId || departments[0]?.id || '',
      positionId: workHistoryTarget.positionId || positions[0]?.id || '',
      workStatus: workHistoryTarget.workStatus || 'active',
      salaryBasis: workHistoryTarget.salaryBasis || 'monthly',
      baseSalary: workHistoryTarget.baseSalary || 10000000,
      salaryPercent: workHistoryTarget.salaryPercent ?? 100,
      hourlyRate: workHistoryTarget.hourlyRate || 50000,
      transferLocation: workHistoryTarget.transferLocation || '',
      note: ''
    });
  };

  const handleOpenWorkHistory = (emp: Employee) => {
    setWorkHistoryTarget(emp);
    setWorkHistorySuccessMsg(null);
    setWorkHistoryErrorMsg(null);
    setConfirmWorkHistoryOverlap(false);
    setWorkHistoryForm({
      editingId: null,
      fromMonth: emp.startDate ? emp.startDate.slice(0, 7) : new Date().toISOString().slice(0, 7),
      toMonth: '',
      isOngoing: true,
      departmentId: emp.departmentId || departments[0]?.id || '',
      positionId: emp.positionId || positions[0]?.id || '',
      workStatus: emp.workStatus || 'active',
      salaryBasis: emp.salaryBasis || 'monthly',
      baseSalary: emp.baseSalary || 10000000,
      salaryPercent: emp.salaryPercent ?? 100,
      hourlyRate: emp.hourlyRate || 50000,
      transferLocation: emp.transferLocation || '',
      note: ''
    });
  };

  const handleEditWorkHistoryItem = (item: WorkHistoryItem) => {
    setWorkHistoryErrorMsg(null);
    setConfirmWorkHistoryOverlap(false);
    setWorkHistoryForm({
      editingId: item.id,
      fromMonth: item.fromMonth ? (normalizeToMonthKey(item.fromMonth) || item.fromMonth.slice(0, 7)) : '',
      toMonth: item.toMonth ? (normalizeToMonthKey(item.toMonth) || item.toMonth.slice(0, 7)) : '',
      isOngoing: !item.toMonth,
      departmentId: item.departmentId,
      positionId: item.positionId,
      workStatus: item.workStatus,
      salaryBasis: item.salaryBasis,
      baseSalary: item.baseSalary,
      salaryPercent: item.salaryPercent ?? 100,
      hourlyRate: item.hourlyRate || 50000,
      transferLocation: item.transferLocation || '',
      note: item.note || ''
    });
    setWorkHistorySuccessMsg(null);
  };

  const commitSaveWorkHistoryItem = () => {
    if (!workHistoryTarget) return;
    const fromKey = normalizeToMonthKey(workHistoryForm.fromMonth) || workHistoryForm.fromMonth;
    const toKey = workHistoryForm.isOngoing
      ? undefined
      : (normalizeToMonthKey(workHistoryForm.toMonth) || workHistoryForm.toMonth || undefined);

    const newItem: WorkHistoryItem = {
      id: workHistoryForm.editingId || `wh-${workHistoryTarget.id}-${Date.now()}`,
      fromMonth: fromKey,
      toMonth: toKey,
      departmentId: workHistoryForm.departmentId,
      positionId: workHistoryForm.positionId,
      workStatus: workHistoryForm.workStatus,
      salaryBasis: workHistoryForm.salaryBasis,
      baseSalary: Number(workHistoryForm.baseSalary) || 0,
      salaryPercent: Number(workHistoryForm.salaryPercent) || 100,
      hourlyRate: Number(workHistoryForm.hourlyRate) || 0,
      transferLocation: workHistoryForm.transferLocation || undefined,
      note: workHistoryForm.note || undefined
    };

    const currentHistory = workHistoryTarget.workHistory ? [...workHistoryTarget.workHistory] : [];
    let updatedHistory: WorkHistoryItem[] = [];

    if (workHistoryForm.editingId) {
      updatedHistory = currentHistory.map(h => h.id === workHistoryForm.editingId ? newItem : h);
    } else {
      updatedHistory = [...currentHistory, newItem];
    }

    updatedHistory.sort((a, b) => (a.fromMonth || '').localeCompare(b.fromMonth || ''));

    // Tự động kiểm tra và thêm trạng thái chính thức kế tiếp nếu giai đoạn thử việc/điều chuyển/thai sản vừa lưu đã kết thúc
    const autoSyncedHistory = syncEmployeeWorkHistory({
      ...workHistoryTarget,
      workHistory: updatedHistory
    });

    // Nếu giai đoạn này đang áp dụng đến nay -> cập nhật thông tin hiện hành của nhân viên
    let updatedEmp: Employee = {
      ...workHistoryTarget,
      workHistory: autoSyncedHistory
    };

    if (workHistoryForm.isOngoing) {
      updatedEmp = {
        ...updatedEmp,
        departmentId: newItem.departmentId,
        positionId: newItem.positionId,
        workStatus: newItem.workStatus,
        salaryBasis: newItem.salaryBasis,
        baseSalary: newItem.baseSalary,
        salaryPercent: newItem.salaryPercent,
        hourlyRate: newItem.hourlyRate,
        transferLocation: newItem.transferLocation
      };
    }

    setWorkHistoryTarget(updatedEmp);
    if (onUpdateEmployee) {
      onUpdateEmployee(updatedEmp);
    }

    setWorkHistoryErrorMsg(null);
    setConfirmWorkHistoryOverlap(false);
    setWorkHistorySuccessMsg(workHistoryForm.editingId ? 'Đã cập nhật giai đoạn thành công!' : 'Đã thêm mới giai đoạn công tác thành công!');
    resetWorkHistoryForm();
    setTimeout(() => setWorkHistorySuccessMsg(null), 3000);
  };

  const handleSaveWorkHistoryItem = (e: React.FormEvent) => {
    e.preventDefault();
    if (!workHistoryTarget) return;

    const fromKey = normalizeToMonthKey(workHistoryForm.fromMonth);
    const toKey = workHistoryForm.isOngoing ? '' : normalizeToMonthKey(workHistoryForm.toMonth);
    if (!fromKey) {
      setWorkHistoryErrorMsg('Vui lòng chọn tháng bắt đầu hợp lệ.');
      return;
    }
    if (!workHistoryForm.isOngoing && !toKey) {
      setWorkHistoryErrorMsg('Vui lòng chọn tháng kết thúc hoặc tích chọn "Đang áp dụng đến nay".');
      return;
    }
    if (toKey && toKey < fromKey) {
      setWorkHistoryErrorMsg('Tháng kết thúc phải lớn hơn hoặc bằng tháng bắt đầu.');
      return;
    }
    setWorkHistoryErrorMsg(null);

    if (workHistoryCandidateOverlaps.hasOverlap && !confirmWorkHistoryOverlap) {
      setConfirmWorkHistoryOverlap(true);
      return;
    }

    commitSaveWorkHistoryItem();
  };

  const handleRequestDeleteWorkHistoryItem = (item: WorkHistoryItem, index: number) => {
    setDeleteWorkHistoryModal({
      isOpen: true,
      itemId: item.id || `wh-${index}`,
      itemIndex: index,
      periodLabel: `${item.fromMonth} → ${item.toMonth || 'Đến nay'} (${posMap.get(item.positionId) || item.positionId})`
    });
  };

  const confirmDeleteWorkHistoryItem = () => {
    if (!workHistoryTarget) return;
    const { itemId, itemIndex } = deleteWorkHistoryModal;
    if (!itemId && itemIndex === null) return;

    const currentHistory = workHistoryTarget.workHistory ? [...workHistoryTarget.workHistory] : [];
    const updatedHistory = currentHistory.filter((h, idx) => {
      if (itemIndex !== null && idx === itemIndex) return false;
      if (itemId && h.id && h.id === itemId) return false;
      return true;
    });

    const updatedEmp: Employee = {
      ...workHistoryTarget,
      workHistory: updatedHistory
    };

    setWorkHistoryTarget(updatedEmp);
    if (onUpdateEmployee) {
      onUpdateEmployee(updatedEmp);
    }

    setDeleteWorkHistoryModal({ isOpen: false, itemId: null, itemIndex: null, periodLabel: '' });
    setWorkHistorySuccessMsg('Đã xóa giai đoạn quá trình làm việc thành công!');
    setTimeout(() => setWorkHistorySuccessMsg(null), 3000);
  };

  // In Hợp đồng lao động theo từng giai đoạn & đối chiếu mức đóng BHXH
  const handlePrintContractForPeriod = (item: WorkHistoryItem) => {
    if (!workHistoryTarget) return;
    // Đối chiếu mức đóng BHXH từ Quá trình đóng BHXH (insurance.history) theo chuẩn hóa tháng
    const matchingIns = insurances?.find(i => i.employeeId === workHistoryTarget.id);
    const matchedInsSalary = getEffectiveInsuranceSalaryForPeriod(
      matchingIns,
      workHistoryTarget,
      item.fromMonth,
      item.baseSalary
    );

    setPeriodContractOverride({
      item,
      matchedInsSalary
    });
    setBatchModalSelectedIds([workHistoryTarget.id]);
    setBatchModalInitialDocType('contract');
    setIsBatchContractsModalOpen(true);
  };

  const filterDeptIdSet = useMemo(
    () => (filterDepartment === 'all' ? null : getDepartmentDescendantIdSet(departments, filterDepartment)),
    [departments, filterDepartment]
  );

  const baseFilteredEmployees = employees.filter(emp => {
    const matchSearch = 
      emp.fullName.toLowerCase().includes(searchTerm.toLowerCase()) ||
      emp.employeeCode.toLowerCase().includes(searchTerm.toLowerCase()) ||
      emp.idCardNumber.includes(searchTerm) ||
      (emp.phoneNumber && emp.phoneNumber.includes(searchTerm));

    const matchDep = !filterDeptIdSet || filterDeptIdSet.has(emp.departmentId);
    const matchStatus = filterStatus === 'all' || emp.workStatus === filterStatus;
    const matchDupe = !filterDuplicateCccdOnly || duplicateCccdSet.has((emp.idCardNumber || '').trim());

    return matchSearch && matchDep && matchStatus && matchDupe;
  });

  const sortedEmployees = useMemo(() => {
    if (sortField === 'none') return baseFilteredEmployees;

    return [...baseFilteredEmployees].sort((a, b) => {
      let cmp = 0;
      if (sortField === 'employeeCode') {
        cmp = a.employeeCode.localeCompare(b.employeeCode, 'vi', { numeric: true });
      } else if (sortField === 'fullName') {
        cmp = a.fullName.localeCompare(b.fullName, 'vi');
      } else if (sortField === 'idCardNumber') {
        cmp = (a.idCardNumber || '').localeCompare(b.idCardNumber || '', 'vi', { numeric: true });
      } else if (sortField === 'department') {
        const depA = depMap.get(a.departmentId) || '';
        const depB = depMap.get(b.departmentId) || '';
        cmp = depA.localeCompare(depB, 'vi');
      } else if (sortField === 'position') {
        const posA = posMap.get(a.positionId) || '';
        const posB = posMap.get(b.positionId) || '';
        cmp = posA.localeCompare(posB, 'vi');
      } else if (sortField === 'workStatus') {
        const statusA = a.workStatus || 'active';
        const statusB = b.workStatus || 'active';
        cmp = statusA.localeCompare(statusB, 'vi');
      }
      return sortDirection === 'asc' ? cmp : -cmp;
    });
  }, [baseFilteredEmployees, sortField, sortDirection, depMap, posMap]);

  const filteredEmployees = sortedEmployees;



  const toggleSelectEmp = (id: string) => {
    setSelectedEmpIds(prev => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const selectAllFiltered = () => {
    if (selectedEmpIds.size === filteredEmployees.length && filteredEmployees.length > 0) {
      setSelectedEmpIds(new Set());
    } else {
      setSelectedEmpIds(new Set(filteredEmployees.map(e => e.id)));
    }
  };

  const handleOpenBatchPrint = (employeeIds?: string[], docType: DocumentType = 'contract') => {
    if (employeeIds && employeeIds.length > 0) {
      setBatchModalSelectedIds(employeeIds);
    } else if (selectedEmpIds.size > 0) {
      setBatchModalSelectedIds(Array.from(selectedEmpIds));
    } else {
      setBatchModalSelectedIds(filteredEmployees.map(e => e.id));
    }
    setBatchModalInitialDocType(docType);
    setIsBatchContractsModalOpen(true);
  };

  const handleExportExcel = () => {
    exportEmployeesToExcel(filteredEmployees, departments, positions);
  };

  const handleOpenBatchDeleteModal = () => {
    if (!isAdmin) {
      setBatchErrorNotice('Chỉ tài khoản Admin mới được phép thực hiện chức năng xóa hàng loạt người lao động.');
      window.setTimeout(() => setBatchErrorNotice(null), 4500);
      return;
    }
    if (selectedEmpIds.size === 0) {
      setBatchErrorNotice('Vui lòng tích chọn ít nhất 1 người lao động trong danh sách bên dưới trước khi bấm Xóa hàng loạt.');
      window.setTimeout(() => setBatchErrorNotice(null), 4500);
      return;
    }
    setBatchErrorNotice(null);
    setHasDownloadedEmpBackup(false);
    setIsBatchDeleteModalOpen(true);
  };

  const handleDownloadEmpBackupBeforeDelete = () => {
    exportEmployeesToExcel(employees, departments, positions);
    setHasDownloadedEmpBackup(true);
  };

  const handleConfirmBatchDeleteEmployees = () => {
    if (!isAdmin || !hasDownloadedEmpBackup || selectedEmpIds.size === 0) return;
    const idsToDelete = Array.from(selectedEmpIds);
    if (onBatchDeleteEmployees) {
      onBatchDeleteEmployees(idsToDelete);
    } else {
      idsToDelete.forEach(id => onDeleteEmployee(id));
    }
    setSelectedEmpIds(new Set());
    setIsBatchDeleteModalOpen(false);
    setHasDownloadedEmpBackup(false);
    setImportNotification(`Đã xóa hàng loạt thành công ${idsToDelete.length} người lao động và các dữ liệu liên quan!`);
    window.setTimeout(() => setImportNotification(null), 4500);
  };

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    try {
      const parsedRows = await readEmployeeExcel(file, departments, positions);
      if (parsedRows.length === 0) {
        setBatchErrorNotice('Không tìm thấy dữ liệu nhân viên hợp lệ trong file Excel đã chọn.');
        window.setTimeout(() => setBatchErrorNotice(null), 5000);
        return;
      }
      setBatchErrorNotice(null);
      setImportPreviewState({
        isOpen: true,
        fileName: file.name,
        rows: parsedRows
      });
    } catch (err: any) {
      setBatchErrorNotice(`Lỗi khi đọc file Excel: ${err?.message || 'Định dạng tệp không hợp lệ'}`);
      window.setTimeout(() => setBatchErrorNotice(null), 5000);
    } finally {
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const handleConfirmImportFromPreview = (payload: EmployeeImportConfirmPayload) => {
    const addedCount = payload.newEmployees.length;
    const updatedCount = payload.updatedEmployees.length;
    if (addedCount === 0 && updatedCount === 0) return;

    onImportEmployees(payload);
    setImportPreviewState({ isOpen: false, fileName: '', rows: [] });

    const parts: string[] = [];
    if (addedCount > 0) parts.push(`thêm mới ${addedCount} nhân viên`);
    if (updatedCount > 0) parts.push(`cập nhật ${updatedCount} nhân viên`);
    setImportNotification(`Đã ${parts.join(' và ')} từ file Excel!`);
    window.setTimeout(() => setImportNotification(null), 5000);
  };

  return (
    <div className="space-y-6">
      {/* Top Header Actions */}
      <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-4 bg-white p-5 rounded-2xl border border-slate-200 shadow-xs">
        <div>
          <h2 className="text-xl font-black text-slate-900 tracking-tight">Hồ Sơ & Danh Sách Người Lao Động</h2>
          <p className="text-xs text-slate-500 mt-0.5">
            Quản lý thông tin định danh, CCCD, chức vụ, mức lương và mã nhân viên tự động
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {/* Hidden File Input for Excel Import */}
          <input
            type="file"
            ref={fileInputRef}
            onChange={handleFileChange}
            accept=".xlsx, .xls, .csv"
            className="hidden"
          />

          {canEditEmployees && (
            <>
              <button
                onClick={() => fileInputRef.current?.click()}
                className="flex items-center gap-1.5 px-3 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold text-xs rounded-xl transition-colors cursor-pointer"
                title="Nhập danh sách từ Excel"
              >
                <Upload className="w-4 h-4 text-slate-500" />
                <span>Nhập Excel</span>
              </button>

              <button
                onClick={downloadEmployeeTemplate}
                className="flex items-center gap-1.5 px-3 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold text-xs rounded-xl transition-colors cursor-pointer"
                title="Tải mẫu Excel chuẩn để nhập liệu"
              >
                <FileSpreadsheet className="w-4 h-4 text-emerald-600" />
                <span>Tải Mẫu Excel</span>
              </button>
            </>
          )}

          {canExportData && (
            <>
              {/* In Hàng Loạt Hợp Đồng Lao Động & Bản Cam Kết Thu Nhập */}
              <button
                onClick={() => handleOpenBatchPrint()}
                className="flex items-center gap-1.5 px-3.5 py-2 bg-gradient-to-r from-emerald-600 to-teal-600 hover:from-emerald-700 hover:to-teal-700 text-white font-bold text-xs rounded-xl shadow-xs transition-all cursor-pointer"
                title="In hàng loạt Hợp đồng lao động, Bản cam kết thu nhập theo mẫu (có thể chỉnh sửa mẫu)"
              >
                <FileText className="w-4 h-4" />
                <span>In Hợp Đồng & Cam Kết</span>
              </button>

              <button
                onClick={() => setIsPrintModalOpen(true)}
                className="flex items-center gap-1.5 px-3.5 py-2 bg-slate-100 hover:bg-slate-200 text-slate-800 border border-slate-300 font-semibold text-xs rounded-xl transition-colors cursor-pointer"
                title="In danh sách người lao động"
              >
                <Printer className="w-4 h-4 text-emerald-600" />
                <span>In Danh Sách</span>
              </button>

              <button
                onClick={handleExportExcel}
                className="flex items-center gap-1.5 px-3.5 py-2 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 border border-emerald-200 font-semibold text-xs rounded-xl transition-colors cursor-pointer"
              >
                <Download className="w-4 h-4 text-emerald-600" />
                <span>Xuất Excel</span>
              </button>
            </>
          )}

          {canEditEmployees && (
            <button
              onClick={onAddEmployee}
              className="flex items-center gap-1.5 px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white font-semibold text-xs rounded-xl shadow-xs transition-colors cursor-pointer"
            >
              <UserPlus className="w-4 h-4" />
              <span>Thêm Nhân Viên</span>
            </button>
          )}

          {isAdmin && (
            <button
              type="button"
              onClick={handleOpenBatchDeleteModal}
              className={`flex items-center gap-1.5 px-3.5 py-2 font-bold text-xs rounded-xl border transition-colors cursor-pointer ${
                selectedEmpIds.size > 0
                  ? 'bg-rose-600 hover:bg-rose-700 text-white border-rose-700 shadow-xs'
                  : 'bg-rose-50 hover:bg-rose-100 text-rose-700 border-rose-200'
              }`}
              title="Tích chọn nhiều người lao động để xóa hàng loạt (Chỉ dành cho Admin)"
            >
              <Trash2 className="w-4 h-4" />
              <span>Xóa Hàng Loạt{selectedEmpIds.size > 0 ? ` (${selectedEmpIds.size})` : ''}</span>
            </button>
          )}
        </div>
      </div>

      {importNotification && (
        <div className="p-4 bg-emerald-50 border border-emerald-200 text-emerald-800 rounded-xl text-xs font-semibold flex items-center gap-2 animate-in fade-in">
          <CheckCircle2 className="w-4 h-4 text-emerald-600" />
          <span>{importNotification}</span>
        </div>
      )}

      {batchErrorNotice && (
        <div className="p-3.5 bg-rose-50 border border-rose-200 text-rose-800 rounded-xl text-xs font-semibold flex items-center justify-between gap-2 animate-in fade-in">
          <div className="flex items-center gap-2">
            <AlertTriangle className="w-4 h-4 text-rose-600 shrink-0" />
            <span>{batchErrorNotice}</span>
          </div>
          <button
            type="button"
            onClick={() => setBatchErrorNotice(null)}
            className="p-1 hover:bg-white/70 rounded-lg cursor-pointer"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* CẢNH BÁO BÔI ĐỎ LAO ĐỘNG TRÙNG SỐ CĂN CƯỚC CÔNG DÂN (CCCD) */}
      {totalDuplicateEmployees > 0 && (
        <div className="p-4 bg-red-50 border-2 border-red-300 rounded-2xl flex flex-wrap items-center justify-between gap-3 text-xs text-red-950 shadow-2xs">
          <div className="flex items-center gap-3">
            <div className="p-2.5 bg-red-600 text-white rounded-xl shadow-xs shrink-0">
              <AlertTriangle className="w-5 h-5" />
            </div>
            <div>
              <div className="font-bold text-sm text-red-900 flex items-center gap-2">
                <span>Cảnh báo: Có {totalDuplicateEmployees} người lao động trùng số Căn cước công dân (CCCD)!</span>
                <span className="px-2 py-0.5 bg-red-200 text-red-900 font-bold rounded-full text-[11px] border border-red-300">
                  Đã bôi đỏ trên danh sách
                </span>
              </div>
              <p className="text-[11px] text-red-700 mt-0.5">
                Các hồ sơ trùng số CCCD có thể gây sai sót khi kê khai Thuế TNCN, đóng BHXH hoặc ký hợp đồng lao động. Hãy kiểm tra và điều chỉnh kịp thời.
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => setFilterDuplicateCccdOnly(!filterDuplicateCccdOnly)}
              className={`px-3.5 py-2 rounded-xl font-bold transition-all cursor-pointer text-xs flex items-center gap-1.5 shadow-2xs ${
                filterDuplicateCccdOnly 
                  ? 'bg-red-700 text-white hover:bg-red-800' 
                  : 'bg-white hover:bg-red-100 text-red-800 border border-red-300'
              }`}
            >
              <AlertTriangle className="w-3.5 h-3.5" />
              <span>{filterDuplicateCccdOnly ? 'Xem tất cả nhân viên' : `Chỉ xem ${totalDuplicateEmployees} người trùng CCCD`}</span>
            </button>
          </div>
        </div>
      )}

      {/* CẢNH BÁO TRÙNG THỜI GIAN QUÁ TRÌNH LÀM VIỆC */}
      {employeesWithOverlappingHistory.length > 0 && (
        <PeriodOverlapAlert
          title={`Cảnh báo: Có ${employeesWithOverlappingHistory.length} người lao động bị trùng thời gian trong Quá trình làm việc`}
          message="Thời gian giữa các giai đoạn công tác bị trùng lặp có thể làm sai lệch trạng thái chấm công, phòng ban hoặc mức lương áp dụng theo tháng:"
          details={employeesWithOverlappingHistory.map(e => {
            const ov = employeeWorkHistoryOverlapMap.get(e.id);
            return `${e.fullName} (${e.employeeCode}): ${ov?.summaryMessage || 'Có giai đoạn trùng'}`;
          })}
        />
      )}

      {/* Filter and Search Bar */}
      <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-xs grid grid-cols-1 md:grid-cols-5 gap-3 text-xs">
        <div className="md:col-span-2 relative">
          <Search className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
          <input
            type="text"
            placeholder="Tìm theo Tên, Mã NV, Số CCCD, Số điện thoại..."
            value={searchTerm}
            onChange={e => setSearchTerm(e.target.value)}
            className="w-full pl-9 pr-3 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 focus:outline-none"
          />
        </div>

        <div>
          <select
            value={filterDepartment}
            onChange={e => setFilterDepartment(e.target.value)}
            className="w-full px-3 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 focus:outline-none"
          >
            <option value="all">Tất cả phòng ban</option>
            {buildDepartmentHierarchy(departments).map(item => (
              <option key={item.department.id} value={item.department.id}>
                {getDepartmentOptionLabel(item)}
              </option>
            ))}
          </select>
        </div>

        <div>
          <select
            value={filterStatus}
            onChange={e => setFilterStatus(e.target.value)}
            className="w-full px-3 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 focus:outline-none"
          >
            <option value="all">Tất cả trạng thái</option>
            <option value="active">Đang làm việc</option>
            <option value="probation">Thử việc</option>
            <option value="resigned">Đã nghỉ việc</option>
            <option value="transferred">Điều chuyển</option>
            <option value="maternity">Nghỉ thai sản</option>
          </select>
        </div>

        {/* Sắp xếp danh sách */}
        <div className="flex items-center gap-1.5 bg-slate-50 border border-slate-300 rounded-lg px-2.5 py-1.5">
          <ArrowUpDown className="w-3.5 h-3.5 text-slate-500 shrink-0" />
          <span className="text-[11px] font-bold text-slate-600 whitespace-nowrap">Sắp xếp:</span>
          <select
            value={sortField}
            onChange={e => setSortField(e.target.value as any)}
            className="bg-transparent text-xs font-semibold text-slate-800 focus:outline-none cursor-pointer flex-1"
          >
            <option value="none">Thứ tự tùy chỉnh (Mặc định)</option>
            <option value="employeeCode">Mã NV</option>
            <option value="fullName">Họ và Tên</option>
            <option value="idCardNumber">Số CCCD / MST</option>
            <option value="department">Phòng Ban</option>
            <option value="position">Chức Vụ</option>
            <option value="workStatus">Trạng Thái Làm Việc</option>
          </select>
          {sortField !== 'none' && (
            <button
              type="button"
              onClick={() => setSortDirection(prev => prev === 'asc' ? 'desc' : 'asc')}
              className="p-1 text-slate-600 hover:text-emerald-700 hover:bg-slate-200 rounded transition-colors"
              title={sortDirection === 'asc' ? 'Đang tăng dần (A → Z). Nhấn để giảm dần' : 'Đang giảm dần (Z → A). Nhấn để tăng dần'}
            >
              {sortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-emerald-600" /> : <ArrowDown className="w-3.5 h-3.5 text-emerald-600" />}
            </button>
          )}
        </div>

        {/* Lọc nhanh lao động trùng CCCD */}
        <div>
          <button
            type="button"
            onClick={() => setFilterDuplicateCccdOnly(!filterDuplicateCccdOnly)}
            className={`w-full px-3 py-2 rounded-lg font-bold flex items-center justify-center gap-1.5 transition-colors cursor-pointer border text-xs ${
              filterDuplicateCccdOnly
                ? 'bg-red-600 text-white border-red-700 shadow-2xs'
                : totalDuplicateEmployees > 0
                  ? 'bg-red-50 text-red-700 border-red-200 hover:bg-red-100'
                  : 'bg-slate-100 text-slate-500 border-slate-200'
            }`}
            title="Lọc nhanh danh sách người lao động trùng số Căn cước công dân"
          >
            <AlertTriangle className={`w-3.5 h-3.5 ${filterDuplicateCccdOnly ? 'text-white' : totalDuplicateEmployees > 0 ? 'text-red-600' : 'text-slate-400'}`} />
            <span>Trùng CCCD {totalDuplicateEmployees > 0 ? `(${totalDuplicateEmployees})` : ''}</span>
          </button>
        </div>
      </div>

      {/* Lưu thứ tự sắp xếp làm mặc định */}
      {sortField !== 'none' && canEditEmployees && onReorderEmployees && (
        <div className="p-2.5 bg-blue-50 border border-blue-200 rounded-xl flex items-center justify-between gap-3 text-xs text-blue-900 animate-in fade-in">
          <div className="flex items-center gap-2">
            <ArrowUpDown className="w-4 h-4 text-blue-600 shrink-0" />
            <span>
              Đang xem danh sách sắp xếp theo: <strong>{
                sortField === 'employeeCode' ? 'Mã NV' :
                sortField === 'fullName' ? 'Họ và Tên' :
                sortField === 'idCardNumber' ? 'Số CCCD' :
                sortField === 'department' ? 'Phòng Ban' :
                sortField === 'position' ? 'Chức Vụ' : 'Trạng Thái'
              }</strong> ({sortDirection === 'asc' ? 'A → Z' : 'Z → A'}).
            </span>
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => handleSaveCurrentSortAsDefault(sortedEmployees)}
              className="px-3 py-1.5 bg-blue-600 hover:bg-blue-700 text-white font-bold rounded-lg shadow-2xs transition-colors cursor-pointer flex items-center gap-1.5"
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

      {/* Thanh tác vụ chọn hàng loạt (Batch Action Bar) */}
      {selectedEmpIds.size > 0 && (
        <div className="p-3 bg-emerald-50 border border-emerald-300 rounded-xl flex flex-wrap items-center justify-between gap-3 text-xs text-emerald-950 shadow-xs animate-in fade-in">
          <div className="flex items-center gap-2">
            <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
            <span className="font-bold">
              Đã tích chọn <strong>{selectedEmpIds.size}</strong> người lao động
            </span>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {canEditEmployees && (onBatchUpdateEmployees || onUpdateEmployee) && (
              <button
                type="button"
                onClick={() => setIsBulkWorkHistoryOpen(true)}
                className="px-3 py-1.5 bg-indigo-600 hover:bg-indigo-700 text-white font-bold rounded-lg shadow-2xs transition-colors cursor-pointer flex items-center gap-1.5"
                title="Tạo giai đoạn quá trình làm việc hàng loạt cho các người lao động đang chọn"
              >
                <History className="w-3.5 h-3.5" />
                <span>Tạo Quá Trình Làm Việc ({selectedEmpIds.size})</span>
              </button>
            )}
            <button
              onClick={() => handleOpenBatchPrint(Array.from(selectedEmpIds), 'contract')}
              className="px-3 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white font-bold rounded-lg shadow-2xs transition-colors cursor-pointer flex items-center gap-1.5"
            >
              <FileText className="w-3.5 h-3.5" />
              <span>In Hợp Đồng ({selectedEmpIds.size})</span>
            </button>
            <button
              onClick={() => handleOpenBatchPrint(Array.from(selectedEmpIds), 'commitment')}
              className="px-3 py-1.5 bg-teal-600 hover:bg-teal-700 text-white font-bold rounded-lg shadow-2xs transition-colors cursor-pointer flex items-center gap-1.5"
            >
              <FileText className="w-3.5 h-3.5" />
              <span>In Cam Kết Thu Nhập ({selectedEmpIds.size})</span>
            </button>
            <button
              onClick={() => handleOpenBatchPrint(Array.from(selectedEmpIds), 'both')}
              className="px-3 py-1.5 bg-slate-900 hover:bg-slate-800 text-white font-bold rounded-lg shadow-2xs transition-colors cursor-pointer flex items-center gap-1.5"
            >
              <Printer className="w-3.5 h-3.5" />
              <span>In Cả Bộ Hồ Sơ ({selectedEmpIds.size})</span>
            </button>
            {isAdmin && (
              <button
                type="button"
                onClick={handleOpenBatchDeleteModal}
                className="px-3 py-1.5 bg-rose-600 hover:bg-rose-700 text-white font-bold rounded-lg shadow-2xs transition-colors cursor-pointer flex items-center gap-1.5"
                title="Xóa hàng loạt người lao động đã chọn (Chỉ dành cho Admin)"
              >
                <Trash2 className="w-3.5 h-3.5" />
                <span>Xóa Hàng Loạt ({selectedEmpIds.size})</span>
              </button>
            )}
            <button
              onClick={() => setSelectedEmpIds(new Set())}
              className="px-2.5 py-1.5 text-slate-600 hover:text-slate-900 hover:bg-slate-200/70 rounded-lg transition-colors cursor-pointer font-medium"
            >
              Bỏ chọn
            </button>
          </div>
        </div>
      )}

      {/* Employees Table */}
      <div className="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full text-xs text-left">
            <thead className="bg-slate-50 text-slate-600 uppercase font-semibold border-b border-slate-200">
              <tr>
                <th className="w-10 px-3 py-3 text-center">
                  <input
                    type="checkbox"
                    checked={filteredEmployees.length > 0 && selectedEmpIds.size === filteredEmployees.length}
                    onChange={selectAllFiltered}
                    className="rounded text-emerald-600 focus:ring-emerald-500 cursor-pointer"
                    title="Chọn tất cả danh sách đang hiển thị để in hàng loạt"
                  />
                </th>
                <th className="w-16 px-2 py-3 text-center">
                  <div className="flex items-center justify-center gap-1">
                    <MoveVertical className="w-3.5 h-3.5 text-slate-400" />
                    <span>Vị trí</span>
                  </div>
                </th>
                <th 
                  onClick={() => handleToggleSort('employeeCode')} 
                  className="px-4 py-3 cursor-pointer hover:bg-slate-100/80 transition-colors select-none"
                  title="Nhấn để sắp xếp theo Mã nhân viên"
                >
                  <div className="flex items-center gap-1.5">
                    <span>Mã NV</span>
                    {sortField === 'employeeCode' ? (
                      sortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-emerald-600" /> : <ArrowDown className="w-3.5 h-3.5 text-emerald-600" />
                    ) : (
                      <ArrowUpDown className="w-3 h-3 text-slate-300 opacity-70" />
                    )}
                  </div>
                </th>
                <th 
                  onClick={() => handleToggleSort('fullName')} 
                  className="px-4 py-3 cursor-pointer hover:bg-slate-100/80 transition-colors select-none"
                  title="Nhấn để sắp xếp theo Họ và Tên"
                >
                  <div className="flex items-center gap-1.5">
                    <span>Họ và Tên</span>
                    {sortField === 'fullName' ? (
                      sortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-emerald-600" /> : <ArrowDown className="w-3.5 h-3.5 text-emerald-600" />
                    ) : (
                      <ArrowUpDown className="w-3 h-3 text-slate-300 opacity-70" />
                    )}
                  </div>
                </th>
                <th 
                  onClick={() => handleToggleSort('idCardNumber')} 
                  className="px-4 py-3 cursor-pointer hover:bg-slate-100/80 transition-colors select-none"
                  title="Nhấn để sắp xếp theo Số CCCD"
                >
                  <div className="flex items-center justify-between">
                    <div>
                      <div>Số CCCD / MST TNCN</div>
                      <div className="text-[10px] font-normal text-emerald-600 normal-case">MST TNCN chính là số CCCD</div>
                    </div>
                    {sortField === 'idCardNumber' ? (
                      sortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-emerald-600 ml-1" /> : <ArrowDown className="w-3.5 h-3.5 text-emerald-600 ml-1" />
                    ) : (
                      <ArrowUpDown className="w-3 h-3 text-slate-300 opacity-70 ml-1" />
                    )}
                  </div>
                </th>
                <th className="px-4 py-3">Số Điện Thoại</th>
                <th className="px-4 py-3 select-none">
                  <div className="flex items-center gap-2">
                    <span 
                      onClick={() => handleToggleSort('department')}
                      className="cursor-pointer hover:text-emerald-700 transition-colors inline-flex items-center gap-1"
                      title="Sắp xếp theo Phòng Ban"
                    >
                      <span>Phòng Ban</span>
                      {sortField === 'department' && (
                        sortDirection === 'asc' ? <ArrowUp className="w-3 h-3 text-emerald-600" /> : <ArrowDown className="w-3 h-3 text-emerald-600" />
                      )}
                    </span>
                    <span>&</span>
                    <span 
                      onClick={() => handleToggleSort('position')}
                      className="cursor-pointer hover:text-emerald-700 transition-colors inline-flex items-center gap-1"
                      title="Sắp xếp theo Chức Vụ"
                    >
                      <span>Chức Vụ</span>
                      {sortField === 'position' && (
                        sortDirection === 'asc' ? <ArrowUp className="w-3 h-3 text-emerald-600" /> : <ArrowDown className="w-3 h-3 text-emerald-600" />
                      )}
                    </span>
                  </div>
                </th>
                <th 
                  onClick={() => handleToggleSort('workStatus')} 
                  className="px-4 py-3 cursor-pointer hover:bg-slate-100/80 transition-colors select-none"
                  title="Nhấn để sắp xếp theo Trạng Thái"
                >
                  <div className="flex items-center gap-1.5">
                    <span>Trạng Thái</span>
                    {sortField === 'workStatus' ? (
                      sortDirection === 'asc' ? <ArrowUp className="w-3.5 h-3.5 text-emerald-600" /> : <ArrowDown className="w-3.5 h-3.5 text-emerald-600" />
                    ) : (
                      <ArrowUpDown className="w-3 h-3 text-slate-300 opacity-70" />
                    )}
                  </div>
                </th>
                <th className="px-4 py-3">Hình Thức Lương</th>
                <th className="px-4 py-3 text-right">
                  <div>Lương Cơ Bản / HĐ</div>
                  <div className="text-[10px] font-normal text-slate-400 lowercase">hàng đơn vị (vd: 525.454)</div>
                </th>
                <th className="px-4 py-3 text-center min-w-[125px]">Quá Trình Làm Việc</th>
                <th className="px-4 py-3">Số Tài Khoản NH</th>
                <th className="px-4 py-3 text-right">Thao Tác</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {filteredEmployees.length === 0 ? (
                <tr>
                  <td colSpan={13} className="px-6 py-8 text-center text-slate-400">
                    Không tìm thấy nhân viên nào phù hợp với bộ lọc tìm kiếm.
                  </td>
                </tr>
              ) : (
                filteredEmployees.map(emp => {
                  const cccdClean = (emp.idCardNumber || '').trim();
                  const isDupeCccd = cccdClean ? duplicateCccdSet.has(cccdClean) : false;
                  const dupeCount = cccdClean ? duplicateCccdMap.get(cccdClean) || 0 : 0;
                  const isSelected = selectedEmpIds.has(emp.id);

                  return (
                    <tr 
                      key={emp.id} 
                      className={`transition-colors ${
                        isDupeCccd
                          ? 'bg-red-50/90 hover:bg-red-100/90 border-l-4 border-l-red-600 text-red-950 font-medium'
                          : isSelected
                            ? 'bg-emerald-50/70 hover:bg-emerald-100/60'
                            : 'hover:bg-slate-50/80'
                      }`}
                    >
                      {/* Checkbox for batch printing */}
                      <td className="px-3 py-3.5 text-center">
                        <input
                          type="checkbox"
                          checked={isSelected}
                          onChange={() => toggleSelectEmp(emp.id)}
                          className="rounded text-emerald-600 focus:ring-emerald-500 cursor-pointer"
                        />
                      </td>

                      {/* Thay đổi vị trí / Thứ tự */}
                      <td className="px-2 py-3 text-center">
                        <div className="flex items-center justify-center gap-1">
                          <span className="font-mono text-[11px] font-bold text-slate-400 w-5 text-right">
                            #{employees.findIndex(e => e.id === emp.id) + 1}
                          </span>
                          {canEditEmployees && (
                            <div className="flex flex-col gap-0.5">
                              <button
                                type="button"
                                onClick={() => handleMoveEmployee(emp.id, 'up')}
                                disabled={employees.findIndex(e => e.id === emp.id) === 0}
                                className="p-0.5 text-slate-400 hover:text-emerald-700 hover:bg-emerald-50 rounded disabled:opacity-20 disabled:hover:bg-transparent cursor-pointer"
                                title="Di chuyển lên trên"
                              >
                                <ChevronUp className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => handleMoveEmployee(emp.id, 'down')}
                                disabled={employees.findIndex(e => e.id === emp.id) === employees.length - 1}
                                className="p-0.5 text-slate-400 hover:text-emerald-700 hover:bg-emerald-50 rounded disabled:opacity-20 disabled:hover:bg-transparent cursor-pointer"
                                title="Di chuyển xuống dưới"
                              >
                                <ChevronDown className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          )}
                        </div>
                      </td>

                      <td className="px-4 py-3.5 font-mono font-bold text-slate-900">
                        <span className={`px-2 py-1 rounded border text-slate-800 ${isDupeCccd ? 'bg-red-100 border-red-300 font-black text-red-900' : 'bg-slate-100 border-slate-200'}`}>
                          {emp.employeeCode}
                        </span>
                      </td>

                      <td className="px-4 py-3.5">
                        <div className="font-bold text-slate-900 text-sm flex items-center gap-2">
                          <span>{emp.fullName}</span>
                          <span className={`px-1.5 py-0.5 rounded text-[10px] font-semibold border ${
                            emp.gender === 'Nữ'
                              ? 'bg-rose-50 text-rose-700 border-rose-200' 
                              : emp.gender === 'Khác'
                                ? 'bg-purple-50 text-purple-700 border-purple-200'
                                : 'bg-sky-50 text-sky-700 border-sky-200'
                          }`}>
                            {emp.gender || 'Nam'}
                          </span>
                        </div>
                        <div className="text-[11px] text-slate-500 flex flex-wrap items-center gap-x-2 gap-y-0.5 mt-0.5">
                          <span>Quốc tịch: <strong className="text-slate-700 font-medium">{emp.nationality || 'Việt Nam'}</strong></span>
                          <span>• Sinh: {emp.birthDate}</span>
                          {emp.email && <span className="truncate max-w-[120px]">• {emp.email}</span>}
                        </div>
                      </td>

                      {/* Cột Số Căn Cước (CCCD) - Bôi đỏ nổi bật khi trùng */}
                      <td className="px-4 py-3.5 font-mono">
                        <div className={isDupeCccd ? 'text-red-700 font-black text-[13px] tracking-wide' : 'text-slate-800 font-semibold'}>
                          {emp.idCardNumber}
                        </div>
                        {isDupeCccd && (
                          <div className="inline-flex items-center gap-1 mt-1 px-1.5 py-0.5 bg-red-100 text-red-800 border border-red-300 rounded font-sans font-bold text-[10px]">
                            <AlertTriangle className="w-3 h-3 text-red-600 shrink-0" />
                            <span>Trùng CCCD/MST ({dupeCount} mã NV - Tự động tính gộp thuế TNCN cả năm)</span>
                          </div>
                        )}
                        <div className="text-[10px] text-slate-400 mt-0.5">Cấp: {emp.issueDate}</div>
                      </td>

                      <td className="px-4 py-3.5">
                        {emp.phoneNumber ? (
                          <a 
                            href={`tel:${emp.phoneNumber}`}
                            className="inline-flex items-center gap-1 font-mono font-semibold text-slate-800 bg-slate-100 hover:bg-emerald-50 hover:text-emerald-700 px-2 py-1 rounded border border-slate-200 transition-colors"
                          >
                            <Phone className="w-3 h-3 text-emerald-600 shrink-0" />
                            <span>{emp.phoneNumber}</span>
                          </a>
                        ) : (
                          <span className="text-slate-400 italic text-[11px]">Chưa cập nhật</span>
                        )}
                      </td>

                      <td className="px-4 py-3.5">
                        <div className="font-semibold text-slate-800">{depMap.get(emp.departmentId) || '-'}</div>
                        <div className="text-slate-500 text-[11px]">{posMap.get(emp.positionId) || '-'}</div>
                      </td>

                      <td className="px-4 py-3.5">
                        {(() => {
                          const statusInfo = getEmployeeWorkStatusDetails(emp);
                          return (
                            <div>
                              <span className={`inline-block px-2 py-0.5 rounded-full font-bold text-[10px] uppercase border ${statusInfo.colorClass}`}>
                                {statusInfo.label}
                              </span>
                              {statusInfo.details && (
                                <div className="text-[10px] text-slate-600 font-mono mt-0.5">
                                  {statusInfo.details}
                                </div>
                              )}
                            </div>
                          );
                        })()}
                      </td>

                      <td className="px-4 py-3.5">
                        <span className="font-medium text-slate-700">
                          {emp.salaryBasis === 'monthly' ? 'Lương tháng' :
                           emp.salaryBasis === 'daily' ? 'Theo ngày công' :
                           emp.salaryBasis === 'hourly' ? 'Theo giờ' :
                           emp.salaryBasis === 'percent' ? `Theo % (${emp.salaryPercent || 100}%)` : 'Theo bộ phận'}
                        </span>
                      </td>

                      {editingSalaryEmpId === emp.id ? (
                        <td className="px-2 py-2 text-right bg-emerald-50/70 border-y border-emerald-200" onClick={e => e.stopPropagation()}>
                          <div className="flex items-center justify-end gap-1.5">
                            <div className="flex flex-col items-end">
                              <input
                                type="text"
                                autoFocus
                                value={salaryInputText}
                                onChange={e => setSalaryInputText(e.target.value)}
                                onKeyDown={e => {
                                  if (e.key === 'Enter') saveEditSalary(emp.id);
                                  if (e.key === 'Escape') cancelEditSalary();
                                }}
                                placeholder="VD: 525.454"
                                className="w-32 px-2 py-1 text-right font-mono font-bold text-xs bg-white border-2 border-emerald-500 rounded-lg focus:outline-none shadow-xs"
                                title="Nhập mức lương đến hàng đơn vị (vd: 525.454 hoặc 525454)"
                              />
                              <span className="text-[10px] text-emerald-800 font-mono mt-0.5 font-bold">
                                ={formatVND(parseInt(salaryInputText.replace(/[^\d]/g, '') || '0', 10))}
                              </span>
                            </div>
                            <div className="flex flex-col gap-1">
                              <button
                                type="button"
                                onClick={() => saveEditSalary(emp.id)}
                                className="p-1 bg-emerald-600 hover:bg-emerald-700 text-white rounded cursor-pointer transition-colors shadow-xs"
                                title="Lưu mức lương mới (Enter)"
                              >
                                <Check className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={cancelEditSalary}
                                className="p-1 bg-slate-200 hover:bg-slate-300 text-slate-700 rounded cursor-pointer transition-colors"
                                title="Hủy (Esc)"
                              >
                                <X className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          </div>
                        </td>
                      ) : (
                        <td 
                          className={`px-4 py-3.5 text-right font-mono font-bold text-slate-900 group ${canEditEmployees ? 'cursor-pointer hover:bg-emerald-50/60 transition-colors' : ''}`}
                          onClick={() => {
                            if (canEditEmployees) startEditSalary(emp);
                          }}
                          title={canEditEmployees ? "Nhấp để sửa nhanh mức lương đến hàng đơn vị (vd: 525.454)" : undefined}
                        >
                          <div className="inline-flex items-center justify-end gap-1.5">
                            <span>{formatVND(emp.baseSalary)}</span>
                            {canEditEmployees && (
                              <span className="opacity-0 group-hover:opacity-100 text-emerald-600 transition-opacity p-0.5 hover:bg-emerald-100 rounded">
                                <Edit3 className="w-3 h-3" />
                              </span>
                            )}
                          </div>
                        </td>
                      )}

                      {/* Cột Quá Trình Làm Việc / Lịch Sử Công Tác */}
                      <td className="px-4 py-3.5 text-center">
                        {(() => {
                          const workOverlap = employeeWorkHistoryOverlapMap.get(emp.id);
                          return (
                            <button
                              type="button"
                              onClick={() => handleOpenWorkHistory(emp)}
                              className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg text-xs font-semibold border transition-colors cursor-pointer ${
                                workOverlap
                                  ? 'bg-amber-50 text-amber-800 hover:bg-amber-100 border-amber-300'
                                  : 'bg-emerald-50 text-emerald-700 hover:bg-emerald-100 border-emerald-200'
                              }`}
                              title={workOverlap ? `Cảnh báo trùng thời gian: ${workOverlap.summaryMessage}` : 'Xem và quản lý Quá trình làm việc / Lịch sử công tác qua các thời kỳ'}
                            >
                              {workOverlap ? (
                                <AlertTriangle className="w-3.5 h-3.5 text-amber-600" />
                              ) : (
                                <History className="w-3.5 h-3.5 text-emerald-600" />
                              )}
                              <span>{(emp.workHistory && emp.workHistory.length > 0) ? `${emp.workHistory.length} giai đoạn` : 'Thiết lập'}</span>
                              {workOverlap && (
                                <span className="px-1 py-0.5 bg-amber-200 text-amber-950 rounded text-[9px] font-bold">Trùng</span>
                              )}
                            </button>
                          );
                        })()}
                      </td>

                      <td className="px-4 py-3.5 font-mono text-slate-600">
                        {emp.bankAccount ? (
                          <div>
                            <div className="font-semibold text-slate-800">{emp.bankAccount}</div>
                            <div className="text-[10px] text-slate-400 truncate max-w-[120px]">{emp.bankName}</div>
                          </div>
                        ) : (
                          <span className="text-slate-400 italic">Tiền mặt</span>
                        )}
                      </td>

                      <td className="px-4 py-3.5 text-right">
                        <div className="flex items-center justify-end gap-1">
                          {/* Nút in Hợp đồng / Cam kết riêng cho từng nhân viên */}
                          <button
                            onClick={() => handleOpenBatchPrint([emp.id], 'contract')}
                            className="p-1.5 text-emerald-700 hover:text-emerald-900 hover:bg-emerald-100 rounded-lg transition-colors cursor-pointer"
                            title="In Hợp đồng lao động & Cam kết thu nhập cho nhân viên này"
                          >
                            <FileText className="w-4 h-4" />
                          </button>

                          {canEditEmployees && (
                            <>
                              <button
                                onClick={() => onEditEmployee(emp)}
                                className="p-1.5 text-blue-600 hover:text-blue-800 hover:bg-blue-50 rounded-lg transition-colors cursor-pointer"
                                title="Sửa thông tin nhân viên"
                              >
                                <Edit3 className="w-4 h-4" />
                              </button>
                              <button
                                type="button"
                                onClick={(e) => {
                                  e.stopPropagation();
                                  onDeleteEmployee(emp.id);
                                }}
                                className="p-1.5 text-red-600 hover:text-red-800 hover:bg-red-50 rounded-lg transition-colors cursor-pointer"
                                title="Xóa nhân viên"
                              >
                                <Trash2 className="w-4 h-4" />
                              </button>
                            </>
                          )}
                        </div>
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Modal In Danh Sách Người Lao Động */}
      {settings && (
        <PrintEmployeesModal
          isOpen={isPrintModalOpen}
          onClose={() => setIsPrintModalOpen(false)}
          employees={filteredEmployees.length ? filteredEmployees : employees}
          departments={departments}
          positions={positions}
          settings={settings}
        />
      )}

      {/* Modal In Hàng Loạt Hợp Đồng Lao Động & Bản Cam Kết Thu Nhập (Mẫu tùy biến) */}
      {settings && (
        <PrintBatchContractsModal
          isOpen={isBatchContractsModalOpen}
          onClose={() => {
            setIsBatchContractsModalOpen(false);
            setPeriodContractOverride(null);
          }}
          employees={employees}
          departments={departments}
          positions={positions}
          settings={settings}
          onUpdateSettings={onUpdateSettings}
          initialSelectedEmployeeIds={batchModalSelectedIds}
          initialDocType={batchModalInitialDocType}
          periodOverride={periodContractOverride}
          insurances={insurances}
        />
      )}

      {/* Modal Quá Trình Làm Việc / Lịch Sử Công Tác (Tương tự Quá trình đóng BHXH) */}
      {workHistoryTarget && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4 backdrop-blur-xs">
          <div className="bg-white rounded-2xl max-w-4xl w-full p-6 shadow-2xl border border-slate-200 animate-in fade-in zoom-in-95 duration-150 max-h-[90vh] overflow-y-auto">
            {/* Header */}
            <div className="flex items-center justify-between pb-4 border-b border-slate-100">
              <div className="flex items-center gap-3">
                <div className="p-2.5 bg-emerald-100 rounded-xl text-emerald-700">
                  <History className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="text-base font-bold text-slate-900 flex items-center gap-2">
                    <span>Quá Trình Làm Việc & Lịch Sử Công Tác</span>
                    <span className="px-2 py-0.5 rounded bg-emerald-50 text-emerald-800 border border-emerald-200 text-xs font-mono font-bold">
                      {workHistoryTarget.employeeCode}
                    </span>
                  </h3>
                  <p className="text-xs text-slate-500">
                    Ghi nhận chức vụ, phòng ban, trạng thái công việc, hình thức tính lương và mức lương cơ bản qua các thời kỳ
                  </p>
                </div>
              </div>
              <button
                onClick={() => setWorkHistoryTarget(null)}
                className="p-1.5 text-slate-400 hover:text-slate-600 rounded-lg hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            {/* Notification */}
            {workHistorySuccessMsg && (
              <div className="mt-4 p-3 bg-emerald-50 border border-emerald-200 rounded-xl text-xs text-emerald-800 flex items-center gap-2 animate-in fade-in">
                <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
                <span>{workHistorySuccessMsg}</span>
              </div>
            )}

            <div className="mt-5 space-y-6 text-xs">
              {/* Card 1: Thông tin nhân viên hiện tại & Tự động đồng bộ */}
              <div className="p-4 bg-slate-50 rounded-xl border border-slate-200 flex flex-col md:flex-row items-start md:items-center justify-between gap-4">
                <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 w-full md:w-auto">
                  <div>
                    <span className="text-[11px] text-slate-500 block">Họ và tên</span>
                    <strong className="text-slate-900 font-bold text-sm">{workHistoryTarget.fullName}</strong>
                  </div>
                  <div>
                    <span className="text-[11px] text-slate-500 block">Số CCCD / MST</span>
                    <span className="font-mono text-slate-800 font-semibold">{workHistoryTarget.idCardNumber || '—'}</span>
                  </div>
                  <div>
                    <span className="text-[11px] text-slate-500 block">Phòng ban & Chức vụ</span>
                    <span className="text-slate-800 font-medium">
                      {depMap.get(workHistoryTarget.departmentId)} - {posMap.get(workHistoryTarget.positionId)}
                    </span>
                  </div>
                  <div>
                    <span className="text-[11px] text-slate-500 block">Lương cơ bản hiện hành</span>
                    <span className="font-mono text-emerald-700 font-bold">{formatVND(workHistoryTarget.baseSalary)}</span>
                  </div>
                </div>
              </div>

              {workHistoryTableOverlaps.hasOverlap && (
                <PeriodOverlapAlert
                  title="Cảnh báo trùng thời gian trong Quá trình làm việc"
                  message="Một số giai đoạn công tác của nhân viên này đang bị trùng khoảng thời gian:"
                  details={workHistoryTableOverlaps.pairs.map(
                    p => `${normalizeToMonthKey(p.first.fromMonth) || p.first.fromMonth} → ${p.first.toMonth || 'Nay'} trùng với ${normalizeToMonthKey(p.second.fromMonth) || p.second.fromMonth} → ${p.second.toMonth || 'Nay'} (${p.rangeLabel})`
                  )}
                />
              )}

              {/* Card 2: Danh sách các giai đoạn quá trình làm việc */}
              <div className="bg-white rounded-xl border border-slate-200 overflow-hidden shadow-2xs">
                <div className="p-3 bg-slate-100/70 border-b border-slate-200 font-bold text-slate-800 flex items-center justify-between">
                  <div className="flex items-center gap-2">
                    <Clock className="w-4 h-4 text-emerald-600" />
                    <span>Các Giai Đoạn Công Tác & Diễn Biến Chức Vụ ({targetHistory.length})</span>
                  </div>
                  <span className="text-[11px] font-normal text-slate-500">
                    Sắp xếp theo thứ tự thời gian từ trước đến nay
                  </span>
                </div>

                <div className="overflow-x-auto">
                  <table className="w-full text-left text-xs border-collapse">
                    <thead className="bg-slate-50 text-slate-600 font-semibold border-b border-slate-200">
                      <tr>
                        <th className="px-3 py-2 w-10 text-center">STT</th>
                        <th className="px-3 py-2 min-w-[130px]">Thời Gian</th>
                        <th className="px-3 py-2 min-w-[140px]">Phòng Ban & Chức Vụ</th>
                        <th className="px-3 py-2 min-w-[110px]">Trạng Thái</th>
                        <th className="px-3 py-2 min-w-[110px]">Hình Thức Lương</th>
                        <th className="px-3 py-2 text-right min-w-[110px]">Lương Cơ Bản (VNĐ)</th>
                        <th className="px-3 py-2 min-w-[120px]">Chi Nhánh / Ghi Chú</th>
                        <th className="px-3 py-2 text-center min-w-[90px]">Tình Trạng</th>
                        {canEditEmployees && <th className="px-3 py-2 text-right w-20">Thao Tác</th>}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {targetHistory.length === 0 ? (
                        <tr>
                          <td colSpan={9} className="p-6 text-center text-slate-400">
                            Chưa có giai đoạn nào được ghi nhận. Hãy thêm giai đoạn mới ở form bên dưới.
                          </td>
                        </tr>
                      ) : (
                        targetHistory.map((item, idx) => {
                          const isOngoing = !item.toMonth;
                          const depName = depMap.get(item.departmentId) || item.departmentId;
                          const posName = posMap.get(item.positionId) || item.positionId;
                          const isOverlap = workHistoryTableOverlaps.overlappingIndices.has(idx);
                          const overlapHints = workHistoryTableOverlaps.conflictMessagesByKey.get(item.id || `idx-${idx}`) || [];
                          return (
                            <tr key={item.id} className={isOverlap ? 'bg-amber-50/80 hover:bg-amber-100/70 transition-colors' : 'hover:bg-slate-50/80 transition-colors'}>
                              <td className="px-3 py-2.5 text-center text-slate-400 font-mono">{idx + 1}</td>
                              <td className="px-3 py-2.5 font-mono font-bold text-slate-800">
                                <div>{item.fromMonth} → {item.toMonth || 'Đến nay'}</div>
                                {isOverlap && (
                                  <span
                                    className="inline-flex items-center gap-0.5 mt-1 px-1.5 py-0.5 bg-amber-200 text-amber-950 rounded text-[9px] font-sans font-bold"
                                    title={overlapHints.join(' | ')}
                                  >
                                    <AlertTriangle className="w-2.5 h-2.5" />
                                    <span>Trùng thời gian</span>
                                  </span>
                                )}
                              </td>
                              <td className="px-3 py-2.5">
                                <div className="font-semibold text-slate-900">{posName}</div>
                                <div className="text-[11px] text-slate-500">{depName}</div>
                              </td>
                              <td className="px-3 py-2.5">
                                <span className={`inline-block px-2 py-0.5 rounded-full font-bold text-[10px] ${
                                  item.workStatus === 'probation' ? 'bg-amber-100 text-amber-800' :
                                  item.workStatus === 'transferred' ? 'bg-blue-100 text-blue-800' :
                                  item.workStatus === 'maternity' ? 'bg-purple-100 text-purple-800' :
                                  item.workStatus === 'resigned' ? 'bg-rose-100 text-rose-800' :
                                  'bg-emerald-100 text-emerald-800'
                                }`}>
                                  {item.workStatus === 'probation' ? 'Thử việc' :
                                   item.workStatus === 'transferred' ? 'Điều chuyển' :
                                   item.workStatus === 'maternity' ? 'Nghỉ thai sản' :
                                   item.workStatus === 'resigned' ? 'Đã nghỉ việc' : 'Chính thức'}
                                </span>
                              </td>
                              <td className="px-3 py-2.5 text-slate-700">
                                <div>
                                  {item.salaryBasis === 'monthly' ? 'Lương tháng' :
                                   item.salaryBasis === 'daily' ? 'Ngày công' :
                                   item.salaryBasis === 'hourly' ? 'Theo giờ' :
                                   item.salaryBasis === 'percent' ? `Theo KPI (${item.salaryPercent ?? 100}%)` : 'Theo bộ phận'}
                                </div>
                                {item.salaryBasis === 'hourly' && item.hourlyRate ? (
                                  <div className="text-[10px] text-slate-400 font-mono">{formatVND(item.hourlyRate)}/h</div>
                                ) : null}
                              </td>
                              <td className="px-3 py-2.5 text-right font-mono font-bold text-slate-900">
                                {formatVND(item.baseSalary)}
                              </td>
                              <td className="px-3 py-2.5 text-slate-600">
                                {item.transferLocation && (
                                  <div className="font-medium text-blue-700">Đến: {item.transferLocation}</div>
                                )}
                                <div className="text-[11px] text-slate-500 truncate max-w-[150px]" title={item.note}>
                                  {item.note || '—'}
                                </div>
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
                                      onClick={(e) => {
                                        e.stopPropagation();
                                        handlePrintContractForPeriod(item);
                                      }}
                                      className="p-1.5 text-emerald-600 hover:text-emerald-800 hover:bg-emerald-50 rounded-lg cursor-pointer transition-colors"
                                      title="In Hợp đồng lao động theo giai đoạn này (Đối chiếu mức đóng BHXH)"
                                    >
                                      <Printer className="w-3.5 h-3.5" />
                                    </button>
                                    <button
                                      type="button"
                                      onClick={(e) => {
                                        e.stopPropagation();
                                        handleEditWorkHistoryItem(item);
                                      }}
                                      className="p-1.5 text-blue-600 hover:text-blue-800 hover:bg-blue-50 rounded-lg cursor-pointer transition-colors"
                                      title="Sửa giai đoạn này"
                                    >
                                      <Edit3 className="w-3.5 h-3.5" />
                                    </button>
                                    <button
                                      type="button"
                                      onClick={(e) => {
                                        e.stopPropagation();
                                        handleRequestDeleteWorkHistoryItem(item, idx);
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
                      {workHistoryForm.editingId ? <Edit3 className="w-4 h-4 text-blue-600" /> : <Plus className="w-4 h-4 text-emerald-600" />}
                      <span>{workHistoryForm.editingId ? 'Chỉnh Sửa Giai Đoạn Quá Trình Làm Việc' : 'Thêm Mới Giai Đoạn Quá Trình Làm Việc'}</span>
                    </span>
                    {workHistoryForm.editingId && (
                      <button
                        type="button"
                        onClick={resetWorkHistoryForm}
                        className="text-xs text-slate-500 hover:text-slate-800 underline cursor-pointer"
                      >
                        Hủy chế độ sửa
                      </button>
                    )}
                  </h4>

                  <form onSubmit={handleSaveWorkHistoryItem} className="space-y-4">
                    <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-4 gap-3">
                      <div>
                        <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                          Từ Tháng (Bắt đầu) *
                        </label>
                        <input
                          type="month"
                          required
                          value={workHistoryForm.fromMonth}
                          onChange={e => {
                            setWorkHistoryErrorMsg(null);
                            setConfirmWorkHistoryOverlap(false);
                            setWorkHistoryForm({ ...workHistoryForm, fromMonth: e.target.value });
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
                          disabled={workHistoryForm.isOngoing}
                          value={workHistoryForm.toMonth}
                          onChange={e => {
                            setWorkHistoryErrorMsg(null);
                            setConfirmWorkHistoryOverlap(false);
                            setWorkHistoryForm({ ...workHistoryForm, toMonth: e.target.value });
                          }}
                          className={`w-full px-3 py-1.5 border border-slate-300 rounded-lg font-mono text-xs focus:ring-2 focus:ring-emerald-500 focus:outline-none ${
                            workHistoryForm.isOngoing ? 'bg-slate-100 text-slate-400 cursor-not-allowed' : 'bg-white'
                          }`}
                        />
                        <label className="flex items-center gap-1.5 text-[11px] text-slate-700 mt-1 cursor-pointer">
                          <input
                            type="checkbox"
                            checked={workHistoryForm.isOngoing}
                            onChange={e => {
                              setWorkHistoryErrorMsg(null);
                              setConfirmWorkHistoryOverlap(false);
                              setWorkHistoryForm({ ...workHistoryForm, isOngoing: e.target.checked });
                            }}
                            className="rounded text-emerald-600 cursor-pointer"
                          />
                          <span>Đang áp dụng đến nay</span>
                        </label>
                      </div>

                      <div>
                        <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                          Phòng Ban *
                        </label>
                        <select
                          value={workHistoryForm.departmentId}
                          onChange={e => setWorkHistoryForm({ ...workHistoryForm, departmentId: e.target.value })}
                          className="w-full px-3 py-1.5 border border-slate-300 rounded-lg bg-white text-xs focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                        >
                          {buildDepartmentHierarchy(departments).map(item => (
                            <option key={item.department.id} value={item.department.id}>
                              {getDepartmentOptionLabel(item)}
                            </option>
                          ))}
                        </select>
                      </div>

                      <div>
                        <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                          Chức Vụ *
                        </label>
                        <select
                          value={workHistoryForm.positionId}
                          onChange={e => setWorkHistoryForm({ ...workHistoryForm, positionId: e.target.value })}
                          className="w-full px-3 py-1.5 border border-slate-300 rounded-lg bg-white text-xs focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                        >
                          {positions.map(p => (
                            <option key={p.id} value={p.id}>{p.name}</option>
                          ))}
                        </select>
                      </div>

                      <div>
                        <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                          Trạng Thái Công Việc *
                        </label>
                        <select
                          value={workHistoryForm.workStatus}
                          onChange={e => setWorkHistoryForm({ ...workHistoryForm, workStatus: e.target.value as WorkStatus })}
                          className="w-full px-3 py-1.5 border border-slate-300 rounded-lg bg-white text-xs focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                        >
                          <option value="active">Chính thức (Đang làm việc)</option>
                          <option value="probation">Thử việc</option>
                          <option value="transferred">Điều chuyển công tác</option>
                          <option value="maternity">Nghỉ thai sản</option>
                          <option value="resigned">Đã nghỉ việc</option>
                        </select>
                      </div>

                      <div>
                        <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                          Hình Thức Lương *
                        </label>
                        <select
                          value={workHistoryForm.salaryBasis}
                          onChange={e => setWorkHistoryForm({ ...workHistoryForm, salaryBasis: e.target.value as SalaryCalculationBasis })}
                          className="w-full px-3 py-1.5 border border-slate-300 rounded-lg bg-white text-xs focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                        >
                          <option value="monthly">Lương tháng cố định</option>
                          <option value="daily">Theo ngày công thực tế</option>
                          <option value="hourly">Theo giờ (Hourly)</option>
                          <option value="percent">Theo % KPI</option>
                          <option value="department">Theo bộ phận</option>
                        </select>
                      </div>

                      <div>
                        <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                          Mức Lương Cơ Bản (VNĐ) *
                        </label>
                        <input
                          type="number"
                          required
                          step={1}
                          min={0}
                          value={workHistoryForm.baseSalary}
                          onChange={e => setWorkHistoryForm({ ...workHistoryForm, baseSalary: Number(e.target.value) })}
                          className="w-full px-3 py-1.5 border border-slate-300 rounded-lg bg-white font-mono font-bold text-slate-900 text-xs focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                        />
                        <span className="text-[10px] text-emerald-700 mt-0.5 block font-mono">
                          {formatVND(workHistoryForm.baseSalary)} (đến hàng đơn vị)
                        </span>
                      </div>

                      {workHistoryForm.workStatus === 'transferred' ? (
                        <div>
                          <label className="block text-[11px] font-semibold text-blue-700 mb-1">
                            Đơn Vị / Chi Nhánh Đến
                          </label>
                          <input
                            type="text"
                            placeholder="Ví dụ: Chi nhánh Đà Nẵng"
                            value={workHistoryForm.transferLocation}
                            onChange={e => setWorkHistoryForm({ ...workHistoryForm, transferLocation: e.target.value })}
                            className="w-full px-3 py-1.5 border border-blue-300 rounded-lg bg-white text-xs focus:ring-2 focus:ring-blue-500 focus:outline-none"
                          />
                        </div>
                      ) : (
                        <div>
                          <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                            % Lương Hưởng
                          </label>
                          <input
                            type="number"
                            min={0}
                            max={100}
                            step={1}
                            value={workHistoryForm.salaryPercent}
                            onChange={e => setWorkHistoryForm({ ...workHistoryForm, salaryPercent: Number(e.target.value) })}
                            className="w-full px-3 py-1.5 border border-slate-300 rounded-lg bg-white font-mono text-xs focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                          />
                        </div>
                      )}

                      <div className="md:col-span-4">
                        <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                          Lý Do / Quyết Định Bổ Nhiệm, Nâng Lương, Điều Chuyển
                        </label>
                        <input
                          type="text"
                          placeholder="Ví dụ: Quyết định bổ nhiệm số 12/QĐ-TGĐ, hoàn thành thời gian thử việc..."
                          value={workHistoryForm.note}
                          onChange={e => setWorkHistoryForm({ ...workHistoryForm, note: e.target.value })}
                          className="w-full px-3 py-1.5 border border-slate-300 rounded-lg bg-white text-xs focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                        />
                      </div>
                    </div>

                    {workHistoryErrorMsg && (
                      <div className="p-2.5 bg-red-50 border border-red-200 text-red-700 rounded-lg font-semibold">
                        {workHistoryErrorMsg}
                      </div>
                    )}

                    {workHistoryCandidateOverlaps.hasOverlap && (
                      <PeriodOverlapAlert
                        title="Cảnh báo trùng thời gian quá trình làm việc"
                        message="Giai đoạn đang nhập bị trùng thời gian với giai đoạn đã ghi nhận của nhân viên:"
                        details={workHistoryCandidateOverlaps.conflicts.map(c => `${c.itemLabel} (trùng ${c.rangeLabel})`)}
                        showConfirmPrompt={confirmWorkHistoryOverlap}
                        onConfirmSave={commitSaveWorkHistoryItem}
                        onCancelConfirm={() => setConfirmWorkHistoryOverlap(false)}
                      />
                    )}

                    <div className="flex items-center justify-between pt-2 border-t border-slate-200">
                      <span className="text-[11px] text-slate-500 italic">
                        * Quá trình làm việc này sẽ tự động đồng bộ vào Bảng chấm công và Bảng lương của các tháng tương ứng.
                      </span>

                      <button
                        type="submit"
                        className="px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-xs rounded-xl shadow-xs transition-colors flex items-center gap-1.5 cursor-pointer"
                      >
                        <Save className="w-4 h-4" />
                        <span>{workHistoryForm.editingId ? 'Cập Nhật Giai Đoạn' : 'Lưu Giai Đoạn Mới'}</span>
                      </button>
                    </div>
                  </form>
                </div>
              )}

              {/* Card 4: Trực quan hóa diễn biến quá trình làm việc */}
              {targetHistory.length > 0 && (
                <div className="p-4 bg-white border border-slate-200 rounded-xl">
                  <h4 className="font-bold text-slate-800 mb-3 flex items-center gap-1.5">
                    <TrendingUp className="w-4 h-4 text-emerald-600" />
                    <span>Diễn Biến Quá Trình Công Tác & Chức Vụ Theo Dòng Thời Gian</span>
                  </h4>
                  <div className="flex items-center gap-2 overflow-x-auto pb-2">
                    {targetHistory.map((h, i) => {
                      const isOverlap = workHistoryTableOverlaps.overlappingIndices.has(i);
                      return (
                      <div
                        key={h.id}
                        className={`shrink-0 p-3 rounded-xl border text-xs min-w-[200px] ${
                          isOverlap
                            ? 'bg-amber-50 border-amber-300 text-amber-950 font-medium shadow-xs'
                            : !h.toMonth
                              ? 'bg-emerald-50 border-emerald-300 text-emerald-950 font-medium shadow-xs'
                              : 'bg-slate-50 border-slate-200 text-slate-700'
                        }`}
                      >
                        <div className="flex items-center justify-between text-[10px] text-slate-500 font-mono">
                          <span>{h.fromMonth} → {!h.toMonth ? 'Nay' : h.toMonth}</span>
                          <span className={`px-1.5 py-0.2 rounded font-bold text-[9px] ${
                            h.workStatus === 'probation' ? 'bg-amber-100 text-amber-800' :
                            h.workStatus === 'transferred' ? 'bg-blue-100 text-blue-800' :
                            h.workStatus === 'maternity' ? 'bg-purple-100 text-purple-800' :
                            h.workStatus === 'resigned' ? 'bg-rose-100 text-rose-800' :
                            'bg-emerald-100 text-emerald-800'
                          }`}>
                            {h.workStatus === 'probation' ? 'Thử việc' :
                             h.workStatus === 'transferred' ? 'Điều chuyển' :
                             h.workStatus === 'maternity' ? 'Thai sản' :
                             h.workStatus === 'resigned' ? 'Nghỉ việc' : 'Chính thức'}
                          </span>
                        </div>
                        <div className="text-sm font-black text-slate-900 mt-1">
                          {posMap.get(h.positionId) || h.positionId}
                        </div>
                        <div className="text-[11px] text-slate-600">
                          {depMap.get(h.departmentId) || h.departmentId}
                        </div>
                        <div className="text-[11px] font-mono font-bold text-emerald-700 mt-1">
                          {formatVND(h.baseSalary)}
                        </div>
                        <div className="text-[10px] text-slate-500 truncate mt-0.5">
                          {h.note || (h.transferLocation ? `Đến: ${h.transferLocation}` : 'Quá trình công tác')}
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
                onClick={() => setWorkHistoryTarget(null)}
                className="px-5 py-2 bg-slate-100 hover:bg-slate-200 text-slate-800 font-bold text-xs rounded-xl transition-colors cursor-pointer"
              >
                Đóng
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Confirmation Dialog: Xóa Giai Đoạn Quá Trình Làm Việc */}
      {deleteWorkHistoryModal.isOpen && (
        <div className="fixed inset-0 z-[70] flex items-center justify-center bg-black/60 backdrop-blur-xs p-4 animate-in fade-in duration-150">
          <div className="bg-white rounded-2xl max-w-md w-full p-6 shadow-2xl border border-slate-200">
            <div className="flex items-center gap-3 mb-4">
              <div className="p-2.5 bg-rose-100 text-rose-600 rounded-xl">
                <Trash2 className="w-5 h-5" />
              </div>
              <div>
                <h4 className="font-bold text-slate-900 text-sm">Xác Nhận Xóa Giai Đoạn Công Tác</h4>
                <p className="text-xs text-slate-500">Thao tác này sẽ loại bỏ giai đoạn khỏi quá trình làm việc</p>
              </div>
            </div>

            <div className="p-3 bg-slate-50 border border-slate-200 rounded-xl mb-4 text-xs text-slate-700">
              Bạn có chắc chắn muốn xóa giai đoạn: <strong className="text-slate-900 font-semibold">{deleteWorkHistoryModal.periodLabel}</strong> không?
            </div>

            <div className="flex items-center justify-end gap-2.5">
              <button
                type="button"
                onClick={() => setDeleteWorkHistoryModal({ isOpen: false, itemId: null, itemIndex: null, periodLabel: '' })}
                className="px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold rounded-xl text-xs transition-colors cursor-pointer"
              >
                Hủy Bỏ
              </button>
              <button
                type="button"
                onClick={confirmDeleteWorkHistoryItem}
                className="px-4 py-2 bg-rose-600 hover:bg-rose-700 text-white font-bold rounded-xl text-xs shadow-xs transition-colors cursor-pointer flex items-center gap-1.5"
              >
                <Trash2 className="w-4 h-4" />
                <span>Xác Nhận Xóa</span>
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Xóa Hàng Loạt Người Lao Động (Chỉ Admin + Bắt buộc tải danh sách hiện tại) */}
      {isBatchDeleteModalOpen && isAdmin && (
        <div className="fixed inset-0 z-[70] flex items-center justify-center bg-slate-900/65 backdrop-blur-xs p-4 animate-in fade-in duration-150">
          <div className="bg-white rounded-2xl max-w-lg w-full p-6 shadow-2xl border border-slate-200 space-y-4 text-xs">
            <div className="flex items-start justify-between border-b border-slate-200 pb-3">
              <div className="flex items-center gap-3">
                <div className="p-2.5 bg-rose-100 text-rose-600 rounded-xl shrink-0">
                  <ShieldAlert className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="text-base font-bold text-slate-900">
                    Xóa Hàng Loạt Người Lao Động ({selectedEmpIds.size} nhân sự)
                  </h3>
                  <p className="text-[11px] text-slate-500 mt-0.5">
                    Chức năng chỉ dành riêng cho tài khoản Admin • Sẽ đồng thời xóa dữ liệu chấm công, BHXH, ăn ca, NPT & phụ cấp liên quan
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setIsBatchDeleteModalOpen(false)}
                className="p-1 text-slate-400 hover:text-slate-700 rounded-lg cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-3 bg-slate-50 border border-slate-200 rounded-xl space-y-1.5 max-h-40 overflow-y-auto">
              <div className="font-bold text-slate-700 text-[11px] uppercase tracking-wide mb-1">
                Danh sách người lao động sẽ bị xóa ({selectedEmpIds.size}):
              </div>
              {employees
                .filter(e => selectedEmpIds.has(e.id))
                .slice(0, 12)
                .map(e => (
                  <div key={e.id} className="flex items-center justify-between gap-2 py-1 border-b border-slate-200/70 last:border-b-0">
                    <span className="font-semibold text-slate-800 truncate">
                      {e.fullName} <span className="font-mono text-emerald-700">({e.employeeCode})</span>
                    </span>
                    <span className="font-mono text-[11px] text-slate-600 shrink-0">
                      {e.idCardNumber || 'Chưa có CCCD'}
                    </span>
                  </div>
                ))}
              {selectedEmpIds.size > 12 && (
                <div className="text-[11px] text-slate-500 italic pt-1">
                  ... và {selectedEmpIds.size - 12} người lao động khác đã chọn.
                </div>
              )}
            </div>

            {/* Bước 1: Bắt buộc tải danh sách hiện tại */}
            <div className={`p-3.5 rounded-xl border-2 space-y-2.5 ${
              hasDownloadedEmpBackup
                ? 'bg-emerald-50 border-emerald-300 text-emerald-950'
                : 'bg-amber-50 border-amber-300 text-amber-950'
            }`}>
              <div className="font-bold flex items-center gap-2">
                {hasDownloadedEmpBackup ? (
                  <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
                ) : (
                  <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
                )}
                <span>Bước 1 (Bắt buộc): Tải danh sách người lao động hiện tại về máy</span>
              </div>
              <p className="text-[11px] leading-relaxed">
                Để bảo đảm an toàn dữ liệu nhân sự, hệ thống yêu cầu bạn tải xuống file Excel sao lưu toàn bộ danh sách người lao động hiện tại ({employees.length} nhân sự) trước khi mở khóa nút xóa hàng loạt.
              </p>
              <button
                type="button"
                onClick={handleDownloadEmpBackupBeforeDelete}
                className="w-full py-2.5 px-4 rounded-xl bg-white hover:bg-slate-50 text-slate-900 border border-slate-300 font-bold flex items-center justify-center gap-2 shadow-2xs transition-colors cursor-pointer"
              >
                <Download className="w-4 h-4 text-emerald-600" />
                <span>
                  {hasDownloadedEmpBackup
                    ? 'Đã tải danh sách hiện tại (.xlsx) — Nhấn để tải lại'
                    : 'Tải Danh Sách Người Lao Động Hiện Tại (.xlsx)'}
                </span>
              </button>
            </div>

            <div className="flex items-center justify-end gap-2.5 pt-2 border-t border-slate-200">
              <button
                type="button"
                onClick={() => setIsBatchDeleteModalOpen(false)}
                className="px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold rounded-xl transition-colors cursor-pointer"
              >
                Hủy Bỏ
              </button>
              <button
                type="button"
                disabled={!hasDownloadedEmpBackup}
                onClick={handleConfirmBatchDeleteEmployees}
                className={`px-4 py-2 rounded-xl font-bold flex items-center gap-1.5 transition-all ${
                  hasDownloadedEmpBackup
                    ? 'bg-rose-600 hover:bg-rose-700 text-white shadow-xs cursor-pointer'
                    : 'bg-slate-200 text-slate-400 cursor-not-allowed'
                }`}
                title={!hasDownloadedEmpBackup ? 'Vui lòng tải danh sách người lao động hiện tại ở Bước 1 trước khi xóa' : ''}
              >
                <Trash2 className="w-4 h-4" />
                <span>Xác Nhận Xóa ({selectedEmpIds.size})</span>
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Kiểm tra thông tin nhân viên trước khi tải lên từ Excel */}
      <EmployeeImportPreviewModal
        isOpen={importPreviewState.isOpen}
        fileName={importPreviewState.fileName}
        initialRows={importPreviewState.rows}
        existingEmployees={employees}
        departments={departments}
        positions={positions}
        onClose={() => setImportPreviewState({ isOpen: false, fileName: '', rows: [] })}
        onConfirmImport={handleConfirmImportFromPreview}
      />

      {/* Modal Tạo Quá Trình Làm Việc Hàng Loạt */}
      {isBulkWorkHistoryOpen && (
        <BulkWorkHistoryModal
          isOpen={true}
          selectedEmployees={employees.filter(e => selectedEmpIds.has(e.id))}
          departments={departments}
          positions={positions}
          defaultMonthKey={
            settings
              ? `${settings.currentYear}-${String(settings.currentMonth).padStart(2, '0')}`
              : new Date().toISOString().slice(0, 7)
          }
          onClose={() => setIsBulkWorkHistoryOpen(false)}
          onConfirm={(updatedList, summaryDetail) => {
            if (onBatchUpdateEmployees) {
              onBatchUpdateEmployees(updatedList, summaryDetail);
            } else if (onUpdateEmployee) {
              updatedList.forEach(emp => onUpdateEmployee(emp));
            }
            setIsBulkWorkHistoryOpen(false);
            setSelectedEmpIds(new Set());
            const msg = `Đã tạo quá trình làm việc hàng loạt cho ${updatedList.length} người lao động (${summaryDetail}).`;
            setBulkNotice(msg);
            window.setTimeout(() => setBulkNotice(prev => (prev === msg ? null : prev)), 6000);
          }}
        />
      )}
    </div>
  );
};
