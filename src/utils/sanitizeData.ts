import { 
  SystemSettings, 
  Employee, 
  Dependent, 
  InsuranceRecord, 
  MealRegistration, 
  SpecialAllowance, 
  TimekeepingRecord,
  ActivityLogEntry,
  SalaryDisbursement
} from '../types';
import { EMPTY_SETTINGS } from '../data/initialData';
import { normalizeDepartmentLevels } from './departmentHelper';

/**
 * Đảm bảo cài đặt hệ thống (SystemSettings) luôn đúng kiểu dữ liệu,
 * KHÔNG bao giờ tự động điền dữ liệu mẫu (phòng ban, chức vụ, ngày lễ, mức lương, biểu thuế...)
 * khi cơ sở dữ liệu trống hoặc chưa được thiết lập.
 */
export function sanitizeSettings(incoming?: Partial<SystemSettings> | null): SystemSettings {
  if (!incoming || typeof incoming !== 'object') {
    return {
      ...EMPTY_SETTINGS,
      monthlyStandardConfigs: {},
      monthlyPolicyConfigs: {},
      monthlyEmployeeTaxMethods: {},
      monthlyOtherTaxDeductions: {},
      monthlyPayrollStatuses: {},
      departments: [],
      positions: [],
      holidays: [],
      allowanceCatalog: [],
      taxBrackets: [],
      insuranceRatePeriods: [],
      otRatePeriods: [],
      familyDeductionPeriods: [],
      taxBracketPeriods: [],
      taxWithholdingPeriods: [],
      taxExemptionPeriods: [],
      taxExemptionRules: { ...EMPTY_SETTINGS.taxExemptionRules! }
    };
  }

  const base: SystemSettings = {
    ...EMPTY_SETTINGS,
    ...incoming
  };

  if (!Array.isArray(base.departments)) {
    base.departments = [];
  } else {
    base.departments = normalizeDepartmentLevels(base.departments);
  }
  if (!Array.isArray(base.positions)) {
    base.positions = [];
  }
  if (!Array.isArray(base.holidays)) {
    base.holidays = [];
  }
  if (!Array.isArray(base.taxBrackets)) {
    base.taxBrackets = [];
  }
  if (!Array.isArray(base.allowanceCatalog)) {
    base.allowanceCatalog = [];
  }

  if (!base.monthlyStandardConfigs || typeof base.monthlyStandardConfigs !== 'object') {
    base.monthlyStandardConfigs = {};
  }
  if (!base.monthlyPolicyConfigs || typeof base.monthlyPolicyConfigs !== 'object') {
    base.monthlyPolicyConfigs = {};
  }
  if (!base.monthlyEmployeeTaxMethods || typeof base.monthlyEmployeeTaxMethods !== 'object') {
    base.monthlyEmployeeTaxMethods = {};
  }
  if (!base.monthlyOtherTaxDeductions || typeof base.monthlyOtherTaxDeductions !== 'object') {
    base.monthlyOtherTaxDeductions = {};
  }
  if (!base.monthlyPayrollStatuses || typeof base.monthlyPayrollStatuses !== 'object') {
    base.monthlyPayrollStatuses = {};
  }

  if (!Array.isArray(base.insuranceRatePeriods)) {
    base.insuranceRatePeriods = [];
  }
  if (!Array.isArray(base.otRatePeriods)) {
    base.otRatePeriods = [];
  }
  if (!Array.isArray(base.familyDeductionPeriods)) {
    base.familyDeductionPeriods = [];
  }
  if (!Array.isArray(base.taxBracketPeriods)) {
    base.taxBracketPeriods = [];
  }
  if (!Array.isArray(base.taxWithholdingPeriods)) {
    base.taxWithholdingPeriods = [];
  }
  if (!Array.isArray(base.taxExemptionPeriods)) {
    base.taxExemptionPeriods = [];
  }

  if (!base.taxExemptionRules || typeof base.taxExemptionRules !== 'object') {
    base.taxExemptionRules = { ...EMPTY_SETTINGS.taxExemptionRules! };
  }

  if (typeof base.companyName !== 'string') {
    base.companyName = '';
  }

  if (typeof base.currentMonth !== 'number' || base.currentMonth < 1 || base.currentMonth > 12) {
    base.currentMonth = new Date().getMonth() + 1;
  }

  if (typeof base.currentYear !== 'number' || base.currentYear < 1990) {
    base.currentYear = new Date().getFullYear();
  }

  if (base.autoSaveSettings === undefined) {
    base.autoSaveSettings = true;
  }

  return base;
}

/**
 * Đảm bảo danh sách nhân viên luôn là mảng hợp lệ (không tự điền dữ liệu mẫu)
 */
export function sanitizeEmployees(incoming?: any): Employee[] {
  if (!Array.isArray(incoming)) {
    return [];
  }
  return incoming
    .filter(e => e && typeof e === 'object' && e.id && e.fullName)
    .map(e => ({
      ...e,
      fullName: typeof e.fullName === 'string' ? e.fullName.toLocaleUpperCase('vi-VN') : ''
    }));
}

/**
 * Đảm bảo danh sách người phụ thuộc luôn là mảng hợp lệ (không tự điền dữ liệu mẫu)
 */
export function sanitizeDependents(incoming?: any): Dependent[] {
  if (!Array.isArray(incoming)) {
    return [];
  }
  return incoming
    .filter(d => d && typeof d === 'object' && d.id)
    .map(d => ({
      ...d,
      fullName: typeof d.fullName === 'string' ? d.fullName.toLocaleUpperCase('vi-VN') : ''
    }));
}

/**
 * Đảm bảo danh sách bảo hiểm luôn là mảng hợp lệ (không tự điền dữ liệu mẫu)
 */
export function sanitizeInsurances(incoming?: any): InsuranceRecord[] {
  if (!Array.isArray(incoming)) {
    return [];
  }
  return incoming.filter(i => i && typeof i === 'object' && i.id);
}

/**
 * Đảm bảo danh sách ăn ca luôn là mảng hợp lệ (không tự điền dữ liệu mẫu)
 */
export function sanitizeMealRegistrations(incoming?: any): MealRegistration[] {
  if (!Array.isArray(incoming)) {
    return [];
  }
  return incoming.filter(m => m && typeof m === 'object' && m.id);
}

/**
 * Đảm bảo danh sách phụ cấp đặc thù luôn là mảng hợp lệ (không tự điền dữ liệu mẫu)
 */
export function sanitizeSpecialAllowances(incoming?: any): SpecialAllowance[] {
  if (!Array.isArray(incoming)) {
    return [];
  }
  return incoming.filter(a => a && typeof a === 'object' && a.id);
}

/**
 * Đảm bảo danh sách chấm công luôn là mảng hợp lệ (không tự điền dữ liệu mẫu)
 */
export function sanitizeTimekeepings(incoming?: any): TimekeepingRecord[] {
  if (!Array.isArray(incoming)) {
    return [];
  }
  return incoming.filter(t => t && typeof t === 'object' && t.id);
}

/**
 * Đảm bảo danh sách nhật ký hoạt động luôn là mảng hợp lệ
 */
export function sanitizeActivityLogs(incoming?: any): ActivityLogEntry[] {
  if (!Array.isArray(incoming)) {
    return [];
  }
  return incoming.filter(l => l && typeof l === 'object' && l.id && l.timestamp);
}

/**
 * Đảm bảo danh sách chi lương (theo dõi công nợ lương) luôn là mảng hợp lệ (không tự điền dữ liệu mẫu)
 */
export function sanitizeSalaryDisbursements(incoming?: any): SalaryDisbursement[] {
  if (!Array.isArray(incoming)) {
    return [];
  }
  return incoming
    .filter(d => d && typeof d === 'object' && d.id)
    .map(d => ({
      ...d,
      id: String(d.id),
      paymentDate: String(d.paymentDate || '').trim(),
      employeeId: String(d.employeeId || '').trim(),
      payrollMonth: d.payrollMonth ? String(d.payrollMonth).trim() : '',
      paidAmount: Math.max(0, Number(d.paidAmount) || 0),
      paymentMethod: d.paymentMethod === 'cash' ? 'cash' : 'transfer'
    }));
}
