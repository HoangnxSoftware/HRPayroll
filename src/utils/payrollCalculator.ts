import {
  SystemSettings,
  Employee,
  Dependent,
  DependentDeductionPeriod,
  InsuranceRecord,
  InsuranceRatePeriod,
  OvertimeRatePeriod,
  FamilyDeductionPeriod,
  TaxBracketPeriod,
  TaxWithholdingPeriod,
  TaxExemptionPeriod,
  MealRegistration,
  SpecialAllowance,
  TimekeepingRecord,
  PayrollRecord,
  FixedDaysOffPolicy,
  Holiday,
  TaxBracket,
  TaxExemptionRules,
  TaxCalculationMethod,
  WorkHistoryItem,
  WorkStatus,
  SalaryCalculationBasis
} from '../types';

export interface EffectiveInsuranceRates {
  socialInsRateEmployee: number;
  healthInsRateEmployee: number;
  unemploymentInsRateEmployee: number;
  totalEmpRate: number;
  
  socialInsRateEmployer: number;
  healthInsRateEmployer: number;
  unemploymentInsRateEmployer: number;
  tradeUnionRateEmployer: number;
  totalErRate: number;
  
  totalRate: number;
  periodName?: string;
  note?: string;
}

/**
 * Trả về danh sách năm làm việc khả dụng để chọn trong toàn bộ hệ thống.
 * Mặc định hỗ trợ dải năm rộng từ 2020 đến 2035,
 * và tự động mở rộng nếu năm đang chọn nằm ngoài khoảng này.
 */
export const getAvailableYears = (
  selectedYear?: number,
  baseStart: number = 2020,
  baseEnd: number = 2035
): number[] => {
  const currentY = Number(selectedYear) || new Date().getFullYear();
  const start = Math.min(baseStart, currentY - 2);
  const end = Math.max(baseEnd, currentY + 3);
  const years: number[] = [];
  for (let y = start; y <= end; y++) {
    years.push(y);
  }
  return years;
};

/**
 * Lấy tỷ lệ trích đóng BHXH có hiệu lực cho một tháng cụ thể (theo giai đoạn thiết lập trong cài đặt hệ thống)
 * Nếu quy định pháp luật thay đổi theo từng thời kỳ, hệ thống sẽ tự động áp dụng đúng tỷ lệ của giai đoạn đó.
 */
const findMatchingPeriod = <T extends { fromMonth: string; toMonth?: string }>(
  periods: T[] | undefined,
  monthKey: string
): T | undefined => {
  if (!periods || periods.length === 0) return undefined;
  const sorted = [...periods].sort((a, b) =>
    normalizeToMonthKey(b.fromMonth).localeCompare(normalizeToMonthKey(a.fromMonth))
  );
  return sorted.find(p => {
    const fromM = p.fromMonth ? normalizeToMonthKey(p.fromMonth) : '';
    const toM = p.toMonth ? normalizeToMonthKey(p.toMonth) : '';
    const fromOk = !fromM || monthKey >= fromM;
    const toOk = !toM || monthKey <= toM;
    return fromOk && toOk;
  });
};

export interface PeriodTimeRange {
  id?: string;
  fromMonth: string;
  toMonth?: string;
}

export interface PeriodOverlapPair<T extends PeriodTimeRange> {
  first: T;
  second: T;
  firstIndex: number;
  secondIndex: number;
  overlapFrom: string;
  overlapTo: string;
  rangeLabel: string;
}

export interface PeriodOverlapAnalysis<T extends PeriodTimeRange> {
  hasOverlap: boolean;
  pairs: PeriodOverlapPair<T>[];
  overlappingIds: Set<string>;
  overlappingIndices: Set<number>;
  conflictMessagesByKey: Map<string, string[]>;
  summaryMessage: string;
}

export interface CandidatePeriodOverlapConflict<T extends PeriodTimeRange> {
  item: T;
  index: number;
  itemLabel: string;
  overlapFrom: string;
  overlapTo: string;
  rangeLabel: string;
}

export interface CandidatePeriodOverlapResult<T extends PeriodTimeRange> {
  hasOverlap: boolean;
  conflicts: CandidatePeriodOverlapConflict<T>[];
  summaryMessage: string;
}

export const formatPeriodOverlapRange = (overlapFrom: string, overlapTo: string): string => {
  if (!overlapFrom) return '';
  if (!overlapTo) return `từ ${overlapFrom} trở đi`;
  if (overlapFrom === overlapTo) return `tháng ${overlapFrom}`;
  return `${overlapFrom} → ${overlapTo}`;
};

const getNormalizedPeriodBounds = (fromMonth?: string, toMonth?: string): { start: string; end: string; valid: boolean } => {
  const start = normalizeToMonthKey(fromMonth);
  const rawEnd = toMonth ? normalizeToMonthKey(toMonth) : '';
  if (!/^\d{4}-\d{2}$/.test(start)) {
    return { start: '', end: '', valid: false };
  }
  const end = /^\d{4}-\d{2}$/.test(rawEnd) ? rawEnd : '9999-12';
  if (end < start) {
    return { start, end, valid: false };
  }
  return { start, end, valid: true };
};

/**
 * Phát hiện tất cả các cặp giai đoạn bị trùng thời gian trong một danh sách quá trình (Từ tháng → Đến tháng).
 */
export const findPeriodOverlaps = <T extends PeriodTimeRange>(
  periods: T[] | undefined,
  getLabel?: (item: T, index: number) => string
): PeriodOverlapAnalysis<T> => {
  const empty: PeriodOverlapAnalysis<T> = {
    hasOverlap: false,
    pairs: [],
    overlappingIds: new Set<string>(),
    overlappingIndices: new Set<number>(),
    conflictMessagesByKey: new Map<string, string[]>(),
    summaryMessage: ''
  };
  if (!periods || periods.length < 2) return empty;

  const pairs: PeriodOverlapPair<T>[] = [];
  const overlappingIds = new Set<string>();
  const overlappingIndices = new Set<number>();
  const conflictMessagesByKey = new Map<string, string[]>();

  const defaultLabel = (item: T, idx: number) => {
    const f = normalizeToMonthKey(item.fromMonth) || item.fromMonth || `#${idx + 1}`;
    const t = item.toMonth ? (normalizeToMonthKey(item.toMonth) || item.toMonth) : 'Đến nay';
    return `${f} → ${t}`;
  };

  for (let i = 0; i < periods.length; i++) {
    const a = periods[i];
    const boundsA = getNormalizedPeriodBounds(a.fromMonth, a.toMonth);
    if (!boundsA.valid) continue;

    for (let j = i + 1; j < periods.length; j++) {
      const b = periods[j];
      const boundsB = getNormalizedPeriodBounds(b.fromMonth, b.toMonth);
      if (!boundsB.valid) continue;

      if (boundsA.start <= boundsB.end && boundsB.start <= boundsA.end) {
        const overlapFrom = boundsA.start > boundsB.start ? boundsA.start : boundsB.start;
        const minEnd = boundsA.end < boundsB.end ? boundsA.end : boundsB.end;
        const overlapTo = minEnd === '9999-12' ? '' : minEnd;
        const rangeLabel = formatPeriodOverlapRange(overlapFrom, overlapTo);

        pairs.push({
          first: a,
          second: b,
          firstIndex: i,
          secondIndex: j,
          overlapFrom,
          overlapTo,
          rangeLabel
        });

        overlappingIndices.add(i);
        overlappingIndices.add(j);
        if (a.id) overlappingIds.add(a.id);
        if (b.id) overlappingIds.add(b.id);

        const labelA = getLabel ? getLabel(a, i) : defaultLabel(a, i);
        const labelB = getLabel ? getLabel(b, j) : defaultLabel(b, j);

        const keyA = a.id || `idx-${i}`;
        const keyB = b.id || `idx-${j}`;
        conflictMessagesByKey.set(keyA, [
          ...(conflictMessagesByKey.get(keyA) || []),
          `Trùng với "${labelB}" (${rangeLabel})`
        ]);
        conflictMessagesByKey.set(keyB, [
          ...(conflictMessagesByKey.get(keyB) || []),
          `Trùng với "${labelA}" (${rangeLabel})`
        ]);
      }
    }
  }

  const summaryMessage = pairs.length > 0
    ? pairs
        .slice(0, 3)
        .map(p => {
          const la = getLabel ? getLabel(p.first, p.firstIndex) : defaultLabel(p.first, p.firstIndex);
          const lb = getLabel ? getLabel(p.second, p.secondIndex) : defaultLabel(p.second, p.secondIndex);
          return `[${la}] trùng [${lb}] (${p.rangeLabel})`;
        })
        .join('; ') + (pairs.length > 3 ? ` và ${pairs.length - 3} cặp khác` : '')
    : '';

  return {
    hasOverlap: pairs.length > 0,
    pairs,
    overlappingIds,
    overlappingIndices,
    conflictMessagesByKey,
    summaryMessage
  };
};

/**
 * Kiểm tra xem một giai đoạn đang nhập/sửa có bị trùng thời gian với các giai đoạn khác đã có hay không.
 */
export const findCandidatePeriodOverlaps = <T extends PeriodTimeRange>(
  periods: T[] | undefined,
  candidate: { id?: string | null; fromMonth: string; toMonth?: string; isOngoing?: boolean },
  getLabel?: (item: T, index: number) => string
): CandidatePeriodOverlapResult<T> => {
  const empty: CandidatePeriodOverlapResult<T> = {
    hasOverlap: false,
    conflicts: [],
    summaryMessage: ''
  };
  if (!periods || periods.length === 0) return empty;

  const candidateTo = candidate.isOngoing ? '' : (candidate.toMonth || '');
  const candBounds = getNormalizedPeriodBounds(candidate.fromMonth, candidateTo);
  if (!candBounds.valid) return empty;

  const conflicts: CandidatePeriodOverlapConflict<T>[] = [];
  const defaultLabel = (item: T, idx: number) => {
    const f = normalizeToMonthKey(item.fromMonth) || item.fromMonth || `#${idx + 1}`;
    const t = item.toMonth ? (normalizeToMonthKey(item.toMonth) || item.toMonth) : 'Đến nay';
    return `${f} → ${t}`;
  };

  periods.forEach((item, index) => {
    if (candidate.id && item.id && item.id === candidate.id) return;
    const itemBounds = getNormalizedPeriodBounds(item.fromMonth, item.toMonth);
    if (!itemBounds.valid) return;

    if (candBounds.start <= itemBounds.end && itemBounds.start <= candBounds.end) {
      const overlapFrom = candBounds.start > itemBounds.start ? candBounds.start : itemBounds.start;
      const minEnd = candBounds.end < itemBounds.end ? candBounds.end : itemBounds.end;
      const overlapTo = minEnd === '9999-12' ? '' : minEnd;
      const rangeLabel = formatPeriodOverlapRange(overlapFrom, overlapTo);
      const itemLabel = getLabel ? getLabel(item, index) : defaultLabel(item, index);
      conflicts.push({
        item,
        index,
        itemLabel,
        overlapFrom,
        overlapTo,
        rangeLabel
      });
    }
  });

  const summaryMessage = conflicts.length > 0
    ? conflicts.map(c => `"${c.itemLabel}" (trùng tại ${c.rangeLabel})`).join('; ')
    : '';

  return {
    hasOverlap: conflicts.length > 0,
    conflicts,
    summaryMessage
  };
};

export const getInsuranceRatesForMonth = (
  settings: SystemSettings,
  year?: number,
  month?: number
): EffectiveInsuranceRates => {
  const y = year ?? settings.currentYear;
  const m = month ?? settings.currentMonth;
  const monthKey = `${y}-${String(m).padStart(2, '0')}`;

  const matched = findMatchingPeriod(settings.insuranceRatePeriods, monthKey);
  if (matched) {
    const empSoc = matched.socialInsRateEmployee ?? 8.0;
    const empHea = matched.healthInsRateEmployee ?? 1.5;
    const empUne = matched.unemploymentInsRateEmployee ?? 1.0;
    const totalEmp = Number((empSoc + empHea + empUne).toFixed(2));

    const erSoc = matched.socialInsRateEmployer ?? 17.5;
    const erHea = matched.healthInsRateEmployer ?? 3.0;
    const erUne = matched.unemploymentInsRateEmployer ?? 1.0;
    const erUnion = matched.tradeUnionRateEmployer ?? 2.0;
    const totalEr = Number((erSoc + erHea + erUne + erUnion).toFixed(2));

    return {
      socialInsRateEmployee: empSoc,
      healthInsRateEmployee: empHea,
      unemploymentInsRateEmployee: empUne,
      totalEmpRate: totalEmp,
      socialInsRateEmployer: erSoc,
      healthInsRateEmployer: erHea,
      unemploymentInsRateEmployer: erUne,
      tradeUnionRateEmployer: erUnion,
      totalErRate: totalEr,
      totalRate: Number((totalEmp + totalEr).toFixed(2)),
      periodName: matched.name || `Giai đoạn ${matched.fromMonth}${matched.toMonth ? ` đến ${matched.toMonth}` : ' đến nay'}`,
      note: matched.note
    };
  }

  // Fallback về thiết lập chuẩn ở cấp độ cao nhất của Settings
  const empSoc = settings.socialInsRateEmployee ?? 8.0;
  const empHea = settings.healthInsRateEmployee ?? 1.5;
  const empUne = settings.unemploymentInsRateEmployee ?? 1.0;
  const totalEmp = Number((empSoc + empHea + empUne).toFixed(2));

  const erSoc = settings.socialInsRateEmployer ?? 17.5;
  const erHea = settings.healthInsRateEmployer ?? 3.0;
  const erUne = settings.unemploymentInsRateEmployer ?? 1.0;
  const erUnion = settings.tradeUnionRateEmployer ?? 2.0;
  const totalEr = Number((erSoc + erHea + erUne + erUnion).toFixed(2));

  return {
    socialInsRateEmployee: empSoc,
    healthInsRateEmployee: empHea,
    unemploymentInsRateEmployee: empUne,
    totalEmpRate: totalEmp,
    socialInsRateEmployer: erSoc,
    healthInsRateEmployer: erHea,
    unemploymentInsRateEmployer: erUne,
    tradeUnionRateEmployer: erUnion,
    totalErRate: totalEr,
    totalRate: Number((totalEmp + totalEr).toFixed(2)),
    periodName: 'Chuẩn quy định hệ thống',
    note: ''
  };
};

export interface EffectiveOvertimeRates {
  otWeekdayRate: number;
  otWeekendRate: number;
  otHolidayRate: number;
  otNightBonusRate: number;
  periodName?: string;
  note?: string;
}

export const getOvertimeRatesForMonth = (
  settings: SystemSettings,
  year?: number,
  month?: number
): EffectiveOvertimeRates => {
  const y = year ?? settings?.currentYear ?? 2026;
  const m = month ?? settings?.currentMonth ?? 9;
  const monthKey = `${y}-${String(m).padStart(2, '0')}`;
  const matched = findMatchingPeriod(settings?.otRatePeriods, monthKey);
  if (matched) {
    return {
      otWeekdayRate: matched.otWeekdayRate ?? 1.5,
      otWeekendRate: matched.otWeekendRate ?? 2.0,
      otHolidayRate: matched.otHolidayRate ?? 3.0,
      otNightBonusRate: matched.otNightBonusRate ?? 0.3,
      periodName: matched.name || `Giai đoạn ${matched.fromMonth}${matched.toMonth ? ` đến ${matched.toMonth}` : ' đến nay'}`,
      note: matched.note
    };
  }
  return {
    otWeekdayRate: settings?.otWeekdayRate ?? 1.5,
    otWeekendRate: settings?.otWeekendRate ?? 2.0,
    otHolidayRate: settings?.otHolidayRate ?? 3.0,
    otNightBonusRate: settings?.otNightBonusRate ?? 0.3,
    periodName: 'Mặc định hệ thống',
    note: ''
  };
};

export interface EffectiveFamilyDeductions {
  personalDeduction: number;
  dependentDeduction: number;
  monthlyMealFlatRate: number;
  periodName?: string;
  note?: string;
}

export const getFamilyDeductionsForMonth = (
  settings: SystemSettings,
  year?: number,
  month?: number
): EffectiveFamilyDeductions => {
  const y = year ?? settings?.currentYear ?? 2026;
  const m = month ?? settings?.currentMonth ?? 9;
  const monthKey = `${y}-${String(m).padStart(2, '0')}`;
  const matched = findMatchingPeriod(settings?.familyDeductionPeriods, monthKey);
  if (matched) {
    return {
      personalDeduction: matched.personalDeduction ?? settings?.personalDeduction ?? 15500000,
      dependentDeduction: matched.dependentDeduction ?? settings?.dependentDeduction ?? 6200000,
      monthlyMealFlatRate: matched.monthlyMealFlatRate ?? settings?.monthlyMealFlatRate ?? 1200000,
      periodName: matched.name || `Giai đoạn ${matched.fromMonth}${matched.toMonth ? ` đến ${matched.toMonth}` : ' đến nay'}`,
      note: matched.note
    };
  }
  return {
    personalDeduction: settings?.personalDeduction ?? 15500000,
    dependentDeduction: settings?.dependentDeduction ?? 6200000,
    monthlyMealFlatRate: settings?.monthlyMealFlatRate ?? 1200000,
    periodName: 'Mặc định hệ thống',
    note: ''
  };
};

export const getTaxBracketsForMonth = (
  settings: SystemSettings,
  year?: number,
  month?: number
): { brackets: TaxBracket[]; periodName?: string; note?: string } => {
  const y = year ?? settings?.currentYear ?? 2026;
  const m = month ?? settings?.currentMonth ?? 9;
  const monthKey = `${y}-${String(m).padStart(2, '0')}`;
  const matched = findMatchingPeriod(settings?.taxBracketPeriods, monthKey);
  if (matched && matched.brackets && matched.brackets.length > 0) {
    return {
      brackets: matched.brackets,
      periodName: matched.name || `Giai đoạn ${matched.fromMonth}${matched.toMonth ? ` đến ${matched.toMonth}` : ' đến nay'}`,
      note: matched.note
    };
  }
  return {
    brackets: Array.isArray(settings?.taxBrackets) ? settings.taxBrackets : DEFAULT_TAX_BRACKETS,
    periodName: Array.isArray(settings?.taxBrackets) && settings.taxBrackets.length === 0 ? 'Chưa thiết lập biểu thuế' : 'Mặc định hệ thống',
    note: ''
  };
};

export interface EffectiveTaxWithholding {
  taxWithholdingRateResident: number;
  taxWithholdingThreshold: number;
  taxWithholdingRateNonResident: number;
  periodName?: string;
  note?: string;
}

export const getTaxWithholdingForMonth = (
  settings: SystemSettings,
  year?: number,
  month?: number
): EffectiveTaxWithholding => {
  const y = year ?? settings?.currentYear ?? 2026;
  const m = month ?? settings?.currentMonth ?? 9;
  const monthKey = `${y}-${String(m).padStart(2, '0')}`;
  const matched = findMatchingPeriod(settings?.taxWithholdingPeriods, monthKey);
  if (matched) {
    return {
      taxWithholdingRateResident: matched.taxWithholdingRateResident ?? 10,
      taxWithholdingThreshold: matched.taxWithholdingThreshold ?? 5000000,
      taxWithholdingRateNonResident: matched.taxWithholdingRateNonResident ?? 20,
      periodName: matched.name || `Giai đoạn ${matched.fromMonth}${matched.toMonth ? ` đến ${matched.toMonth}` : ' đến nay'}`,
      note: matched.note
    };
  }
  return {
    taxWithholdingRateResident: settings?.taxWithholdingRateResident ?? 10,
    taxWithholdingThreshold: settings?.taxWithholdingThreshold ?? 5000000,
    taxWithholdingRateNonResident: settings?.taxWithholdingRateNonResident ?? 20,
    periodName: 'Mặc định hệ thống',
    note: ''
  };
};

export const getTaxExemptionRulesForMonth = (
  settings: SystemSettings,
  year?: number,
  month?: number
): { rules: TaxExemptionRules; periodName?: string; note?: string } => {
  const y = year ?? settings?.currentYear ?? 2026;
  const m = month ?? settings?.currentMonth ?? 9;
  const monthKey = `${y}-${String(m).padStart(2, '0')}`;
  const matched = findMatchingPeriod(settings?.taxExemptionPeriods, monthKey);
  if (matched && matched.rules) {
    return {
      rules: matched.rules,
      periodName: matched.name || `Giai đoạn ${matched.fromMonth}${matched.toMonth ? ` đến ${matched.toMonth}` : ' đến nay'}`,
      note: matched.note
    };
  }
  return {
    rules: settings?.taxExemptionRules || DEFAULT_TAX_EXEMPTION_RULES,
    periodName: 'Mặc định hệ thống',
    note: ''
  };
};

/**
 * Chuẩn hóa chuỗi tháng/năm về định dạng YYYY-MM chuẩn
 * Hỗ trợ các định dạng: 'YYYY-MM', 'MM/YYYY', 'M/YYYY', 'YYYY/MM', 'MM-YYYY', 'YYYY-MM-DD', v.v.
 */
export const normalizeToMonthKey = (val?: string | number): string => {
  if (!val) return '';
  if (typeof val === 'number' || (!isNaN(Number(val)) && !String(val).includes('-') && !String(val).includes('/'))) {
    const num = Number(val);
    if (num > 30000 && num < 60000) {
      const date = new Date((num - (25567 + 2)) * 86400 * 1000);
      if (!isNaN(date.getTime())) {
        return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`;
      }
    }
  }
  let s = String(val).trim();
  if (!s) return '';
  s = s.replace(/^[Tt]háng\s*/i, '').replace(/^[Tt]\s*/i, '').trim();

  // 1. Khớp định dạng 3 phần: DD[-/. ]MM[-/. ]YYYY (vd: 01/01/2026, 31/03/2026, 15-04-2026)
  const dmy = s.match(/(?:^|[^\d])(\d{1,2})[-/. ](\d{1,2})[-/. ](19\d\d|20\d\d)(?:[^\d]|$)/);
  if (dmy) {
    const m = parseInt(dmy[2], 10);
    const y = parseInt(dmy[3], 10);
    if (m >= 1 && m <= 12) {
      return `${y}-${String(m).padStart(2, '0')}`;
    }
  }

  // 2. Khớp định dạng 3 phần năm đứng đầu: YYYY[-/. ]MM[-/. ]DD (vd: 2026-01-01, 2026/03/31)
  const ymd = s.match(/(?:^|[^\d])(19\d\d|20\d\d)[-/. ](\d{1,2})[-/. ](\d{1,2})(?:[^\d]|$)/);
  if (ymd) {
    const y = parseInt(ymd[1], 10);
    const m = parseInt(ymd[2], 10);
    if (m >= 1 && m <= 12) {
      return `${y}-${String(m).padStart(2, '0')}`;
    }
  }

  // 3. Khớp định dạng 2 phần năm đứng đầu: YYYY[-/. ]MM (vd: 2026-01, 2026/04, 2026.04)
  const yFirst = s.match(/(?:^|[^\d])(19\d\d|20\d\d)[-/. ](\d{1,2})(?:[^\d]|$)/);
  if (yFirst) {
    const y = parseInt(yFirst[1], 10);
    const m = parseInt(yFirst[2], 10);
    if (m >= 1 && m <= 12) {
      return `${y}-${String(m).padStart(2, '0')}`;
    }
  }

  // 4. Khớp định dạng 2 phần năm đứng cuối: MM[-/. ]YYYY hoặc MM năm YYYY (vd: 01/2026, 04/2026, 4/2026, 03 năm 2026)
  const my = s.match(/(?:^|[^\d])(\d{1,2})\s*(?:[-/. ]|năm)\s*(19\d\d|20\d\d)(?:[^\d]|$)/i);
  if (my) {
    const m = parseInt(my[1], 10);
    const y = parseInt(my[2], 10);
    if (m >= 1 && m <= 12) {
      return `${y}-${String(m).padStart(2, '0')}`;
    }
  }

  return s.slice(0, 7);
};

/**
 * Lấy mức lương đóng BHXH có hiệu lực của nhân viên theo tháng và năm cụ thể,
 * ưu tiên lấy từ Quá trình đóng BHXH (insurance.history) theo từng giai đoạn fromMonth -> toMonth.
 * Ví dụ: từ tháng 01/2026 đến tháng 03/2026 lương đóng là 5.000.000, từ 04/2026 đến nay là 8.000.000.
 */
export const getEffectiveInsuranceSalaryForMonth = (
  insurance: InsuranceRecord | undefined,
  employee: Employee | undefined,
  month: number,
  year: number
): { salary: number; isParticipating: boolean; note?: string } => {
  if (!insurance || !insurance.isParticipating) {
    return { salary: 0, isParticipating: false };
  }

  const monthKey = `${year}-${String(month).padStart(2, '0')}`;

  // 1. Kiểm tra Quá trình đóng BHXH (insurance.history) trước tiên
  if (insurance.history && insurance.history.length > 0) {
    // Sắp xếp các mốc lịch sử theo fromMonth tăng dần để tìm mốc bắt đầu sớm nhất
    const sortedAsc = [...insurance.history].sort((a, b) => {
      const ma = normalizeToMonthKey(a.fromMonth);
      const mb = normalizeToMonthKey(b.fromMonth);
      return ma.localeCompare(mb);
    });

    // Mốc thời gian bắt đầu đóng sớm nhất từ lịch sử đóng
    const earliestFromM = normalizeToMonthKey(sortedAsc[0].fromMonth);

    // Thời điểm bắt đầu tham gia thực tế (nếu có lịch sử thì mốc sớm nhất trong lịch sử là căn cứ bắt đầu)
    const effectiveStart = earliestFromM || (insurance.startDate ? normalizeToMonthKey(insurance.startDate) : '');
    if (effectiveStart && monthKey < effectiveStart) {
      return { salary: 0, isParticipating: false, note: 'Chưa đến thời điểm bắt đầu đóng BHXH' };
    }

    // Sắp xếp các mốc lịch sử theo fromMonth giảm dần (ưu tiên mốc mới nhất trước)
    const sortedDesc = [...insurance.history].sort((a, b) => {
      const mb = normalizeToMonthKey(b.fromMonth);
      const ma = normalizeToMonthKey(a.fromMonth);
      return mb.localeCompare(ma);
    });
    
    // Tìm mốc phù hợp: fromMonth <= monthKey && (!toMonth || monthKey <= toMonth)
    const matched = sortedDesc.find(h => {
      const fromM = normalizeToMonthKey(h.fromMonth);
      const toM = h.toMonth ? normalizeToMonthKey(h.toMonth) : '';
      if (!fromM) return false;
      return monthKey >= fromM && (!toM || monthKey <= toM);
    });

    if (matched) {
      return {
        salary: Number(matched.salary) || 0,
        isParticipating: true,
        note: matched.note
      };
    }

    // Nếu monthKey sau mốc mới nhất (kể cả khi mốc đó có toMonth và monthKey vượt qua toMonth)
    const latest = sortedDesc[0];
    const latestFromM = normalizeToMonthKey(latest.fromMonth);
    const latestToM = latest.toMonth ? normalizeToMonthKey(latest.toMonth) : '';
    if (latest && latestFromM && monthKey >= latestFromM) {
      return {
        salary: Number(latest.salary) || Number(insurance.insuranceSalary) || (employee ? Number(employee.baseSalary) : 0),
        isParticipating: true,
        note: latest.note || 'Theo mức đóng giai đoạn gần nhất'
      };
    }

    // Nếu monthKey nhỏ hơn mốc sớm nhất nhưng không bị chặn bởi effectiveStart
    const earliest = sortedAsc[0];
    if (earliest) {
      return {
        salary: Number(earliest.salary) || Number(insurance.insuranceSalary) || (employee ? Number(employee.baseSalary) : 0),
        isParticipating: true,
        note: earliest.note
      };
    }
  }

  // 2. Nếu không có history, kiểm tra thời điểm bắt đầu tham gia nếu có
  if (insurance.startDate) {
    const startMonthKey = normalizeToMonthKey(insurance.startDate);
    if (startMonthKey && monthKey < startMonthKey) {
      return { salary: 0, isParticipating: false, note: 'Chưa đến thời điểm bắt đầu đóng' };
    }
  }

  // 3. Mặc định: Lấy mức lương đóng ghi trên hồ sơ bảo hiểm hoặc lương cơ bản của nhân viên
  const defaultSalary = Number(insurance.insuranceSalary) || (employee ? Number(employee.baseSalary) : 0);
  return {
    salary: defaultSalary,
    isParticipating: true,
    note: insurance.note
  };
};

/**
 * Lấy mức lương đóng BHXH đối chiếu cho một thời điểm hoặc giai đoạn cụ thể (fromMonth).
 * Chuẩn hóa ngày tháng triệt để (YYYY-MM, MM/YYYY, DD/MM/YYYY) để so khớp chính xác với Quá trình đóng BHXH (insurance.history).
 * Hỗ trợ in Hợp đồng lao động theo từng giai đoạn làm việc với mức lương đóng BHXH đối chiếu tương ứng.
 */
export const getEffectiveInsuranceSalaryForPeriod = (
  insurance: InsuranceRecord | undefined,
  employee: Employee | undefined,
  periodFromMonth?: string,
  fallbackBaseSalary?: number
): number => {
  const defaultFallback = fallbackBaseSalary !== undefined ? fallbackBaseSalary : (employee ? Number(employee.baseSalary) || 0 : 0);

  if (!insurance) {
    return defaultFallback;
  }

  // 1. Nếu có Quá trình đóng BHXH (insurance.history)
  if (insurance.history && insurance.history.length > 0) {
    const periodMonthKey = normalizeToMonthKey(periodFromMonth);

    // Sắp xếp các mốc lịch sử theo fromMonth giảm dần (ưu tiên mốc gần nhất)
    const sortedDesc = [...insurance.history].sort((a, b) => {
      const mb = normalizeToMonthKey(b.fromMonth);
      const ma = normalizeToMonthKey(a.fromMonth);
      return mb.localeCompare(ma);
    });

    if (periodMonthKey) {
      // 1.1 Tìm mốc bao trùm: fromMonth <= periodMonthKey && (!toMonth || periodMonthKey <= toMonth)
      const matched = sortedDesc.find(h => {
        const fromM = normalizeToMonthKey(h.fromMonth);
        const toM = h.toMonth ? normalizeToMonthKey(h.toMonth) : '';
        if (!fromM) return false;
        return periodMonthKey >= fromM && (!toM || periodMonthKey <= toM);
      });

      if (matched && Number(matched.salary) > 0) {
        return Number(matched.salary);
      }

      // 1.2 Nếu periodMonthKey lớn hơn mốc mới nhất (kể cả mốc đó có toMonth)
      const latest = sortedDesc[0];
      const latestFromM = normalizeToMonthKey(latest.fromMonth);
      if (latest && latestFromM && periodMonthKey >= latestFromM && Number(latest.salary) > 0) {
        return Number(latest.salary);
      }

      // 1.3 Nếu periodMonthKey nhỏ hơn mốc sớm nhất, lấy mốc sớm nhất đó
      const sortedAsc = [...insurance.history].sort((a, b) => {
        const ma = normalizeToMonthKey(a.fromMonth);
        const mb = normalizeToMonthKey(b.fromMonth);
        return ma.localeCompare(mb);
      });
      const earliest = sortedAsc[0];
      const earliestFromM = normalizeToMonthKey(earliest.fromMonth);
      if (earliest && earliestFromM && periodMonthKey <= earliestFromM && Number(earliest.salary) > 0) {
        return Number(earliest.salary);
      }
    } else {
      // Nếu không có periodMonthKey, lấy mốc mới nhất đang áp dụng hoặc mốc đầu tiên có lương
      const ongoing = sortedDesc.find(h => !h.toMonth);
      if (ongoing && Number(ongoing.salary) > 0) {
        return Number(ongoing.salary);
      }
      if (sortedDesc[0] && Number(sortedDesc[0].salary) > 0) {
        return Number(sortedDesc[0].salary);
      }
    }
  }

  // 2. Nếu không có lịch sử hoặc không tìm thấy, lấy insurance.insuranceSalary nếu có
  if (insurance.insuranceSalary && Number(insurance.insuranceSalary) > 0) {
    return Number(insurance.insuranceSalary);
  }

  return defaultFallback;
};

export interface EffectiveDependentDeductionResult {
  isEligible: boolean;
  amount: number;
  status: 'active' | 'paused' | 'ended' | 'not_started' | 'expired';
  reason: string;
  period?: DependentDeductionPeriod;
}

/**
 * Đếm số tháng bao gồm cả 2 đầu mốc [fromMonth, toMonth] (định dạng YYYY-MM).
 */
export const countMonthsInPeriod = (
  fromMonth?: string,
  toMonth?: string,
  fallbackEndMonth?: string
): number => {
  const startKey = normalizeToMonthKey(fromMonth);
  const endKey = normalizeToMonthKey(toMonth || fallbackEndMonth);
  if (!startKey || !endKey) return 0;
  const [sy, sm] = startKey.split('-').map(Number);
  const [ey, em] = endKey.split('-').map(Number);
  if (!sy || !sm || !ey || !em) return 0;
  const diff = (ey - sy) * 12 + (em - sm) + 1;
  return diff > 0 ? diff : 0;
};

/**
 * Tra cứu trạng thái và mức giảm trừ người phụ thuộc có hiệu lực tại tháng/năm cụ thể,
 * ưu tiên lấy theo Quá trình tính giảm trừ người phụ thuộc (dep.deductionHistory) qua từng giai đoạn.
 */
export const getEffectiveDependentDeductionForMonth = (
  dep: Dependent,
  month: number,
  year: number,
  settings?: SystemSettings
): EffectiveDependentDeductionResult => {
  const monthKey = `${year}-${String(month).padStart(2, '0')}`;
  const settingsDefaultAmount = settings
    ? getFamilyDeductionsForMonth(settings, year, month).dependentDeduction
    : 6200000;

  if (dep.deductionHistory && dep.deductionHistory.length > 0) {
    const sortedAsc = [...dep.deductionHistory].sort((a, b) =>
      normalizeToMonthKey(a.fromMonth).localeCompare(normalizeToMonthKey(b.fromMonth))
    );
    const sortedDesc = [...sortedAsc].reverse();

    const matched = sortedDesc.find(p => {
      const fromM = normalizeToMonthKey(p.fromMonth);
      const toM = p.toMonth ? normalizeToMonthKey(p.toMonth) : '';
      if (!fromM) return false;
      return monthKey >= fromM && (!toM || monthKey <= toM);
    });

    if (matched) {
      const rawAmt = Number(matched.deductionAmount);
      const effectiveStatus = matched.status || (rawAmt > 0 ? 'active' : 'paused');
      if (effectiveStatus === 'paused') {
        return {
          isEligible: false,
          amount: 0,
          status: 'paused',
          reason: matched.note || 'Tạm ngừng tính giảm trừ trong giai đoạn này',
          period: matched
        };
      }
      if (effectiveStatus === 'ended' || rawAmt <= 0) {
        return {
          isEligible: false,
          amount: 0,
          status: 'ended',
          reason: matched.note || 'Đã kết thúc giảm trừ gia cảnh',
          period: matched
        };
      }
      return {
        isEligible: true,
        amount: rawAmt > 0 ? rawAmt : settingsDefaultAmount,
        status: 'active',
        reason: matched.note || 'Đang tính giảm trừ theo giai đoạn đã đăng ký',
        period: matched
      };
    }

    const earliestFrom = normalizeToMonthKey(sortedAsc[0].fromMonth);
    if (earliestFrom && monthKey < earliestFrom) {
      return {
        isEligible: false,
        amount: 0,
        status: 'not_started',
        reason: `Chưa đến tháng bắt đầu giảm trừ (${earliestFrom})`
      };
    }

    return {
      isEligible: false,
      amount: 0,
      status: 'expired',
      reason: 'Không nằm trong giai đoạn giảm trừ nào của quá trình đã đăng ký'
    };
  }

  // Trường hợp chưa tạo quá trình nhiều giai đoạn: sử dụng startDate / endDate trên hồ sơ NPT
  const startM = dep.startDate ? normalizeToMonthKey(dep.startDate) : '';
  const endM = dep.endDate ? normalizeToMonthKey(dep.endDate) : '';

  if (startM && monthKey < startM) {
    return {
      isEligible: false,
      amount: 0,
      status: 'not_started',
      reason: `Chưa đến tháng bắt đầu giảm trừ (${startM})`
    };
  }

  if (endM && monthKey > endM) {
    return {
      isEligible: false,
      amount: 0,
      status: 'expired',
      reason: `Đã hết thời hạn giảm trừ (${endM})`
    };
  }

  const fallbackAmount = settingsDefaultAmount || dep.deductionAmount || 6200000;
  return {
    isEligible: true,
    amount: fallbackAmount,
    status: 'active',
    reason: dep.note || 'Đang áp dụng giảm trừ theo hồ sơ đăng ký'
  };
};

/**
 * Đồng bộ lại startDate, endDate, deductionAmount trên bản ghi Dependent từ danh sách deductionHistory.
 */
export const syncDependentSummaryFromHistory = (
  dep: Dependent,
  history: DependentDeductionPeriod[],
  defaultAmount: number = 6200000
): Dependent => {
  if (!history || history.length === 0) {
    return {
      ...dep,
      deductionHistory: []
    };
  }

  const sorted = [...history].sort((a, b) =>
    normalizeToMonthKey(a.fromMonth).localeCompare(normalizeToMonthKey(b.fromMonth))
  );
  const firstFrom = normalizeToMonthKey(sorted[0].fromMonth) || dep.startDate;
  const lastPeriod = sorted[sorted.length - 1];
  const hasOngoing = sorted.some(p => !p.toMonth && (p.status || 'active') === 'active');
  const latestActive = [...sorted]
    .reverse()
    .find(p => (p.status || 'active') === 'active' && (Number(p.deductionAmount) || 0) > 0);

  return {
    ...dep,
    startDate: firstFrom,
    endDate: hasOngoing ? '' : (lastPeriod.toMonth ? normalizeToMonthKey(lastPeriod.toMonth) : ''),
    deductionAmount: latestActive ? Number(latestActive.deductionAmount) : (Number(lastPeriod.deductionAmount) || defaultAmount),
    deductionHistory: sorted
  };
};

/**
 * Tính số ngày công chuẩn trong tháng dựa vào lịch thực tế và chính sách ngày nghỉ cố định
 * - all_sundays: Nghỉ tất cả các ngày Chủ nhật (CN)
 * - half_sundays: Nghỉ 2 Chủ nhật trong tháng (1/2 CN, 2 CN còn lại đi làm bình thường)
 * - all_weekends: Nghỉ cả Thứ 7 và Chủ nhật (T7 + CN)
 * - sundays_and_half_saturdays: Nghỉ tất cả CN + 2 Thứ 7 trong tháng (cách tuần)
 * - custom: Trả về số ngày người dùng tự thiết lập
 */
export const calculateStandardDaysFromPolicy = (
  year: number,
  month: number,
  policy: FixedDaysOffPolicy = 'all_sundays',
  holidays: Holiday[] = []
): number => {
  const daysInMonth = new Date(year, month, 0).getDate();
  let sundaysCount = 0;
  let saturdaysCount = 0;
  const holidayDateSet = new Set(holidays.map(h => h.date));
  let holidayOffCount = 0;

  for (let day = 1; day <= daysInMonth; day++) {
    const d = new Date(year, month - 1, day);
    const dayOfWeek = d.getDay(); // 0: CN, 6: T7
    const dateStr = `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
    const isHoliday = holidayDateSet.has(dateStr);

    if (dayOfWeek === 0) {
      sundaysCount++;
    } else if (dayOfWeek === 6) {
      saturdaysCount++;
    }

    // Ngày Lễ hưởng lương rơi vào ngày làm việc trong tuần
    if (isHoliday) {
      if (policy === 'all_weekends' && dayOfWeek !== 0 && dayOfWeek !== 6) {
        holidayOffCount++;
      } else if ((policy === 'all_sundays' || policy === 'sundays_and_half_saturdays') && dayOfWeek !== 0) {
        holidayOffCount++;
      } else if (policy === 'half_sundays') {
        holidayOffCount++;
      }
    }
  }

  let offDays = 0;
  switch (policy) {
    case 'all_sundays':
      offDays = sundaysCount + holidayOffCount;
      break;
    case 'half_sundays':
      // 1/2 CN: Được nghỉ 2 ngày Chủ nhật trong tháng
      offDays = 2 + holidayOffCount;
      break;
    case 'all_weekends':
      offDays = sundaysCount + saturdaysCount + holidayOffCount;
      break;
    case 'sundays_and_half_saturdays':
      // Nghỉ tất cả CN + 2 ngày Thứ 7
      offDays = sundaysCount + 2 + holidayOffCount;
      break;
    case 'custom':
      return 24;
    default:
      offDays = sundaysCount + holidayOffCount;
  }

  return Math.max(1, daysInMonth - offDays);
};

/**
 * Lấy số ngày công chuẩn áp dụng cho một tháng cụ thể từ SystemSettings
 */
export const getStandardWorkDaysForMonth = (
  settings: SystemSettings,
  year?: number,
  month?: number
): number => {
  const y = year ?? settings.currentYear;
  const m = month ?? settings.currentMonth;
  const key = `${y}-${String(m).padStart(2, '0')}`;

  // 1. Kiểm tra cấu hình số ngày cụ thể đã được setup thủ công cho tháng
  if (settings.monthlyStandardConfigs && settings.monthlyStandardConfigs[key] !== undefined && settings.monthlyStandardConfigs[key] > 0) {
    return settings.monthlyStandardConfigs[key];
  }

  // 2. Kiểm tra chính sách nghỉ cố định được chọn riêng cho tháng đó
  const monthPolicy = settings.monthlyPolicyConfigs?.[key] || settings.fixedDaysOffPolicy || 'sundays_and_half_saturdays';
  
  if (monthPolicy !== 'custom') {
    return calculateStandardDaysFromPolicy(y, m, monthPolicy, settings.holidays);
  }

  return settings.standardWorkDays || 24;
};

/**
 * Biểu thuế TNCN lũy tiến từng phần 5 bậc theo quy định cải cách hiện hành
 */
export const DEFAULT_TAX_BRACKETS: TaxBracket[] = [
  { bracket: 1, name: 'Bậc 1', min: 0, max: 10000000, rate: 0.05, description: 'Đến 10 triệu đ (5%)' },
  { bracket: 2, name: 'Bậc 2', min: 10000000, max: 30000000, rate: 0.10, description: 'Trên 10 đến 30 triệu đ (10%)' },
  { bracket: 3, name: 'Bậc 3', min: 30000000, max: 60000000, rate: 0.20, description: 'Trên 30 đến 60 triệu đ (20%)' },
  { bracket: 4, name: 'Bậc 4', min: 60000000, max: 100000000, rate: 0.30, description: 'Trên 60 đến 100 triệu đ (30%)' },
  { bracket: 5, name: 'Bậc 5', min: 100000000, max: null, rate: 0.35, description: 'Trên 100 triệu đ (35%)' },
];

export const PROPOSED_5_TAX_BRACKETS: TaxBracket[] = DEFAULT_TAX_BRACKETS;

/**
 * Biểu thuế TNCN 7 bậc cũ (theo Thông tư 111/2013/TT-BTC) để người dùng có thể đối chiếu hoặc tùy chọn
 */
export const TRADITIONAL_7_TAX_BRACKETS: TaxBracket[] = [
  { bracket: 1, name: 'Bậc 1', min: 0, max: 5000000, rate: 0.05, description: 'Đến 5 triệu đ (5%)' },
  { bracket: 2, name: 'Bậc 2', min: 5000000, max: 10000000, rate: 0.10, description: 'Trên 5 đến 10 triệu đ (10%)' },
  { bracket: 3, name: 'Bậc 3', min: 10000000, max: 18000000, rate: 0.15, description: 'Trên 10 đến 18 triệu đ (15%)' },
  { bracket: 4, name: 'Bậc 4', min: 18000000, max: 32000000, rate: 0.20, description: 'Trên 18 đến 32 triệu đ (20%)' },
  { bracket: 5, name: 'Bậc 5', min: 32000000, max: 52000000, rate: 0.25, description: 'Trên 32 đến 52 triệu đ (25%)' },
  { bracket: 6, name: 'Bậc 6', min: 52000000, max: 80000000, rate: 0.30, description: 'Trên 52 đến 80 triệu đ (30%)' },
  { bracket: 7, name: 'Bậc 7', min: 80000000, max: null, rate: 0.35, description: 'Trên 80 triệu đ (35%)' },
];

export const TAX_BRACKETS = DEFAULT_TAX_BRACKETS;

/**
 * Thiết lập mặc định về các chế độ lương & thu nhập miễn thuế TNCN theo quy định hiện hành
 * - Biểu thuế 5 bậc, Giảm trừ bản thân 15.500.000 đ, Người phụ thuộc 6.200.000 đ
 * - Mức ăn ca chuyển từ 720.000/730.000 đ thành 1.200.000 đ/tháng
 * - Thu nhập tăng ca bị tính thuế TNCN: phần vượt 40 giờ/tháng và 200 giờ/năm
 */
export const DEFAULT_TAX_EXEMPTION_RULES: TaxExemptionRules = {
  otExemptMode: 'differential_only', // Chỉ miễn phần chênh lệch cao hơn đơn giá ngày thường cho số giờ trong trần
  otCustomExemptRate: 50,
  otMonthlyHoursCap: 40, // Trần làm thêm 40 giờ/tháng theo Bộ luật Lao động 2019
  otYearlyHoursCap: 200, // Trần làm thêm 200 giờ/năm theo Bộ luật Lao động 2019
  otCapExceededTaxable: true, // Thu nhập tăng ca bị tính thuế TNCN: phần vượt 40 giờ/tháng và 200 giờ/năm
  mealExemptMode: 'capped', // Có mức trần tiền mặt
  mealExemptMonthlyCap: 1200000, // Chuyển từ 720.000/730.000 thành 1.200.000 đ/tháng
  uniformExemptMode: 'capped', // Tối đa 5,000,000 đ/năm (~ 416,667 đ/tháng)
  uniformExemptMonthlyCap: 416667,
  phoneExemptMode: 'company_policy', // Miễn thuế theo quy chế khoán chi công ty
  phoneExemptMonthlyCap: 500000,
  travelExemptMode: 'company_policy', // Miễn thuế theo quy chế công tác phí
  travelExemptMonthlyCap: 1000000,
  legalNote: 'Căn cứ Luật Thuế TNCN (Biểu thuế 5 bậc, giảm trừ 15.5tr/6.2tr), TT 111/2013/TT-BTC, BLLĐ 2019 (Trần OT 40h/tháng, 200h/năm) và mức ăn ca tối đa 1.200.000 đ/tháng'
};

/**
 * Lấy tổng số giờ làm thêm lũy kế của nhân viên từ các tháng trước trong cùng năm
 */
export const getPriorYearOtHours = (
  employeeId: string,
  year: number,
  month: number,
  allTimekeepings?: TimekeepingRecord[]
): number => {
  if (!allTimekeepings || allTimekeepings.length === 0) return 0;
  let totalPriorHours = 0;

  allTimekeepings.forEach(tk => {
    if (tk.employeeId !== employeeId) return;

    let tkYear = tk.year;
    let tkMonth: number | undefined;
    if (tk.month) {
      const parts = String(tk.month).split('-');
      if (parts.length >= 2) {
        tkYear = parseInt(parts[0], 10);
        tkMonth = parseInt(parts[1], 10);
      }
    }

    if (tkYear === year && tkMonth !== undefined && tkMonth < month) {
      const hNormal = tk.totalOtNormalHours || 0;
      const hWeekend = tk.totalOtWeekendHours || 0;
      const hHoliday = tk.totalOtHolidayHours || 0;
      totalPriorHours += (hNormal + hWeekend + hHoliday);
    }
  });

  return totalPriorHours;
};

/**
 * Tính lại tổng hợp ngày công và OT cho một bản ghi chấm công
 */
export const recalculateTimekeepingSummary = (tk: TimekeepingRecord): TimekeepingRecord => {
  let actualWorkDays = 0;
  let paidLeaveDays = 0;
  let holidayDays = 0;
  let unpaidLeaveDays = 0;
  let insuranceLeaveDays = 0;
  let totalOtNormalHours = 0;
  let totalOtWeekendHours = 0;
  let totalOtHolidayHours = 0;
  let totalMeals = 0;
  let totalMealsLunch = 0;
  let totalMealsAfternoon = 0;
  let totalMealsDinner = 0;
  let totalActualWorkHours = 0;

  Object.values(tk.days || {}).forEach(day => {
    const sym = day.symbol;
    if (sym === 'X') {
      actualWorkDays += 1;
    } else if (sym === 'X/2') {
      actualWorkDays += 0.5;
    } else if (sym === 'P') {
      paidLeaveDays += 1;
    } else if (sym === 'L') {
      holidayDays += 1;
    } else if (sym === 'CT') {
      actualWorkDays += 1;
    } else if (sym === 'O' || sym === 'TS') {
      insuranceLeaveDays += 1;
    } else if (sym === 'Ro' || sym === 'K') {
      unpaidLeaveDays += 1;
    }

    const regHours = day.hours !== undefined ? day.hours : (sym === 'X' ? 8 : sym === 'X/2' ? 4 : (sym === 'CT' ? 8 : 0));
    totalActualWorkHours += regHours;

    totalOtNormalHours += day.otNormalHours || 0;
    totalOtWeekendHours += day.otWeekendHours || 0;
    totalOtHolidayHours += day.otHolidayHours || 0;

    // Tính số bữa ăn trong ngày theo Trưa / Chiều / Tối
    let dayMeals = 0;
    if (day.mealLunch !== undefined || day.mealAfternoon !== undefined || day.mealDinner !== undefined) {
      if (day.mealLunch) {
        dayMeals += 1;
        totalMealsLunch += 1;
      }
      if (day.mealAfternoon) {
        dayMeals += 1;
        totalMealsAfternoon += 1;
      }
      if (day.mealDinner) {
        dayMeals += 1;
        totalMealsDinner += 1;
      }
    } else if (day.mealEaten || day.hadMeal) {
      dayMeals += 1;
      totalMealsLunch += 1;
    }
    totalMeals += dayMeals;
  });

  return {
    ...tk,
    actualWorkDays,
    paidLeaveDays,
    holidayDays,
    unpaidLeaveDays,
    insuranceLeaveDays,
    totalPaidDays: actualWorkDays + paidLeaveDays + holidayDays,
    totalOtNormalHours,
    totalOtWeekendHours,
    totalOtHolidayHours,
    totalMeals,
    totalMealsLunch,
    totalMealsAfternoon,
    totalMealsDinner,
    totalActualWorkHours
  };
};

export interface BracketTaxResult {
  bracket: number;
  name: string;
  min: number;
  max: number | null;
  rate: number;
  taxableInBracket: number;
  taxAmount: number;
}

/**
 * Tính chi tiết số thuế rơi vào từng bậc của biểu lũy tiến từng phần
 */
export const calculateTaxBreakdown = (
  assessableIncome: number,
  brackets?: TaxBracket[]
): { totalTax: number; brackets: BracketTaxResult[]; highestBracket: number } => {
  if (assessableIncome <= 0) {
    return { totalTax: 0, brackets: [], highestBracket: 0 };
  }

  const activeBrackets = brackets !== undefined ? brackets : DEFAULT_TAX_BRACKETS;
  if (activeBrackets.length === 0) {
    return { totalTax: 0, brackets: [], highestBracket: 0 };
  }
  const sorted = [...activeBrackets].sort((a, b) => a.min - b.min);
  let totalTax = 0;
  let highestBracket = 0;
  const breakdown: BracketTaxResult[] = [];

  for (const b of sorted) {
    const rateDecimal = b.rate > 1 ? b.rate / 100 : b.rate;
    const upper = (b.max === null || b.max === undefined || b.max === Infinity || b.max <= 0) ? Infinity : b.max;
    let taxableInBracket = 0;
    let taxAmount = 0;

    if (assessableIncome > b.min) {
      taxableInBracket = Math.min(assessableIncome, upper) - b.min;
      if (taxableInBracket > 0) {
        taxAmount = Math.round(taxableInBracket * rateDecimal);
        totalTax += taxAmount;
        highestBracket = Math.max(highestBracket, b.bracket);
      }
    }

    breakdown.push({
      bracket: b.bracket,
      name: b.name,
      min: b.min,
      max: b.max,
      rate: rateDecimal,
      taxableInBracket,
      taxAmount
    });
  }

  return { totalTax: Math.round(totalTax), brackets: breakdown, highestBracket };
};

/**
 * Tính thuế TNCN theo biểu thuế lũy tiến từng phần (tự động theo cấu hình hệ thống hoặc mặc định 7 bậc)
 */
export const calculatePersonalIncomeTax = (
  assessableIncome: number,
  brackets?: TaxBracket[]
): number => {
  if (assessableIncome <= 0) return 0;
  return calculateTaxBreakdown(assessableIncome, brackets).totalTax;
};

/**
 * Kiểm tra xem một tháng cụ thể đã được chấm công / được cập nhật bảng chấm công hay chưa.
 * Những tháng đã được chấm công, được cập nhật bảng chấm công là những tháng có dấu chấm xanh
 * để phân biệt những tháng chưa chấm.
 * Những tháng chưa chấm sẽ để trống phần hiển thị và không tự động tính lương/thuế ảo.
 */
export const isMonthTimekept = (
  timekeepings: TimekeepingRecord[] = [],
  month: number,
  year: number
): boolean => {
  const monthKey = `${year}-${String(month).padStart(2, '0')}`;
  return timekeepings.some(t => {
    const tMonthStr = String(t.month || '');
    const matchesMonth = tMonthStr === monthKey ||
      (tMonthStr.includes('-') && tMonthStr === monthKey) ||
      (Number(t.month) === month && (!t.year || t.year === year)) ||
      (!t.month && month === 9 && year === 2026);
    
    if (!matchesMonth) return false;

    // Phải có dữ liệu công, ngày làm, lễ, phép, suất ăn hoặc OT thực tế
    const hasDays = t.days && Object.values(t.days).some(d => !!d.symbol || (d.hours && d.hours > 0) || d.hadMeal);
    return (t.actualWorkDays > 0) || ((t.totalMeals || 0) > 0) || (t.totalPaidDays > 0) || (t.holidayDays > 0) || (t.paidLeaveDays > 0) || !!hasDays;
  });
};

/**
 * Cấu trúc thông tin hiệu lực tại một tháng cụ thể của người lao động
 */
export interface EffectiveWorkRecord {
  departmentId: string;
  positionId: string;
  workStatus: WorkStatus;
  salaryBasis: SalaryCalculationBasis;
  baseSalary: number;
  hourlyRate?: number;
  salaryPercent?: number;
  transferLocation?: string;
  note?: string;
  matchedWorkHistory?: boolean;
}

/**
 * Tra cứu thông tin chức vụ, phòng ban, trạng thái làm việc, hình thức tính lương và mức lương cơ bản
 * có hiệu lực tại một tháng cụ thể dựa theo Quá trình làm việc / Lịch sử công tác.
 * Đối với Thử việc, Điều chuyển, Nghỉ thai sản: khi hết thời gian tự động cập nhật về Chính thức.
 */
export const getEffectiveWorkRecordForMonth = (
  employee: Employee,
  year: number,
  month: number
): EffectiveWorkRecord => {
  const targetMonthStr = `${year}-${String(month).padStart(2, '0')}`;

  // 1. Kiểm tra nếu nhân viên có danh sách workHistory hợp lệ được lưu trữ
  const datedHistory = (employee.workHistory || []).filter(
    h => Boolean(normalizeToMonthKey(h.fromMonth) || (h.toMonth && normalizeToMonthKey(h.toMonth)))
  );

  if (datedHistory.length > 0) {
    const sorted = [...datedHistory].sort((a, b) =>
      normalizeToMonthKey(b.fromMonth).localeCompare(normalizeToMonthKey(a.fromMonth))
    );
    const matched = sorted.find(h => {
      const fromM = normalizeToMonthKey(h.fromMonth);
      const toM = h.toMonth ? normalizeToMonthKey(h.toMonth) : '';
      const afterFrom = !fromM || targetMonthStr >= fromM;
      const beforeTo = !toM || targetMonthStr <= toM;
      return afterFrom && beforeTo;
    });

    if (matched) {
      return {
        departmentId: matched.departmentId || employee.departmentId,
        positionId: matched.positionId || employee.positionId,
        workStatus: matched.workStatus || employee.workStatus,
        salaryBasis: matched.salaryBasis || employee.salaryBasis,
        baseSalary: matched.baseSalary !== undefined ? matched.baseSalary : employee.baseSalary,
        hourlyRate: matched.hourlyRate ?? employee.hourlyRate,
        salaryPercent: matched.salaryPercent ?? employee.salaryPercent,
        transferLocation: matched.transferLocation || employee.transferLocation,
        note: matched.note,
        matchedWorkHistory: true
      };
    }

    // Có khai báo Quá trình làm việc nhưng tháng này nằm ngoài tất cả các giai đoạn (vd: khoảng gián đoạn giữa 2 giai đoạn, trước khi vào làm, hoặc sau khi đã kết thúc quá trình)
    return {
      departmentId: employee.departmentId,
      positionId: employee.positionId,
      workStatus: 'resigned',
      salaryBasis: employee.salaryBasis,
      baseSalary: 0,
      hourlyRate: 0,
      salaryPercent: 0,
      transferLocation: employee.transferLocation,
      note: 'Không thuộc giai đoạn nào trong Quá trình làm việc',
      matchedWorkHistory: false
    };
  }

  // 2. Tự động xác định trạng thái dựa trên các mốc thời gian Thử việc, Thai sản, Điều chuyển, Nghỉ việc
  let currentStatus: WorkStatus = employee.workStatus;
  let currentBaseSalary = employee.baseSalary;
  let currentPercent = employee.salaryPercent ?? 100;
  let currentLocation = employee.transferLocation;

  // Thử việc:
  if (employee.probationStartDate) {
    const probStart = normalizeToMonthKey(employee.probationStartDate);
    const probEnd = employee.probationEndDate ? normalizeToMonthKey(employee.probationEndDate) : probStart;
    if (probStart && targetMonthStr >= probStart && targetMonthStr <= probEnd) {
      currentStatus = 'probation';
      if (employee.salaryPercent) {
        currentPercent = employee.salaryPercent;
      }
    } else if (probEnd && targetMonthStr > probEnd && employee.workStatus === 'probation') {
      // Hết thời gian thử việc -> Tự động chuyển thành Chính thức (active)
      currentStatus = 'active';
      currentPercent = 100;
    }
  }

  // Nghỉ thai sản:
  if (employee.maternityStartDate) {
    const matStart = normalizeToMonthKey(employee.maternityStartDate);
    const matEnd = employee.maternityEndDate ? normalizeToMonthKey(employee.maternityEndDate) : '9999-12';
    if (matStart && targetMonthStr >= matStart && targetMonthStr <= matEnd) {
      currentStatus = 'maternity';
    } else if (matEnd && targetMonthStr > matEnd && employee.workStatus === 'maternity') {
      // Hết thời gian thai sản -> Tự động tiếp tục Chính thức (active)
      currentStatus = 'active';
    }
  }

  // Điều chuyển công tác:
  if (employee.transferStartDate) {
    const transStart = normalizeToMonthKey(employee.transferStartDate);
    const transEnd = employee.transferEndDate ? normalizeToMonthKey(employee.transferEndDate) : '9999-12';
    if (transStart && targetMonthStr >= transStart && targetMonthStr <= transEnd) {
      currentStatus = 'transferred';
      currentLocation = employee.transferLocation;
    } else if (transEnd && targetMonthStr > transEnd && employee.workStatus === 'transferred') {
      // Hết thời gian điều chuyển -> Tự động trở lại Chính thức (active)
      currentStatus = 'active';
    }
  }

  // Nghỉ việc:
  if (employee.resignationDate) {
    const resMonth = normalizeToMonthKey(employee.resignationDate);
    if (resMonth && targetMonthStr > resMonth) {
      currentStatus = 'resigned';
    }
  }

  return {
    departmentId: employee.departmentId,
    positionId: employee.positionId,
    workStatus: currentStatus,
    salaryBasis: employee.salaryBasis,
    baseSalary: currentBaseSalary,
    hourlyRate: employee.hourlyRate,
    salaryPercent: currentPercent,
    transferLocation: currentLocation
  };
};

/**
 * Tính chi tiết bảng thanh toán lương cho một nhân viên trong tháng
 */
export const calculateEmployeePayroll = (
  employee: Employee,
  arg2: any,
  arg3?: any,
  arg4?: any,
  arg5?: any,
  arg6?: any,
  arg7?: any,
  arg8?: any,
  arg9?: any,
  arg10?: any
): PayrollRecord => {
  // Support both (employee, settings, timekeeping, ...) and (employee, timekeeping, insurance, meal, allowances, dependents, settings, advanceAmount, otherDeductionAmount, allTimekeepings)
  let settings: SystemSettings;
  let timekeeping: TimekeepingRecord | undefined;
  let dependents: Dependent[] = [];
  let insurance: InsuranceRecord | undefined;
  let mealReg: MealRegistration | undefined;
  let allowances: SpecialAllowance[] = [];
  let advanceAmount = 0;
  let otherDeductionAmount = 0;
  let allTimekeepings: TimekeepingRecord[] | undefined;

  if (arg2 && arg2.companyName) {
    // Call style: (employee, settings, timekeeping, dependents, insurance, mealReg, allowances, advanceAmount, otherDeductionAmount, allTimekeepings)
    settings = arg2;
    timekeeping = arg3;
    dependents = arg4 || [];
    insurance = arg5;
    mealReg = arg6;
    allowances = arg7 || [];
    advanceAmount = arg8 || 0;
    otherDeductionAmount = arg9 || 0;
    allTimekeepings = arg10;
  } else {
    // Call style: (employee, timekeeping, insurance, mealReg, allowances, dependents, settings, advanceAmount, otherDeductionAmount, allTimekeepings)
    timekeeping = arg2;
    insurance = arg3;
    mealReg = arg4;
    allowances = arg5 || [];
    dependents = arg6 || [];
    settings = arg7;
    advanceAmount = arg8 || 0;
    otherDeductionAmount = arg9 || 0;
    allTimekeepings = arg10;
  }

  const parsedMonth = typeof timekeeping?.month === 'number' 
    ? timekeeping.month 
    : (timekeeping?.month ? parseInt(String(timekeeping.month).split('-')[1] || '9', 10) : settings?.currentMonth || 9);
  const parsedYear = timekeeping?.year || (timekeeping?.month ? parseInt(String(timekeeping.month).split('-')[0] || '2026', 10) : settings?.currentYear || 2026);

  const standardDays = getStandardWorkDaysForMonth(settings, parsedYear, parsedMonth);
  const standardHours = settings?.standardWorkHoursPerDay || 8;

  // Tra cứu thông tin chức vụ, phòng ban, trạng thái, hình thức lương và mức lương theo Quá trình làm việc tại tháng tính lương
  const effectiveWork = getEffectiveWorkRecordForMonth(employee, parsedYear, parsedMonth);
  const effSalaryBasis = effectiveWork.salaryBasis || employee.salaryBasis;
  const effBaseSalary = effectiveWork.baseSalary !== undefined ? effectiveWork.baseSalary : employee.baseSalary;
  const effHourlyRate = effectiveWork.hourlyRate ?? employee.hourlyRate;
  const effSalaryPercent = effectiveWork.salaryPercent ?? employee.salaryPercent ?? 100;

  // Kiểm tra tháng có được chấm công / cập nhật bảng chấm công hay không
  const hasTkData = !!timekeeping && (
    (timekeeping.actualWorkDays !== undefined && timekeeping.actualWorkDays > 0) ||
    (timekeeping.totalPaidDays !== undefined && timekeeping.totalPaidDays > 0) ||
    (timekeeping.holidayDays !== undefined && timekeeping.holidayDays > 0) ||
    (timekeeping.paidLeaveDays !== undefined && timekeeping.paidLeaveDays > 0) ||
    (timekeeping.days !== undefined && Object.values(timekeeping.days).some(d => !!d.symbol || (d.hours && d.hours > 0)))
  );

  const monthIsRecorded = hasTkData || (allTimekeepings && allTimekeepings.length > 0 && isMonthTimekept(allTimekeepings, parsedMonth, parsedYear));

  // 1. Tính mức lương theo ngày và giờ theo Quá trình làm việc có hiệu lực tại tháng
  const dailyRate = effSalaryBasis === 'daily'
    ? effBaseSalary
    : (standardDays > 0 ? (effBaseSalary / standardDays) : 0);
  const standardHourlyRate = dailyRate / (standardHours || 8);
  const appliedHourlyRate = (effSalaryBasis === 'hourly' && effHourlyRate && effHourlyRate > 0)
    ? effHourlyRate
    : (effSalaryBasis === 'hourly' ? (effBaseSalary > 0 ? effBaseSalary : standardHourlyRate) : standardHourlyRate);

  // Trích xuất khoản tạm ứng lương trong tháng từ danh sách phụ cấp/khấu trừ (nếu có)
  allowances.forEach(alw => {
    const nameLower = (alw.name || '').toLowerCase();
    if ((alw.id && alw.id.startsWith('adv-')) || nameLower.includes('tạm ứng')) {
      advanceAmount += Number(alw.amount) || 0;
    }
  });

  // Nếu tháng chưa được chấm công, chưa được cập nhật bảng chấm công:
  // Không tự động tính toán lương, phụ cấp, bảo hiểm và thuế TNCN (trả về 0)
  if (!monthIsRecorded) {
    const monthKey = `${parsedYear}-${String(parsedMonth).padStart(2, '0')}`;
    return {
      id: `pr-${employee.id}-${monthKey}`,
      employeeId: employee.id,
      month: monthKey,
      standardDays,
      actualPaidDays: 0,
      actualWorkDays: 0,
      actualWorkHours: 0,
      hourlyRateApplied: appliedHourlyRate,
      salaryBasis: effSalaryBasis,
      baseSalary: effBaseSalary,
      effectiveDepartmentId: effectiveWork.departmentId || employee.departmentId,
      effectivePositionId: effectiveWork.positionId || employee.positionId,
      effectiveWorkStatus: effectiveWork.workStatus || employee.workStatus,
      mainSalary: 0,
      otPayTaxable: 0,
      otPayTaxExempt: 0,
      otHoursTotal: 0,
      otHoursEligible: 0,
      otHoursExcess: 0,
      priorYearOtHours: 0,
      taxableAllowances: 0,
      taxExemptAllowances: 0,
      mealAllowance: 0,
      mealTaxExempt: 0,
      mealTaxable: 0,
      grossIncome: 0,
      insuranceSalary: 0,
      socialInsuranceEmp: 0,
      healthInsuranceEmp: 0,
      unempInsuranceEmp: 0,
      totalInsuranceEmp: 0,
      socialInsuranceEmployer: 0,
      healthInsuranceEmployer: 0,
      unempInsuranceEmployer: 0,
      tradeUnionEmployer: 0,
      totalInsuranceEmployer: 0,
      personalDeduction: 0,
      dependentCount: dependents.filter(dep => getEffectiveDependentDeductionForMonth(dep, parsedMonth, parsedYear, settings).isEligible).length,
      dependentDeduction: 0,
      otherTaxDeduction: 0,
      otherTaxDeductionNote: '',
      totalDeductionsForTax: 0,
      taxableIncome: 0,
      assessableIncome: 0,
      personalIncomeTax: 0,
      taxCalculationMethod: (employee as any).taxCalculationMethod || 'progressive',
      taxWithholdingRateApplied: (employee as any).customTaxRate,
      advancePayment: advanceAmount,
      mealDeduction: 0,
      tradeUnionEmp: 0,
      otherDeductions: otherDeductionAmount,
      netSalary: 0,
      paymentStatus: settings.monthlyPayrollStatuses?.[`${monthKey}_${employee.id}`] || 'draft'
    };
  }

  const actualPaidDays = timekeeping?.totalPaidDays ?? (timekeeping ? (timekeeping.actualWorkDays + timekeeping.paidLeaveDays + timekeeping.holidayDays) : standardDays);

  // Tính tổng số giờ làm việc thực tế (giờ làm việc chính)
  let actualWorkHours = timekeeping?.totalActualWorkHours;
  if (actualWorkHours === undefined) {
    if (timekeeping?.days) {
      actualWorkHours = 0;
      Object.values(timekeeping.days).forEach(day => {
        const sym = day.symbol;
        const h = day.hours !== undefined ? day.hours : (sym === 'X' ? standardHours : (sym === 'X/2' ? standardHours / 2 : (sym === 'CT' ? standardHours : 0)));
        actualWorkHours! += h;
      });
    } else {
      actualWorkHours = actualPaidDays * standardHours;
    }
  }

  // 2. Tính lương chính theo công thức chuẩn và Quá trình làm việc:
  let mainSalary = 0;
  if (effSalaryBasis === 'hourly') {
    mainSalary = Math.round(appliedHourlyRate * actualWorkHours);
  } else if (effSalaryBasis === 'daily') {
    mainSalary = Math.round(effBaseSalary * actualPaidDays);
  } else if (effSalaryBasis === 'monthly') {
    // Nếu trong giai đoạn thử việc và hưởng % lương (ví dụ 85%)
    const pct = (effectiveWork.workStatus === 'probation' && effSalaryPercent && effSalaryPercent < 100)
      ? (effSalaryPercent / 100)
      : 1;
    mainSalary = Math.round(((effBaseSalary * pct) / (standardDays || 1)) * actualPaidDays);
  } else if (effSalaryBasis === 'percent') {
    const percent = (effSalaryPercent ?? 100) / 100;
    mainSalary = Math.round(((effBaseSalary * percent) / (standardDays || 1)) * actualPaidDays);
  } else {
    mainSalary = Math.round((effBaseSalary / (standardDays || 1)) * actualPaidDays);
  }
  
  // 3. Tiền làm thêm giờ (OT) & Quy định miễn thuế:
  // "Thu nhập tăng ca bị tính thuế TNCN: phần vượt 40 giờ/tháng và 200 giờ/năm"
  const otNormalHours = timekeeping?.totalOtNormalHours || 0;
  const otWeekendHours = timekeeping?.totalOtWeekendHours || 0;
  const otHolidayHours = timekeeping?.totalOtHolidayHours || 0;
  const otHoursTotal = otNormalHours + otWeekendHours + otHolidayHours;

  const effOtRates = getOvertimeRatesForMonth(settings, parsedYear, parsedMonth);
  const effFamilyDed = getFamilyDeductionsForMonth(settings, parsedYear, parsedMonth);
  const effTaxBrackets = getTaxBracketsForMonth(settings, parsedYear, parsedMonth).brackets;
  const effWithholding = getTaxWithholdingForMonth(settings, parsedYear, parsedMonth);
  const otRules: TaxExemptionRules = getTaxExemptionRulesForMonth(settings, parsedYear, parsedMonth).rules;

  const otBaseHourlyRate = appliedHourlyRate;
  const otWeekdayRate = effOtRates.otWeekdayRate;
  const otWeekendRate = effOtRates.otWeekendRate;
  const otHolidayRate = effOtRates.otHolidayRate;

  const otPayWeekdayTotal = otNormalHours * otBaseHourlyRate * otWeekdayRate;
  const otPayWeekendTotal = otWeekendHours * otBaseHourlyRate * otWeekendRate;
  const otPayHolidayTotal = otHolidayHours * otBaseHourlyRate * otHolidayRate;
  const totalOtPay = Math.round(otPayWeekdayTotal + otPayWeekendTotal + otPayHolidayTotal);

  // Khống chế trần làm thêm giờ: 40 giờ/tháng & 200 giờ/năm
  const monthlyHoursCap = otRules.otMonthlyHoursCap ?? 40;
  const yearlyHoursCap = otRules.otYearlyHoursCap ?? 200;
  const priorYearOtHours = getPriorYearOtHours(employee.id, parsedYear, parsedMonth, allTimekeepings);
  const remainingYearlyQuota = Math.max(0, yearlyHoursCap - priorYearOtHours);

  // Số giờ làm thêm trong hạn mức (eligible) được xét ưu đãi thuế
  const enforceCaps = otRules.otCapExceededTaxable !== false;
  const otHoursEligible = enforceCaps
    ? Math.max(0, Math.min(otHoursTotal, monthlyHoursCap, remainingYearlyQuota))
    : otHoursTotal;
  const otHoursExcess = Math.max(0, otHoursTotal - otHoursEligible);

  let otPayTaxable = 0;
  let otPayTaxExempt = 0;

  if (otHoursTotal === 0) {
    otPayTaxable = 0;
    otPayTaxExempt = 0;
  } else if (otRules.otExemptMode === 'fully_taxable') {
    otPayTaxable = totalOtPay;
    otPayTaxExempt = 0;
  } else {
    // Tỷ lệ giờ trong hạn mức được miễn thuế
    const eligibleRatio = otHoursTotal > 0 ? (otHoursEligible / otHoursTotal) : 1;
    const eligibleNormal = otNormalHours * eligibleRatio;
    const eligibleWeekend = otWeekendHours * eligibleRatio;
    const eligibleHoliday = otHolidayHours * eligibleRatio;

    if (otRules.otExemptMode === 'differential_only') {
      // Chỉ miễn phần chênh lệch cao hơn đơn giá ngày thường cho SỐ GIỜ TRONG HẠN MỨC (<=40h/tháng và <=200h/năm).
      // Phần làm thêm vượt trần (otHoursExcess) bị tính thuế TNCN 100% (cả lương giờ gốc và tiền vượt mức).
      const exemptDifferential = 
        eligibleNormal * otBaseHourlyRate * (otWeekdayRate - 1.0) +
        eligibleWeekend * otBaseHourlyRate * (otWeekendRate - 1.0) +
        eligibleHoliday * otBaseHourlyRate * (otHolidayRate - 1.0);

      otPayTaxExempt = Math.round(exemptDifferential);
      otPayTaxable = Math.max(0, totalOtPay - otPayTaxExempt);
    } else if (otRules.otExemptMode === 'fully_exempt') {
      // Miễn thuế 100% cho số giờ trong hạn mức, phần vượt trần bị tính thuế toàn bộ
      const eligiblePay = 
        eligibleNormal * otBaseHourlyRate * otWeekdayRate +
        eligibleWeekend * otBaseHourlyRate * otWeekendRate +
        eligibleHoliday * otBaseHourlyRate * otHolidayRate;

      otPayTaxExempt = Math.round(eligiblePay);
      otPayTaxable = Math.max(0, totalOtPay - otPayTaxExempt);
    } else if (otRules.otExemptMode === 'custom_rate') {
      const customRate = (otRules.otCustomExemptRate ?? 50) / 100;
      const eligiblePay = 
        eligibleNormal * otBaseHourlyRate * otWeekdayRate +
        eligibleWeekend * otBaseHourlyRate * otWeekendRate +
        eligibleHoliday * otBaseHourlyRate * otHolidayRate;

      otPayTaxExempt = Math.round(eligiblePay * customRate);
      otPayTaxable = Math.max(0, totalOtPay - otPayTaxExempt);
    } else {
      const exemptDifferential = 
        eligibleNormal * otBaseHourlyRate * (otWeekdayRate - 1.0) +
        eligibleWeekend * otBaseHourlyRate * (otWeekendRate - 1.0) +
        eligibleHoliday * otBaseHourlyRate * (otHolidayRate - 1.0);

      otPayTaxExempt = Math.round(exemptDifferential);
      otPayTaxable = Math.max(0, totalOtPay - otPayTaxExempt);
    }
  }

  // 4. Phụ cấp đặc thù & Tách biệt Chịu thuế / Miễn thuế theo quy định
  let taxableAllowances = 0;
  let taxExemptAllowances = 0;
  
  allowances.forEach(alw => {
    const nameLower = (alw.name || '').toLowerCase();
    if ((alw.id && alw.id.startsWith('adv-')) || nameLower.includes('tạm ứng')) {
      // Khoản tạm ứng đã được tính vào advanceAmount để khấu trừ vào thực lĩnh, không cộng vào thu nhập Gross
      return;
    }
    const isUniform = alw.allowanceType === 'uniform' || nameLower.includes('trang phục');
    const isPhone = alw.allowanceType === 'phone' || nameLower.includes('điện thoại') || nameLower.includes('liên lạc');
    const isTravel = alw.allowanceType === 'travel_gas' || nameLower.includes('xăng') || nameLower.includes('đi lại') || nameLower.includes('công tác');

    const isMealAllowance = (alw as any).allowanceType === 'meal' ||
                            nameLower.includes('ăn ca') || 
                            nameLower.includes('tiền ăn') || 
                            nameLower.includes('ăn trưa') || 
                            nameLower.includes('phụ cấp ăn') || 
                            nameLower.includes('tiền cơm') ||
                            nameLower.includes('bữa ăn') ||
                            nameLower.includes('cơm trưa') ||
                            nameLower.includes('ăn giữa ca') ||
                            nameLower.includes('hỗ trợ ăn') ||
                            nameLower.includes('suất ăn');

    if (isMealAllowance) {
      // Phụ cấp ăn ca đã có cơ chế quản lý riêng tại Mục 5 (Đăng ký ăn ca & Mức trần miễn thuế TNCN)
      // Tuyệt đối không tính trùng vào taxExemptAllowances hay taxableAllowances của phụ cấp khác
      return;
    }

    if (isUniform) {
      if (otRules.uniformExemptMode === 'fully_exempt') {
        taxExemptAllowances += alw.amount;
      } else if (otRules.uniformExemptMode === 'fully_taxable') {
        taxableAllowances += alw.amount;
      } else {
        const cap = otRules.uniformExemptMonthlyCap ?? 416667;
        const exemptPart = Math.min(alw.amount, cap);
        const taxablePart = Math.max(0, alw.amount - cap);
        taxExemptAllowances += exemptPart;
        taxableAllowances += taxablePart;
      }
    } else if (isPhone) {
      if (otRules.phoneExemptMode === 'fully_taxable') {
        taxableAllowances += alw.amount;
      } else if (otRules.phoneExemptMode === 'capped') {
        const cap = otRules.phoneExemptMonthlyCap ?? 500000;
        const exemptPart = Math.min(alw.amount, cap);
        const taxablePart = Math.max(0, alw.amount - cap);
        taxExemptAllowances += exemptPart;
        taxableAllowances += taxablePart;
      } else {
        if (alw.isTaxable) {
          taxableAllowances += alw.amount;
        } else {
          taxExemptAllowances += alw.amount;
        }
      }
    } else if (isTravel) {
      if (otRules.travelExemptMode === 'fully_taxable') {
        taxableAllowances += alw.amount;
      } else if (otRules.travelExemptMode === 'capped') {
        const cap = otRules.travelExemptMonthlyCap ?? 1000000;
        const exemptPart = Math.min(alw.amount, cap);
        const taxablePart = Math.max(0, alw.amount - cap);
        taxExemptAllowances += exemptPart;
        taxableAllowances += taxablePart;
      } else {
        if (alw.isTaxable) {
          taxableAllowances += alw.amount;
        } else {
          taxExemptAllowances += alw.amount;
        }
      }
    } else {
      if (alw.isTaxable) {
        taxableAllowances += alw.amount;
      } else {
        taxExemptAllowances += alw.amount;
      }
    }
  });
  
  // 5. Tiền ăn ca / ăn trưa: Mức trần theo cài đặt hệ thống & quy định thuế TNCN
  let mealAllowance = 0;
  let mealTaxExempt = 0;
  let mealTaxable = 0;
  let mealDeduction = 0;
  const mealPlan = mealReg?.planType || (mealReg?.mealType === 'cash' ? 'cash' : mealReg?.mealType === 'registered' ? 'registered' : 'none');
  
  // Tìm xem trong bảng phụ cấp đặc thù có khoản nào là tiền ăn ca không
  const mealAllowanceFromSpecial = allowances.find(alw => {
    const n = (alw.name || '').toLowerCase();
    return (alw as any).allowanceType === 'meal' ||
           n.includes('ăn ca') || n.includes('tiền ăn') || n.includes('ăn trưa') || n.includes('phụ cấp ăn') || n.includes('tiền cơm') || n.includes('bữa ăn') || n.includes('cơm trưa') || n.includes('ăn giữa ca') || n.includes('hỗ trợ ăn') || n.includes('suất ăn');
  });

  if (mealPlan === 'cash' || (!mealReg && mealAllowanceFromSpecial)) {
    let flatAmount = 0;
    if (mealReg?.cashMethod === 'by_attendance') {
      const mealRate = mealReg?.ratePerMeal ?? mealReg?.customRatePerMeal ?? settings?.standardMealPerDay ?? 35000;
      const actualMeals = timekeeping?.totalMeals || 0;
      flatAmount = actualMeals * mealRate;
    } else {
      flatAmount = mealReg?.monthlyFlatAmount ?? mealReg?.monthlyAllowance ?? mealAllowanceFromSpecial?.amount ?? (effFamilyDed.monthlyMealFlatRate || 1200000);
    }
    mealAllowance = flatAmount;
    
    if (otRules.mealExemptMode === 'fully_exempt') {
      mealTaxExempt = mealAllowance;
      mealTaxable = 0;
    } else if (otRules.mealExemptMode === 'fully_taxable') {
      mealTaxExempt = 0;
      mealTaxable = mealAllowance;
    } else {
      // Capped: Mức tối đa miễn thuế theo quy định trong cài đặt hệ thống (ưu tiên giai đoạn đang áp dụng)
      const maxExempt = otRules.mealExemptMonthlyCap ?? effFamilyDed.monthlyMealFlatRate ?? 1200000;
      mealTaxExempt = Math.min(mealAllowance, maxExempt);
      mealTaxable = Math.max(0, mealAllowance - maxExempt);
    }
  } else if (mealPlan === 'registered' || mealPlan === 'canteen') {
    // Ăn tại bếp: doanh nghiệp tổ chức bữa ăn trực tiếp được miễn thuế toàn bộ bữa ăn
    const mealPrice = mealReg?.customRatePerMeal ?? mealReg?.ratePerMeal ?? settings.standardMealPerDay;
    const mealsCount = timekeeping?.totalMeals || 0;
    const mealCost = mealsCount * mealPrice;
    // Bữa ăn do doanh nghiệp trực tiếp tổ chức/nấu ăn không cộng vào Gross tiền mặt của NLĐ
  }
  
  // 6. Tổng thu nhập (Gross Income)
  // Tổng Gross = Lương chính + Tổng OT + Phụ cấp chịu thuế + Phụ cấp miễn thuế + Tiền ăn ca chi tiền mặt
  const grossIncome = mainSalary + totalOtPay + taxableAllowances + taxExemptAllowances + mealAllowance;
  
  // 7. Bảo hiểm xã hội
  let insuranceSalary = 0;
  let socialInsuranceEmp = 0;
  let healthInsuranceEmp = 0;
  let unempInsuranceEmp = 0;
  let totalInsuranceEmp = 0;
  
  let socialInsuranceEmployer = 0;
  let healthInsuranceEmployer = 0;
  let unempInsuranceEmployer = 0;
  let tradeUnionEmployer = 0;
  let totalInsuranceEmployer = 0;
  
  if (insurance && insurance.isParticipating) {
    const { salary: effSalary, isParticipating: participatesThisMonth } = getEffectiveInsuranceSalaryForMonth(
      insurance,
      employee,
      parsedMonth,
      parsedYear
    );

    if (participatesThisMonth) {
      insuranceSalary = effSalary;

      // Lấy tỷ lệ đóng BHXH có hiệu lực theo giai đoạn thiết lập cho tháng/năm này
      const monthRates = getInsuranceRatesForMonth(settings, parsedYear, parsedMonth);
      
      const socRateEmp = (insurance.customSocialRate !== undefined ? insurance.customSocialRate : monthRates.socialInsRateEmployee) / 100;
      const heaRateEmp = (insurance.customHealthRate !== undefined ? insurance.customHealthRate : monthRates.healthInsRateEmployee) / 100;
      const uneRateEmp = (insurance.customUnempRate !== undefined ? insurance.customUnempRate : monthRates.unemploymentInsRateEmployee) / 100;
      
      socialInsuranceEmp = Math.round(insuranceSalary * socRateEmp);
      healthInsuranceEmp = Math.round(insuranceSalary * heaRateEmp);
      unempInsuranceEmp = Math.round(insuranceSalary * uneRateEmp);
      totalInsuranceEmp = socialInsuranceEmp + healthInsuranceEmp + unempInsuranceEmp;
      
      // Phía người sử dụng lao động
      const socRateEr = monthRates.socialInsRateEmployer / 100;
      const heaRateEr = monthRates.healthInsRateEmployer / 100;
      const uneRateEr = monthRates.unemploymentInsRateEmployer / 100;
      const unionRateEr = monthRates.tradeUnionRateEmployer / 100;
      
      socialInsuranceEmployer = Math.round(insuranceSalary * socRateEr);
      healthInsuranceEmployer = Math.round(insuranceSalary * heaRateEr);
      unempInsuranceEmployer = Math.round(insuranceSalary * uneRateEr);
      tradeUnionEmployer = Math.round(insuranceSalary * unionRateEr);
      totalInsuranceEmployer = socialInsuranceEmployer + healthInsuranceEmployer + unempInsuranceEmployer + tradeUnionEmployer;
    }
  }
  
  // 8. Giảm trừ gia cảnh & Thuế TNCN (Bản thân 15.500.000, NPT theo quá trình hoặc cài đặt hiện hành)
  const currentMonthStr = timekeeping ? String(timekeeping.month) : `${settings?.currentYear || 2026}-${String(settings?.currentMonth || 9).padStart(2, '0')}`;
  const effectiveDependents = dependents
    .map(dep => ({
      dep,
      eff: getEffectiveDependentDeductionForMonth(dep, parsedMonth, parsedYear, settings)
    }))
    .filter(item => item.eff.isEligible);

  const dependentCount = effectiveDependents.length;
  const personalDeduction = effFamilyDed.personalDeduction;
  const dependentDeduction = effectiveDependents.reduce((sum, item) => sum + item.eff.amount, 0);
  
  // Thu nhập chịu thuế = Gross - Thu nhập miễn thuế
  // Thu nhập miễn thuế bao gồm: OT phần được miễn (otPayTaxExempt), phụ cấp miễn thuế (taxExemptAllowances), tiền ăn ca phần được miễn (mealTaxExempt)
  const totalTaxExempt = otPayTaxExempt + taxExemptAllowances + mealTaxExempt;
  const taxableIncome = Math.max(0, grossIncome - totalTaxExempt);
  
  // Các khoản giảm trừ khác (Từ thiện, nhân đạo, khuyến học, hưu trí tự nguyện...)
  const normalizedMonthKey = `${parsedYear}-${String(parsedMonth).padStart(2, '0')}`;
  const deductionKey = `${normalizedMonthKey}_${employee.id}`;
  const fallbackKey = `${currentMonthStr}_${employee.id}`;
  const otherTaxDeductionItem = settings?.monthlyOtherTaxDeductions?.[deductionKey] || settings?.monthlyOtherTaxDeductions?.[fallbackKey];
  const otherTaxDeduction = otherTaxDeductionItem ? (Number(otherTaxDeductionItem.amount) || 0) : 0;
  const otherTaxDeductionNote = otherTaxDeductionItem?.note || '';

  // Các khoản giảm trừ tính thuế = Bản thân + Người phụ thuộc + BHXH cá nhân đóng + Các khoản giảm trừ khác
  const totalDeductionsForTax = personalDeduction + dependentDeduction + totalInsuranceEmp + otherTaxDeduction;
  
  // 8.1 Phương thức tính thuế TNCN (Lũy tiến 5 bậc hoặc Khấu trừ % tại nguồn)
  const methodKey = `${normalizedMonthKey}_${employee.id}`;
  const fallbackMethodKey = `${currentMonthStr}_${employee.id}`;
  const taxCalculationMethod: TaxCalculationMethod = settings?.monthlyEmployeeTaxMethods?.[methodKey] || settings?.monthlyEmployeeTaxMethods?.[fallbackMethodKey] || settings?.defaultTaxMethod || 'progressive';
  
  let assessableIncome = 0;
  let personalIncomeTax = 0;
  let taxWithholdingRateApplied = 0;

  if (taxCalculationMethod === 'progressive') {
    // 1. Theo Biểu Lũy Tiến Từng Phần (Mặc định cho HĐLĐ từ 3 tháng trở lên)
    assessableIncome = Math.max(0, taxableIncome - totalDeductionsForTax);
    personalIncomeTax = calculatePersonalIncomeTax(assessableIncome, effTaxBrackets);
    taxWithholdingRateApplied = 0;
  } else if (taxCalculationMethod === 'withholding_non_resident') {
    // 2. Cá nhân không cư trú: Áp dụng mức thuế suất cố định 20% trên thu nhập từ tiền lương, tiền công
    const nonResidentRate = effWithholding.taxWithholdingRateNonResident;
    taxWithholdingRateApplied = nonResidentRate;
    assessableIncome = taxableIncome;
    personalIncomeTax = Math.round(taxableIncome * (nonResidentRate / 100));
  } else if (taxCalculationMethod === 'withholding_request') {
    // 3. Khấu trừ 10% tại nguồn theo yêu cầu cá nhân (Mức chi trả dưới 5.000.000 đồng/lần)
    const withholdingRate = effWithholding.taxWithholdingRateResident;
    taxWithholdingRateApplied = withholdingRate;
    assessableIncome = taxableIncome;
    personalIncomeTax = Math.round(taxableIncome * (withholdingRate / 100));
  } else {
    // 4. withholding_resident: Không ký HĐLĐ hoặc ký dưới 03 tháng
    // - Mức chi trả từ 5.000.000 đồng/lần trở lên: Khấu trừ theo tỷ lệ 10% trước khi trả thu nhập
    // - Dưới 5.000.000 đồng/lần: Chỉ khấu trừ 10% khi cá nhân có yêu cầu (đã có tùy chọn riêng ở trên)
    const withholdingRate = effWithholding.taxWithholdingRateResident;
    const threshold = effWithholding.taxWithholdingThreshold;
    taxWithholdingRateApplied = withholdingRate;
    assessableIncome = taxableIncome;

    if (taxableIncome >= threshold || grossIncome >= threshold) {
      personalIncomeTax = Math.round(taxableIncome * (withholdingRate / 100));
    } else {
      // Dưới 5 triệu không khấu trừ thuế tại nguồn
      personalIncomeTax = 0;
    }
  }
  
  // 9. Thực lĩnh (Net Salary)
  // Thực lĩnh = Gross - BHXH người lao động - Thuế TNCN - Tạm ứng - Khấu trừ khác
  const netSalary = Math.max(0, grossIncome - totalInsuranceEmp - personalIncomeTax - advanceAmount - mealDeduction - otherDeductionAmount);
  
  return {
    id: `pr-${employee.id}-${currentMonthStr}`,
    employeeId: employee.id,
    month: currentMonthStr,
    standardDays,
    actualPaidDays,
    actualWorkDays: timekeeping?.actualWorkDays ?? actualPaidDays,
    actualWorkHours,
    hourlyRateApplied: appliedHourlyRate,
    salaryBasis: effSalaryBasis,
    baseSalary: effBaseSalary,
    effectiveDepartmentId: effectiveWork.departmentId || employee.departmentId,
    effectivePositionId: effectiveWork.positionId || employee.positionId,
    effectiveWorkStatus: effectiveWork.workStatus || employee.workStatus,

    mainSalary,
    otPayTaxable,
    otPayTaxExempt,
    otHoursTotal,
    otHoursEligible,
    otHoursExcess,
    priorYearOtHours,
    taxableAllowances,
    taxExemptAllowances,
    mealAllowance,
    mealTaxExempt,
    mealTaxable,
    grossIncome,
    insuranceSalary,
    socialInsuranceEmp,
    healthInsuranceEmp,
    unempInsuranceEmp,
    totalInsuranceEmp,
    socialInsuranceEmployer,
    healthInsuranceEmployer,
    unempInsuranceEmployer,
    tradeUnionEmployer,
    totalInsuranceEmployer,
    personalDeduction,
    dependentCount,
    dependentDeduction,
    otherTaxDeduction,
    otherTaxDeductionNote,
    totalDeductionsForTax,
    taxableIncome,
    assessableIncome,
    personalIncomeTax,
    taxCalculationMethod,
    taxWithholdingRateApplied,
    advancePayment: advanceAmount,
    mealDeduction,
    tradeUnionEmp: 0,
    otherDeductions: otherDeductionAmount,
    netSalary,
    paymentStatus: settings.monthlyPayrollStatuses?.[`${currentMonthStr}_${employee.id}`] || 'draft'
  };
};

/**
 * Định dạng tiền tệ Việt Nam (VNĐ)
 */
export const formatVND = (amount: number | undefined | null): string => {
  if (amount === undefined || amount === null || isNaN(amount)) return '0 ₫';
  return new Intl.NumberFormat('vi-VN', { style: 'currency', currency: 'VND' }).format(amount);
};

/**
 * Định dạng số thông thường
 */
export const formatNumber = (num: number | undefined | null): string => {
  if (num === undefined || num === null || isNaN(num)) return '0';
  return new Intl.NumberFormat('vi-VN').format(num);
};

/**
 * Tự động tạo / đồng bộ quá trình làm việc hoàn chỉnh cho người lao động từ các mốc thời gian
 * Thử việc, HĐ chính thức, Điều chuyển công tác, Nghỉ thai sản, Nghỉ việc.
 */
export const syncEmployeeWorkHistory = (employee: Employee): WorkHistoryItem[] => {
  const existingHistory = employee.workHistory ? [...employee.workHistory] : [];
  
  if (existingHistory.length === 0) {
    return [];
  }

  const sorted = [...existingHistory].sort((a, b) => (a.fromMonth || '').localeCompare(b.fromMonth || ''));

  // 1. Kiểm tra nếu có giai đoạn thử việc đã kết thúc mà chưa có giai đoạn kế tiếp
  const probItem = sorted.find(i => i.workStatus === 'probation' && i.toMonth);
  if (probItem && probItem.toMonth) {
    const hasAfterProb = sorted.some(i => (i.fromMonth || '') > probItem.toMonth!);
    if (!hasAfterProb) {
      const [pYear, pMonth] = probItem.toMonth.split('-').map(Number);
      const nextDate = new Date(pYear, pMonth, 1);
      const nextMonthStr = `${nextDate.getFullYear()}-${String(nextDate.getMonth() + 1).padStart(2, '0')}`;
      sorted.push({
        id: `wh-postprob-${employee.id}-${Date.now()}`,
        fromMonth: nextMonthStr,
        toMonth: undefined,
        departmentId: employee.departmentId,
        positionId: employee.positionId,
        workStatus: 'active',
        salaryBasis: employee.salaryBasis,
        baseSalary: employee.baseSalary,
        hourlyRate: employee.hourlyRate,
        salaryPercent: 100,
        note: 'Chuyển sang làm việc chính thức sau khi hết thời gian thử việc'
      });
    }
  }

  // 2. Kiểm tra nếu có giai đoạn điều chuyển công tác đã kết thúc mà chưa có giai đoạn kế tiếp
  const transItem = sorted.find(i => i.workStatus === 'transferred' && i.toMonth);
  if (transItem && transItem.toMonth) {
    const hasAfterTrans = sorted.some(i => (i.fromMonth || '') > transItem.toMonth!);
    if (!hasAfterTrans) {
      const [tYear, tMonth] = transItem.toMonth.split('-').map(Number);
      const nextDate = new Date(tYear, tMonth, 1);
      const nextMonthStr = `${nextDate.getFullYear()}-${String(nextDate.getMonth() + 1).padStart(2, '0')}`;
      sorted.push({
        id: `wh-posttrans-${employee.id}-${Date.now()}`,
        fromMonth: nextMonthStr,
        toMonth: undefined,
        departmentId: employee.departmentId,
        positionId: employee.positionId,
        workStatus: 'active',
        salaryBasis: employee.salaryBasis,
        baseSalary: employee.baseSalary,
        hourlyRate: employee.hourlyRate,
        salaryPercent: 100,
        note: 'Quay lại công tác chính thức sau khi hết thời gian điều chuyển'
      });
    }
  }

  // 3. Kiểm tra nếu có giai đoạn nghỉ thai sản đã kết thúc mà chưa có giai đoạn kế tiếp
  const matItem = sorted.find(i => i.workStatus === 'maternity' && i.toMonth);
  if (matItem && matItem.toMonth) {
    const hasAfterMat = sorted.some(i => (i.fromMonth || '') > matItem.toMonth!);
    if (!hasAfterMat) {
      const [mYear, mMonth] = matItem.toMonth.split('-').map(Number);
      const nextDate = new Date(mYear, mMonth, 1);
      const nextMonthStr = `${nextDate.getFullYear()}-${String(nextDate.getMonth() + 1).padStart(2, '0')}`;
      sorted.push({
        id: `wh-postmat-${employee.id}-${Date.now()}`,
        fromMonth: nextMonthStr,
        toMonth: undefined,
        departmentId: employee.departmentId,
        positionId: employee.positionId,
        workStatus: 'active',
        salaryBasis: employee.salaryBasis,
        baseSalary: employee.baseSalary,
        hourlyRate: employee.hourlyRate,
        salaryPercent: 100,
        note: 'Tiếp tục làm việc chính thức sau khi kết thúc thời gian nghỉ thai sản'
      });
    }
  }

  return sorted.sort((a, b) => (a.fromMonth || '').localeCompare(b.fromMonth || ''));
};

/**
 * Kiểm tra xem người lao động có làm việc và phát sinh công/lương trong tháng cụ thể hay không.
 * Nếu đã nghỉ việc, điều chuyển công tác, nghỉ thai sản sẽ không hiện thông tin các tháng không liên quan.
 * Đồng bộ chính xác với Quá trình làm việc và các mốc thời gian.
 * @param employee Hồ sơ nhân viên
 * @param month Tháng (1 - 12)
 * @param year Năm (vd: 2026)
 */
export const isEmployeeActiveInMonth = (
  employee: Employee,
  month: number,
  year: number
): boolean => {
  const targetMonthStr = `${year}-${String(month).padStart(2, '0')}`;
  const hasDatedWorkHistory = (employee.workHistory || []).some(
    h => Boolean(normalizeToMonthKey(h.fromMonth) || (h.toMonth && normalizeToMonthKey(h.toMonth)))
  );

  // 1. Nếu chưa có Quá trình làm việc chi tiết, kiểm tra ngày vào làm
  if (!hasDatedWorkHistory && employee.startDate) {
    const startMonthStr = normalizeToMonthKey(employee.startDate);
    if (startMonthStr && targetMonthStr < startMonthStr) {
      return false;
    }
  }

  // 2. Tra cứu trạng thái làm việc có hiệu lực trong tháng theo Quá trình làm việc
  const effective = getEffectiveWorkRecordForMonth(employee, year, month);

  if (hasDatedWorkHistory && !effective.matchedWorkHistory) {
    return false;
  }

  // Không hiển thị nếu trong tháng này đã nghỉ việc, đang nghỉ thai sản hoặc đang điều chuyển
  if (effective.workStatus === 'resigned') {
    return false;
  }
  if (effective.workStatus === 'maternity') {
    return false;
  }
  if (effective.workStatus === 'transferred') {
    return false;
  }

  return true;
};

/**
 * Trả về nhãn trạng thái và thông tin chi tiết thời gian đi kèm
 */
export const getEmployeeWorkStatusDetails = (employee: Employee): {
  label: string;
  details: string;
  colorClass: string;
} => {
  switch (employee.workStatus) {
    case 'probation': {
      let details = '';
      if (employee.probationStartDate && employee.probationEndDate) {
        details = `${employee.probationStartDate} đến ${employee.probationEndDate}`;
      } else if (employee.probationStartDate) {
        details = `Từ ${employee.probationStartDate}`;
      }
      return {
        label: 'Thử việc',
        details: details ? `(${details})` : '',
        colorClass: 'bg-amber-100 text-amber-800 border-amber-300'
      };
    }
    case 'resigned': {
      let details = '';
      if (employee.resignationDate) {
        details = `Nghỉ ngày: ${employee.resignationDate}`;
      }
      return {
        label: 'Đã nghỉ việc',
        details: details ? `(${details})` : '',
        colorClass: 'bg-rose-100 text-rose-800 border-rose-300'
      };
    }
    case 'maternity': {
      let details = '';
      if (employee.maternityStartDate && employee.maternityEndDate) {
        details = `${employee.maternityStartDate} đến ${employee.maternityEndDate}`;
      } else if (employee.maternityStartDate) {
        details = `Từ ${employee.maternityStartDate}`;
      }
      return {
        label: 'Nghỉ thai sản',
        details: details ? `(${details})` : '',
        colorClass: 'bg-purple-100 text-purple-800 border-purple-300'
      };
    }
    case 'transferred': {
      let details = '';
      if (employee.transferStartDate && employee.transferEndDate) {
        details = `${employee.transferStartDate} đến ${employee.transferEndDate}`;
      } else if (employee.transferStartDate) {
        details = `Từ ${employee.transferStartDate}`;
      }
      if (employee.transferLocation) {
        details = details ? `${details} - Đến: ${employee.transferLocation}` : `Đến: ${employee.transferLocation}`;
      }
      return {
        label: 'Điều chuyển',
        details: details ? `(${details})` : '',
        colorClass: 'bg-blue-100 text-blue-800 border-blue-300'
      };
    }
    case 'active':
    default:
      return {
        label: 'Chính thức',
        details: '',
        colorClass: 'bg-emerald-100 text-emerald-800 border-emerald-300'
      };
  }
};

/**
 * Biểu thuế lũy tiến từng phần theo NĂM (quy đổi từ biểu tháng x 12 tháng)
 * Áp dụng khi quyết toán thuế TNCN cuối năm
 */
export const calculateAnnualPersonalIncomeTax = (
  annualAssessableIncome: number,
  brackets?: TaxBracket[]
): number => {
  if (annualAssessableIncome <= 0) return 0;

  const activeBrackets = brackets !== undefined ? brackets : DEFAULT_TAX_BRACKETS;
  if (activeBrackets.length === 0) return 0;
  const sorted = [...activeBrackets].sort((a, b) => a.min - b.min);
  let totalTax = 0;

  for (const b of sorted) {
    const rateDecimal = b.rate > 1 ? b.rate / 100 : b.rate;
    const annualMin = b.min * 12;
    const annualMax = (b.max === null || b.max === undefined || b.max === Infinity || b.max <= 0) 
      ? Infinity 
      : b.max * 12;

    if (annualAssessableIncome > annualMin) {
      const taxableInBracket = Math.min(annualAssessableIncome, annualMax) - annualMin;
      if (taxableInBracket > 0) {
        totalTax += Math.round(taxableInBracket * rateDecimal);
      }
    }
  }

  return Math.round(totalTax);
};

export interface AnnualTaxMonthDetail {
  month: number;
  grossIncome: number;
  taxableIncome: number;
  assessableIncome: number;
  deductions: number;
  taxWithheld: number;
  taxMethod: TaxCalculationMethod;
  otherTaxDeduction?: number;
  otherTaxDeductionNote?: string;
}

export interface CombinedAnnualTaxRecord {
  id: string; // Số CCCD / Mã định danh thuế chính
  taxId: string; // Số CCCD chính là mã số thuế TNCN
  idCardNumber: string;
  fullName: string;
  employeeCodes: string[]; // Danh sách mã NV gộp (ví dụ: DEV-2041, NVKD-2041)
  employeeIds: string[];
  departmentNames: string[];
  positionNames: string[];
  hasMultipleCodes: boolean; // Trùng CCCD khác mã NV
  
  // Chi tiết số thuế TNCN bị khấu trừ từng tháng (Tháng 1 đến Tháng 12)
  monthsDetail: Record<number, AnnualTaxMonthDetail>;
  monthlyTaxWithheld: Record<number, number>; // key 1..12 -> số thuế TNCN bị khấu trừ

  // Tổng hợp cả năm
  totalMonthsActive: number;
  totalGrossIncomeYear: number;
  totalTaxableIncomeYear: number; // Tổng thu nhập chịu thuế cả năm
  totalPersonalDeductionYear: number;
  totalDependentDeductionYear: number;
  totalInsuranceDeductionYear: number;
  totalOtherTaxDeductionYear: number; // Tổng các khoản giảm trừ khác cả năm (từ thiện, nhân đạo, khuyến học, hưu trí...)
  totalDeductionsYear: number; // = Bản thân + NPT + BHXH + Giảm trừ khác
  
  totalAssessableIncomeYear: number;
  totalTaxWithheldYear: number; // Tổng số thuế TNCN bị khấu trừ cả năm (Tổng 12 tháng)
  annualPayableTax: number; // Thuế TNCN tính theo Tổng thu nhập chịu thuế cả năm (quyết toán năm)
  taxDifference: number; // Chênh lệch giữa tổng số bị khấu trừ và thuế TNCN phải nộp theo năm
  // taxDifference > 0: Nộp thừa (Được hoàn thuế)
  // taxDifference < 0: Nộp thiếu (Cần nộp thêm)
  // taxDifference = 0: Khớp đúng
}

/**
 * Tính toán báo cáo thuế TNCN cả năm (Quyết toán thuế TNCN năm)
 * TÍNH GỘP THU NHẬP của những lao động trùng Căn cước công dân (Mã số thuế) nhưng khác mã NV
 */
export const calculateCombinedAnnualTaxReport = (
  employees: Employee[],
  timekeepings: TimekeepingRecord[],
  insurances: InsuranceRecord[],
  mealRegistrations: MealRegistration[],
  specialAllowances: SpecialAllowance[],
  dependents: Dependent[],
  settings: SystemSettings,
  targetYear?: number
): CombinedAnnualTaxRecord[] => {
  const year = targetYear || settings.currentYear;
  const depMap = new Map(settings.departments.map(d => [d.id, d.name]));
  const posMap = new Map(settings.positions.map(p => [p.id, p.name]));

  // 1. Nhóm nhân viên theo số Căn cước công dân (Mã số thuế TNCN chính là số CCCD)
  const cccdGroups = new Map<string, Employee[]>();

  employees.forEach(emp => {
    // Mã số thuế TNCN chính là số Căn cước công dân
    const cccdKey = (emp.idCardNumber || emp.taxId || emp.employeeCode).trim();
    if (!cccdGroups.has(cccdKey)) {
      cccdGroups.set(cccdKey, []);
    }
    cccdGroups.get(cccdKey)!.push(emp);
  });

  const reportRecords: CombinedAnnualTaxRecord[] = [];

  cccdGroups.forEach((groupEmps, cccd) => {
    const primaryEmp = groupEmps[0];
    const employeeCodes = Array.from(new Set(groupEmps.map(e => e.employeeCode)));
    const employeeIds = groupEmps.map(e => e.id);
    const departmentNames = Array.from(new Set(groupEmps.map(e => depMap.get(e.departmentId) || '').filter(Boolean)));
    const positionNames = Array.from(new Set(groupEmps.map(e => posMap.get(e.positionId) || '').filter(Boolean)));
    const hasMultipleCodes = employeeCodes.length > 1;

    // Chi tiết 12 tháng
    const monthsDetail: Record<number, AnnualTaxMonthDetail> = {};
    const monthlyTaxWithheld: Record<number, number> = {};

    let totalGrossIncomeYear = 0;
    let totalTaxableIncomeYear = 0;
    let totalPersonalDeductionYear = 0;
    let totalDependentDeductionYear = 0;
    let totalInsuranceDeductionYear = 0;
    let totalOtherTaxDeductionYear = 0;
    let totalTaxWithheldYear = 0;
    let activeMonthsCount = 0;

    for (let m = 1; m <= 12; m++) {
      const monthStr = `${year}-${String(m).padStart(2, '0')}`;
      let monthGross = 0;
      let monthTaxable = 0;
      let monthAssessable = 0;
      let monthDeductions = 0;
      let monthTaxWithheld = 0;
      let monthOtherDeductions = 0;
      let monthOtherDeductionNote = '';
      let hasActiveInMonth = false;
      let primaryMethod: TaxCalculationMethod = 'progressive';

      // Tính gộp thu nhập của tất cả các mã NV có cùng CCCD trong tháng m
      groupEmps.forEach(emp => {
        if (!isEmployeeActiveInMonth(emp, m, year)) return;

        hasActiveInMonth = true;

        const tk = timekeepings.find(t =>
          t.employeeId === emp.id && (
            String(t.month) === monthStr ||
            (Number(t.month) === m && (!t.year || t.year === year)) ||
            (String(t.month) === String(m) && (!t.year || t.year === year)) ||
            (!t.month && m === settings.currentMonth && year === settings.currentYear)
          )
        );
        const ins = insurances.find(i => i.employeeId === emp.id);
        const meal = mealRegistrations.find(mReg => mReg.employeeId === emp.id && (mReg.month === monthStr || !mReg.month));
        const empAllowances = specialAllowances.filter(a => a.employeeId === emp.id && (a.month === monthStr || !a.month));
        const empDependents = dependents.filter(d => d.employeeId === emp.id);

        const monthSettings: SystemSettings = {
          ...settings,
          currentMonth: m,
          currentYear: year
        };

        const payroll = calculateEmployeePayroll(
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

        monthGross += payroll.grossIncome;
        monthTaxable += payroll.taxableIncome;
        monthAssessable += payroll.assessableIncome;
        monthDeductions += payroll.totalDeductionsForTax;
        monthTaxWithheld += payroll.personalIncomeTax;

        if (payroll.taxCalculationMethod && payroll.taxCalculationMethod !== 'progressive') {
          primaryMethod = payroll.taxCalculationMethod;
        }

        totalPersonalDeductionYear += payroll.personalDeduction;
        totalDependentDeductionYear += payroll.dependentDeduction;
        totalInsuranceDeductionYear += payroll.totalInsuranceEmp;
        const otherDed = payroll.otherTaxDeduction || 0;
        totalOtherTaxDeductionYear += otherDed;
        monthOtherDeductions += otherDed;
        if (payroll.otherTaxDeductionNote) {
          monthOtherDeductionNote = payroll.otherTaxDeductionNote;
        }
      });

      if (hasActiveInMonth && monthGross > 0) {
        activeMonthsCount++;
      }

      monthlyTaxWithheld[m] = monthTaxWithheld;
      monthsDetail[m] = {
        month: m,
        grossIncome: monthGross,
        taxableIncome: monthTaxable,
        assessableIncome: monthAssessable,
        deductions: monthDeductions,
        taxWithheld: monthTaxWithheld,
        taxMethod: primaryMethod,
        otherTaxDeduction: monthOtherDeductions,
        otherTaxDeductionNote: monthOtherDeductionNote
      };

      totalGrossIncomeYear += monthGross;
      totalTaxableIncomeYear += monthTaxable;
      totalTaxWithheldYear += monthTaxWithheld;
    }

    // Nếu người lao động không có thu nhập nào trong cả năm thì bỏ qua
    if (totalGrossIncomeYear === 0 && activeMonthsCount === 0) {
      return;
    }

    // Tổng các khoản giảm trừ cả năm (bao gồm Bản thân + NPT + BHXH + Các khoản giảm trừ khác)
    const totalDeductionsYear = totalPersonalDeductionYear + totalDependentDeductionYear + totalInsuranceDeductionYear + totalOtherTaxDeductionYear;
    
    // Thu nhập tính thuế cả năm = max(0, Tổng thu nhập chịu thuế cả năm - Tổng giảm trừ cả năm)
    const totalAssessableIncomeYear = Math.max(0, totalTaxableIncomeYear - totalDeductionsYear);

    // Thuế TNCN tính theo Tổng thu nhập chịu thuế cả năm (quyết toán năm theo biểu lũy tiến quy năm)
    const annualBrackets = getTaxBracketsForMonth(settings, year, 12).brackets;
    const annualPayableTax = calculateAnnualPersonalIncomeTax(totalAssessableIncomeYear, annualBrackets);

    // Chênh lệch giữa tổng số bị khấu trừ và thuế TNCN phải nộp theo năm
    // Chênh lệch = Tổng thuế TNCN đã khấu trừ cả năm - Thuế TNCN phải nộp theo năm
    const taxDifference = totalTaxWithheldYear - annualPayableTax;

    reportRecords.push({
      id: cccd,
      taxId: cccd,
      idCardNumber: cccd,
      fullName: primaryEmp.fullName,
      employeeCodes,
      employeeIds,
      departmentNames,
      positionNames,
      hasMultipleCodes,
      monthsDetail,
      monthlyTaxWithheld,
      totalMonthsActive: activeMonthsCount,
      totalGrossIncomeYear,
      totalTaxableIncomeYear,
      totalPersonalDeductionYear,
      totalDependentDeductionYear,
      totalInsuranceDeductionYear,
      totalOtherTaxDeductionYear,
      totalDeductionsYear,
      totalAssessableIncomeYear,
      totalTaxWithheldYear,
      annualPayableTax,
      taxDifference
    });
  });

  return reportRecords;
};


