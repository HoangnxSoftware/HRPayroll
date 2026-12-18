import React, { useState, useEffect, useMemo } from 'react';
import {
  X,
  CalendarCheck,
  Search,
  Clock,
  Moon,
  Utensils,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Users,
  AlertCircle
} from 'lucide-react';
import {
  Employee,
  SystemSettings,
  TimekeepingRecord,
  DayAttendance,
  AttendanceSymbol,
  WorkShift,
  MealRegistration
} from '../types';
import {
  WORK_SHIFTS,
  getShiftInfo,
  calculateOtHours,
  isNightTimeOt,
  getSuggestedOtRange
} from '../utils/shiftHelper';
import {
  recalculateTimekeepingSummary,
  getEffectiveWorkRecordForMonth
} from '../utils/payrollCalculator';
import {
  buildDepartmentHierarchy,
  getDepartmentDescendantIdSet,
  getDepartmentOptionLabel
} from '../utils/departmentHelper';

interface BatchDailyTimekeepingModalProps {
  isOpen: boolean;
  onClose: () => void;
  initialDay: number;
  month: number;
  year: number;
  daysInMonth: number;
  activeEmployees: Employee[];
  timekeepings: TimekeepingRecord[];
  settings: SystemSettings;
  mealRegistrations?: MealRegistration[];
  onBatchUpdateTimekeeping: (records: TimekeepingRecord[]) => void;
  onAppliedNotice?: (message: string) => void;
}

type OtApplyMode = 'keep' | 'set' | 'clear';
type MealApplyMode = 'by_registration' | 'keep' | 'custom' | 'clear';
type StatusFilter = 'all' | 'unrecorded' | 'recorded' | 'has_ot';

export const BatchDailyTimekeepingModal: React.FC<BatchDailyTimekeepingModalProps> = ({
  isOpen,
  onClose,
  initialDay,
  month,
  year,
  daysInMonth,
  activeEmployees,
  timekeepings,
  settings,
  mealRegistrations,
  onBatchUpdateTimekeeping,
  onAppliedNotice
}) => {
  const monthKey = `${year}-${String(month).padStart(2, '0')}`;
  const daysArray = useMemo(() => Array.from({ length: daysInMonth }, (_, i) => i + 1), [daysInMonth]);

  const [selectedDay, setSelectedDay] = useState<number>(Math.min(Math.max(1, initialDay), daysInMonth));
  const [searchQuery, setSearchQuery] = useState('');
  const [deptFilter, setDeptFilter] = useState<string>('all');
  const [statusFilter, setStatusFilter] = useState<StatusFilter>('all');
  const [selectedEmpIds, setSelectedEmpIds] = useState<Set<string>>(new Set());

  // Cấu hình chấm công ngày đang chọn
  const [symbol, setSymbol] = useState<AttendanceSymbol>('X');
  const [shiftChoice, setShiftChoice] = useState<WorkShift | 'auto_by_position' | 'keep'>('ca_hanh_chinh');

  // Cấu hình OT hàng loạt
  const [otMode, setOtMode] = useState<OtApplyMode>('keep');
  const [otStartTime, setOtStartTime] = useState<string>('17:30');
  const [otEndTime, setOtEndTime] = useState<string>('19:30');
  const [otType, setOtType] = useState<'normal' | 'weekend' | 'holiday'>('normal');
  const [otHours, setOtHours] = useState<number>(2);
  const [otReason, setOtReason] = useState<string>('');

  // Cấu hình Suất ăn ca
  const [mealMode, setMealMode] = useState<MealApplyMode>('by_registration');
  const [customLunch, setCustomLunch] = useState<boolean>(true);
  const [customAfternoon, setCustomAfternoon] = useState<boolean>(false);
  const [customDinner, setCustomDinner] = useState<boolean>(false);

  const [inlineToast, setInlineToast] = useState<string | null>(null);
  const [inlineError, setInlineError] = useState<string | null>(null);

  const depMap = useMemo(() => new Map(settings.departments.map(d => [d.id, d.name])), [settings.departments]);
  const holidaySet = useMemo(() => new Set(settings.holidays.map(h => h.date)), [settings.holidays]);

  const isRecordForMonth = (t: TimekeepingRecord) => {
    const tMonthStr = String(t.month || '');
    if (tMonthStr === monthKey) return true;
    if (tMonthStr.includes('-')) return tMonthStr === monthKey;
    const tMonthNum = Number(t.month);
    const tYearNum = t.year || settings.currentYear;
    if (tMonthNum === month && tYearNum === year) return true;
    if (!t.month && month === settings.currentMonth && year === settings.currentYear) return true;
    return false;
  };

  const empTimekeepingMap = useMemo(() => {
    const map = new Map<string, TimekeepingRecord>();
    timekeepings.forEach(t => {
      if (isRecordForMonth(t)) {
        map.set(t.employeeId, t);
      }
    });
    return map;
  }, [timekeepings, monthKey, month, year]);

  const getEmpRecord = (empId: string): TimekeepingRecord => {
    const found = empTimekeepingMap.get(empId);
    if (found) return found;
    const days: Record<number, DayAttendance> = {};
    for (let d = 1; d <= daysInMonth; d++) {
      days[d] = {
        symbol: '',
        hours: 0,
        otNormalHours: 0,
        otWeekendHours: 0,
        otHolidayHours: 0,
        hadMeal: false,
        mealLunch: false,
        mealAfternoon: false,
        mealDinner: false
      };
    }
    return {
      id: `tk-${empId}-${monthKey}`,
      employeeId: empId,
      year,
      month: monthKey,
      days,
      actualWorkDays: 0,
      paidLeaveDays: 0,
      holidayDays: 0,
      unpaidLeaveDays: 0,
      insuranceLeaveDays: 0,
      totalPaidDays: 0,
      totalOtNormalHours: 0,
      totalOtWeekendHours: 0,
      totalOtHolidayHours: 0,
      totalMeals: 0,
      totalMealsLunch: 0,
      totalMealsAfternoon: 0,
      totalMealsDinner: 0
    };
  };

  const isHolidayDay = (d: number) => {
    const dateStr = `${year}-${String(month).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    return holidaySet.has(dateStr);
  };
  const isSundayDay = (d: number) => new Date(year, month - 1, d).getDay() === 0;
  const isSaturdayDay = (d: number) => new Date(year, month - 1, d).getDay() === 6;

  // Khởi tạo lại khi mở modal
  useEffect(() => {
    if (!isOpen) return;
    const clampedDay = Math.min(Math.max(1, initialDay || 1), daysInMonth);
    setSelectedDay(clampedDay);
    setSearchQuery('');
    setDeptFilter('all');
    setStatusFilter('all');
    setSelectedEmpIds(new Set(activeEmployees.map(e => e.id)));
    setInlineToast(null);
    setInlineError(null);
    setOtMode('keep');
    setOtReason('');
  }, [isOpen, initialDay, daysInMonth]);

  // Cập nhật gợi ý ký hiệu/loại OT tự động theo ngày đang chọn (Lễ / CN / Ngày thường)
  useEffect(() => {
    if (!isOpen) return;
    const hol = isHolidayDay(selectedDay);
    const sun = isSundayDay(selectedDay);
    setOtType(hol ? 'holiday' : sun ? 'weekend' : 'normal');
    if (hol) {
      setSymbol('L');
    } else if (sun) {
      setSymbol('K');
    } else {
      setSymbol('X');
    }
  }, [selectedDay, isOpen, holidaySet, month, year]);

  // Thống kê số người đã chấm theo từng ngày 1..daysInMonth
  const dayRecordedCountMap = useMemo(() => {
    const map = new Map<number, number>();
    daysArray.forEach(d => {
      let count = 0;
      activeEmployees.forEach(emp => {
        const dayRec = empTimekeepingMap.get(emp.id)?.days?.[d];
        const totalOt = (dayRec?.otNormalHours || 0) + (dayRec?.otWeekendHours || 0) + (dayRec?.otHolidayHours || 0);
        if (dayRec?.symbol || totalOt > 0) count++;
      });
      map.set(d, count);
    });
    return map;
  }, [daysArray, activeEmployees, empTimekeepingMap]);

  // Danh sách nhân viên sau bộ lọc trong modal
  const filteredEmployees = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const deptFilterSet = deptFilter === 'all' ? null : getDepartmentDescendantIdSet(settings.departments, deptFilter);
    return activeEmployees.filter(emp => {
      const eff = getEffectiveWorkRecordForMonth(emp, year, month);
      const effDeptId = eff.departmentId || emp.departmentId;
      if (deptFilterSet && !deptFilterSet.has(effDeptId)) return false;
      if (q) {
        const hit =
          emp.fullName.toLowerCase().includes(q) ||
          emp.employeeCode.toLowerCase().includes(q) ||
          (emp.idCardNumber || '').toLowerCase().includes(q);
        if (!hit) return false;
      }
      if (statusFilter !== 'all') {
        const dayRec = empTimekeepingMap.get(emp.id)?.days?.[selectedDay];
        const hasSym = Boolean(dayRec?.symbol);
        const hasOt =
          (dayRec?.otNormalHours || 0) + (dayRec?.otWeekendHours || 0) + (dayRec?.otHolidayHours || 0) > 0;
        if (statusFilter === 'unrecorded' && (hasSym || hasOt)) return false;
        if (statusFilter === 'recorded' && !hasSym && !hasOt) return false;
        if (statusFilter === 'has_ot' && !hasOt) return false;
      }
      return true;
    });
  }, [activeEmployees, deptFilter, settings.departments, searchQuery, statusFilter, empTimekeepingMap, selectedDay, year, month]);

  const allFilteredSelected =
    filteredEmployees.length > 0 && filteredEmployees.every(e => selectedEmpIds.has(e.id));

  const toggleSelectAllFiltered = () => {
    setSelectedEmpIds(prev => {
      const next = new Set(prev);
      if (allFilteredSelected) {
        filteredEmployees.forEach(e => next.delete(e.id));
      } else {
        filteredEmployees.forEach(e => next.add(e.id));
      }
      return next;
    });
  };

  const handleSelectOnlyUnrecorded = () => {
    const next = new Set<string>();
    filteredEmployees.forEach(emp => {
      const dayRec = empTimekeepingMap.get(emp.id)?.days?.[selectedDay];
      const hasOt =
        (dayRec?.otNormalHours || 0) + (dayRec?.otWeekendHours || 0) + (dayRec?.otHolidayHours || 0) > 0;
      if (!dayRec?.symbol && !hasOt) {
        next.add(emp.id);
      }
    });
    setSelectedEmpIds(next);
  };

  const toggleEmployee = (empId: string) => {
    setSelectedEmpIds(prev => {
      const next = new Set(prev);
      if (next.has(empId)) next.delete(empId);
      else next.add(empId);
      return next;
    });
  };

  const handleOtTimeUpdate = (start?: string, end?: string) => {
    setOtStartTime(start || '');
    setOtEndTime(end || '');
    const calc = calculateOtHours(start, end);
    setOtHours(calc);
  };

  const handleQuickSuggestedOt = (targetHours: number) => {
    const baseShift: WorkShift =
      shiftChoice === 'auto_by_position' || shiftChoice === 'keep' ? 'ca_hanh_chinh' : shiftChoice;
    const { start, end } = getSuggestedOtRange(baseShift, targetHours);
    setOtStartTime(start);
    setOtEndTime(end);
    setOtHours(calculateOtHours(start, end) || targetHours);
  };

  const applyBatchForSelectedDay = (advanceNextDay: boolean, closeAfter: boolean) => {
    setInlineError(null);
    const targetEmployees = activeEmployees.filter(e => selectedEmpIds.has(e.id));
    if (targetEmployees.length === 0) {
      setInlineError('Vui lòng chọn ít nhất 1 người lao động để áp dụng chấm công.');
      return;
    }

    const updatedRecords: TimekeepingRecord[] = targetEmployees.map(emp => {
      const tk = getEmpRecord(emp.id);
      const prevDay: DayAttendance = tk.days?.[selectedDay] || {
        symbol: '',
        hours: 0,
        otNormalHours: 0,
        otWeekendHours: 0,
        otHolidayHours: 0,
        hadMeal: false,
        mealLunch: false,
        mealAfternoon: false,
        mealDinner: false
      };

      // 1. Ca làm việc
      let resolvedShift: WorkShift | undefined;
      if (symbol === '') {
        resolvedShift = undefined;
      } else if (shiftChoice === 'keep') {
        resolvedShift = prevDay.shift || (emp.positionId === 'pos-cn' ? 'ca_1' : 'ca_hanh_chinh');
      } else if (shiftChoice === 'auto_by_position') {
        resolvedShift = emp.positionId === 'pos-cn' ? 'ca_1' : 'ca_hanh_chinh';
      } else {
        resolvedShift = shiftChoice;
      }

      // 2. Giờ công chuẩn theo ký hiệu & ca
      let resolvedHours = 0;
      if (symbol === 'X') {
        resolvedHours = getShiftInfo(resolvedShift).standardHours;
      } else if (symbol === 'X/2') {
        resolvedHours = 4;
      } else if (symbol === 'L' || symbol === 'P' || symbol === 'CT') {
        resolvedHours = 8;
      }

      // 3. Làm thêm giờ (OT)
      let nextOtStart = prevDay.otStartTime;
      let nextOtEnd = prevDay.otEndTime;
      let nextOtReason = prevDay.otReason;
      let nextOtType = prevDay.otType;
      let nextOtNormal = prevDay.otNormalHours || 0;
      let nextOtWeekend = prevDay.otWeekendHours || 0;
      let nextOtHoliday = prevDay.otHolidayHours || 0;

      if (otMode === 'clear') {
        nextOtStart = undefined;
        nextOtEnd = undefined;
        nextOtReason = undefined;
        nextOtType = undefined;
        nextOtNormal = 0;
        nextOtWeekend = 0;
        nextOtHoliday = 0;
      } else if (otMode === 'set') {
        const hrs = Math.max(0, Number(otHours) || 0);
        nextOtStart = hrs > 0 ? otStartTime || undefined : undefined;
        nextOtEnd = hrs > 0 ? otEndTime || undefined : undefined;
        nextOtReason = hrs > 0 ? otReason.trim() || undefined : undefined;
        nextOtType = hrs > 0 ? otType : undefined;
        nextOtNormal = otType === 'normal' ? hrs : 0;
        nextOtWeekend = otType === 'weekend' ? hrs : 0;
        nextOtHoliday = otType === 'holiday' ? hrs : 0;
      }

      // 4. Suất ăn ca trong ngày
      let nextLunch = !!prevDay.mealLunch;
      let nextAfternoon = !!prevDay.mealAfternoon;
      let nextDinner = !!prevDay.mealDinner;

      if (mealMode === 'clear' || symbol === '') {
        nextLunch = false;
        nextAfternoon = false;
        nextDinner = false;
      } else if (mealMode === 'by_registration') {
        const isWorking = symbol === 'X' || symbol === 'X/2' || symbol === 'CT';
        if (isWorking) {
          const empMealReg = mealRegistrations?.find(
            m => m.employeeId === emp.id && (m.month === monthKey || !m.month)
          );
          nextLunch = empMealReg?.registerLunch !== false;
          nextAfternoon = !!empMealReg?.registerAfternoon;
          nextDinner = !!empMealReg?.registerDinner;
        } else {
          nextLunch = false;
          nextAfternoon = false;
          nextDinner = false;
        }
      } else if (mealMode === 'custom') {
        nextLunch = customLunch;
        nextAfternoon = customAfternoon;
        nextDinner = customDinner;
      }

      const nextDayRecord: DayAttendance = {
        symbol,
        shift: resolvedShift,
        hours: resolvedHours,
        otStartTime: nextOtStart,
        otEndTime: nextOtEnd,
        otReason: nextOtReason,
        otType: nextOtType,
        otNormalHours: nextOtNormal,
        otWeekendHours: nextOtWeekend,
        otHolidayHours: nextOtHoliday,
        mealLunch: nextLunch,
        mealAfternoon: nextAfternoon,
        mealDinner: nextDinner,
        hadMeal: nextLunch || nextAfternoon || nextDinner
      };

      return recalculateTimekeepingSummary({
        ...tk,
        year,
        month: monthKey,
        days: {
          ...tk.days,
          [selectedDay]: nextDayRecord
        }
      });
    });

    onBatchUpdateTimekeeping(updatedRecords);

    const otSuffix =
      otMode === 'set' && otHours > 0
        ? ` · OT +${otHours}h (${otStartTime || '--'}–${otEndTime || '--'})`
        : otMode === 'clear'
          ? ' · Đã xóa OT'
          : '';
    const summaryMsg = `Đã chấm công hàng loạt Ngày ${selectedDay}/${month}/${year} (${symbol ? `Ký hiệu ${symbol}` : 'Xóa trống'}${otSuffix}) cho ${targetEmployees.length} người lao động.`;

    if (closeAfter) {
      onAppliedNotice?.(summaryMsg);
      onClose();
      return;
    }

    setInlineToast(summaryMsg);
    if (advanceNextDay && selectedDay < daysInMonth) {
      setSelectedDay(prev => Math.min(daysInMonth, prev + 1));
    }
  };

  if (!isOpen) return null;

  const isHolSelected = isHolidayDay(selectedDay);
  const isSunSelected = isSundayDay(selectedDay);
  const isSatSelected = isSaturdayDay(selectedDay);
  const dow = new Date(year, month - 1, selectedDay).getDay();
  const dowLabel = isHolSelected ? 'Ngày Lễ, Tết' : dow === 0 ? 'Chủ nhật' : `Thứ ${dow + 1}`;

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 backdrop-blur-xs p-3 sm:p-5">
      <div className="bg-white rounded-2xl border border-slate-200 shadow-2xl w-full max-w-5xl max-h-[94vh] flex flex-col overflow-hidden text-xs">
        {/* Header */}
        <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between gap-4 bg-white shrink-0">
          <div className="flex items-center gap-3 min-w-0">
            <div className="p-2.5 bg-emerald-50 text-emerald-700 rounded-xl border border-emerald-200 shrink-0">
              <Users className="w-5 h-5" />
            </div>
            <div className="min-w-0">
              <h3 className="text-base font-bold text-slate-900 truncate">
                Chấm Công &amp; OT Hàng Loạt Theo Từng Ngày
              </h3>
              <p className="text-xs text-slate-500 mt-0.5 truncate tabular-nums">
                Tháng {month}/{year} · Ngày đang chọn: {String(selectedDay).padStart(2, '0')}/
                {String(month).padStart(2, '0')}/{year} ({dowLabel})
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <div className="flex items-center border border-slate-200 rounded-xl bg-slate-50 p-0.5">
              <button
                type="button"
                onClick={() => setSelectedDay(d => Math.max(1, d - 1))}
                disabled={selectedDay <= 1}
                className="p-1.5 rounded-lg hover:bg-white text-slate-700 disabled:opacity-35 cursor-pointer disabled:cursor-not-allowed"
                title="Ngày trước"
              >
                <ChevronLeft className="w-4 h-4" />
              </button>
              <span className="px-2.5 font-mono font-bold text-slate-900 tabular-nums whitespace-nowrap">
                Ngày {selectedDay}/{month}
              </span>
              <button
                type="button"
                onClick={() => setSelectedDay(d => Math.min(daysInMonth, d + 1))}
                disabled={selectedDay >= daysInMonth}
                className="p-1.5 rounded-lg hover:bg-white text-slate-700 disabled:opacity-35 cursor-pointer disabled:cursor-not-allowed"
                title="Ngày tiếp theo"
              >
                <ChevronRight className="w-4 h-4" />
              </button>
            </div>

            <button
              type="button"
              onClick={onClose}
              className="p-1.5 text-slate-400 hover:text-slate-700 hover:bg-slate-100 rounded-lg cursor-pointer"
              title="Đóng"
            >
              <X className="w-5 h-5" />
            </button>
          </div>
        </div>

        {/* Scrollable Content */}
        <div className="p-5 space-y-5 overflow-y-auto flex-1">
          {/* 1. Dải chọn ngày 1..daysInMonth */}
          <div className="space-y-1.5">
            <div className="flex items-center justify-between text-xs">
              <span className="font-bold text-slate-800">1. Chọn Ngày Chấm Công Trong Tháng {month}/{year}</span>
              <span className="text-slate-500 tabular-nums">
                Đã chấm ngày {selectedDay}: <strong className="text-slate-900">{dayRecordedCountMap.get(selectedDay) || 0}/{activeEmployees.length}</strong> người
              </span>
            </div>
            <div className="flex items-center gap-1.5 overflow-x-auto pb-1.5 pt-0.5">
              {daysArray.map(d => {
                const isSel = d === selectedDay;
                const hol = isHolidayDay(d);
                const sun = isSundayDay(d);
                const sat = isSaturdayDay(d);
                const recCount = dayRecordedCountMap.get(d) || 0;
                const dayName = hol
                  ? 'Lễ'
                  : sun
                    ? 'CN'
                    : sat
                      ? 'T7'
                      : `T${new Date(year, month - 1, d).getDay() + 1}`;

                return (
                  <button
                    key={d}
                    type="button"
                    onClick={() => {
                      setSelectedDay(d);
                      setInlineToast(null);
                      setInlineError(null);
                    }}
                    className={`min-w-[44px] px-2 py-1.5 rounded-xl border transition-colors cursor-pointer flex flex-col items-center justify-center shrink-0 tabular-nums ${
                      isSel
                        ? 'bg-emerald-600 text-white border-emerald-600 shadow-xs'
                        : hol
                          ? 'bg-amber-50 text-amber-900 border-amber-200 hover:bg-amber-100'
                          : sun
                            ? 'bg-rose-50/70 text-rose-700 border-rose-200 hover:bg-rose-100'
                            : sat
                              ? 'bg-sky-50/70 text-sky-800 border-sky-200 hover:bg-sky-100'
                              : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                    }`}
                  >
                    <span className="font-bold text-xs leading-none">{d}</span>
                    <span className={`text-[9px] mt-0.5 ${isSel ? 'text-emerald-100' : 'text-slate-500'}`}>
                      {dayName}
                    </span>
                    <span
                      className={`text-[9px] font-mono mt-0.5 leading-none ${
                        isSel ? 'text-white font-bold' : recCount > 0 ? 'text-emerald-700 font-semibold' : 'text-slate-400'
                      }`}
                    >
                      {recCount}/{activeEmployees.length}
                    </span>
                  </button>
                );
              })}
            </div>
          </div>

          {/* 2. Thiết lập chấm công, ca, OT và ăn ca */}
          <div className="border border-slate-200 rounded-xl p-4 bg-slate-50/50 space-y-4">
            <div className="flex items-center justify-between flex-wrap gap-2">
              <span className="font-bold text-slate-800">
                2. Thiết Lập Dữ Liệu Áp Dụng Hàng Loạt Cho Ngày {selectedDay}/{month}/{year}
              </span>
              {(isHolSelected || isSunSelected) && (
                <span className="text-[11px] font-semibold text-amber-800 bg-amber-50 border border-amber-200 px-2.5 py-1 rounded-lg">
                  {isHolSelected
                    ? 'Lưu ý: Đây là Ngày Nghỉ Lễ, Tết (OT mặc định tính hệ số 300%)'
                    : 'Lưu ý: Đây là Chủ Nhật (OT mặc định tính hệ số 200%)'}
                </span>
              )}
            </div>

            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              {/* Ký hiệu công */}
              <div>
                <label className="block font-semibold text-slate-700 mb-1.5">Ký Hiệu Chấm Công</label>
                <select
                  value={symbol}
                  onChange={e => setSymbol(e.target.value as AttendanceSymbol)}
                  className="w-full px-3 py-2 bg-white border border-slate-300 rounded-xl font-semibold text-slate-900 focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                >
                  <option value="X">X — Đi làm đủ ca (1 công)</option>
                  <option value="X/2">X/2 — Đi làm nửa ngày (0.5 công · 4h)</option>
                  <option value="P">P — Nghỉ phép năm (hưởng nguyên lương)</option>
                  <option value="L">L — Nghỉ Lễ, Tết (hưởng nguyên lương)</option>
                  <option value="CT">CT — Đi công tác (1 công)</option>
                  <option value="O">O — Nghỉ ốm hưởng BHXH</option>
                  <option value="TS">TS — Nghỉ thai sản hưởng BHXH</option>
                  <option value="Ro">Ro — Nghỉ không hưởng lương</option>
                  <option value="K">K — Nghỉ tuần / Ngày nghỉ cố định</option>
                  <option value="">(Trống) — Xóa trống chấm công ngày này</option>
                </select>
              </div>

              {/* Ca làm việc */}
              <div>
                <label className="block font-semibold text-slate-700 mb-1.5">Ca Làm Việc</label>
                <select
                  value={shiftChoice}
                  disabled={symbol === ''}
                  onChange={e => setShiftChoice(e.target.value as WorkShift | 'auto_by_position' | 'keep')}
                  className="w-full px-3 py-2 bg-white border border-slate-300 rounded-xl font-semibold text-slate-900 focus:ring-2 focus:ring-emerald-500 focus:outline-none disabled:bg-slate-100 disabled:text-slate-400"
                >
                  {WORK_SHIFTS.map(s => (
                    <option key={s.id} value={s.id}>
                      {s.name} ({s.timeRange} · {s.standardHours}h)
                    </option>
                  ))}
                  <option value="auto_by_position">Mặc định theo chức vụ từng NLĐ (Công nhân: Ca 1 / Khối VP: HC)</option>
                  <option value="keep">Giữ nguyên ca hiện có của từng NLĐ</option>
                </select>
              </div>
            </div>

            {/* Làm thêm giờ (OT) */}
            <div className="pt-3 border-t border-slate-200/80 space-y-3">
              <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                <div className="flex items-center gap-2 font-bold text-slate-800">
                  <Clock className="w-4 h-4 text-orange-600" />
                  <span>Làm Thêm Giờ (OT) Trong Ngày</span>
                </div>
                <div className="flex items-center gap-1 p-1 bg-white border border-slate-200 rounded-lg w-fit">
                  <button
                    type="button"
                    onClick={() => setOtMode('keep')}
                    className={`px-3 py-1 rounded-md text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 ${
                      otMode === 'keep' ? 'bg-slate-900 text-white' : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Giữ nguyên OT cũ
                  </button>
                  <button
                    type="button"
                    onClick={() => setOtMode('set')}
                    className={`px-3 py-1 rounded-md text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 ${
                      otMode === 'set' ? 'bg-orange-600 text-white' : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Chấm OT hàng loạt
                  </button>
                  <button
                    type="button"
                    onClick={() => setOtMode('clear')}
                    className={`px-3 py-1 rounded-md text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 ${
                      otMode === 'clear' ? 'bg-rose-600 text-white' : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Xóa OT ngày này
                  </button>
                </div>
              </div>

              {otMode === 'set' && (
                <div className="p-3.5 bg-white border border-orange-200 rounded-xl space-y-3">
                  <div className="flex items-center gap-1.5 flex-wrap">
                    <span className="text-[11px] font-semibold text-slate-600">Gợi ý nhanh:</span>
                    {[1.5, 2, 3, 4].map(h => (
                      <button
                        key={h}
                        type="button"
                        onClick={() => handleQuickSuggestedOt(h)}
                        className="px-2.5 py-1 bg-orange-50 hover:bg-orange-100 text-orange-800 border border-orange-200 rounded-lg text-[11px] font-semibold cursor-pointer whitespace-nowrap shrink-0 tabular-nums"
                      >
                        +{h} giờ
                      </button>
                    ))}
                    <span className="ml-auto font-mono font-bold text-orange-700 tabular-nums">
                      Tổng OT: {otHours} giờ
                    </span>
                  </div>

                  <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
                    <div>
                      <label className="block font-semibold text-slate-600 mb-1">Từ giờ</label>
                      <input
                        type="time"
                        value={otStartTime}
                        onChange={e => handleOtTimeUpdate(e.target.value, otEndTime)}
                        className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-slate-900"
                      />
                    </div>
                    <div>
                      <label className="block font-semibold text-slate-600 mb-1">Đến giờ</label>
                      <input
                        type="time"
                        value={otEndTime}
                        onChange={e => handleOtTimeUpdate(otStartTime, e.target.value)}
                        className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-slate-900"
                      />
                    </div>
                    <div>
                      <label className="block font-semibold text-slate-600 mb-1">Loại ngày OT</label>
                      <select
                        value={otType}
                        onChange={e => setOtType(e.target.value as 'normal' | 'weekend' | 'holiday')}
                        className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-medium text-slate-800"
                      >
                        <option value="normal">Ngày thường (150%)</option>
                        <option value="weekend">Ngày nghỉ / CN (200%)</option>
                        <option value="holiday">Ngày Lễ, Tết (300%)</option>
                      </select>
                    </div>
                    <div>
                      <label className="block font-semibold text-slate-600 mb-1">Số giờ OT</label>
                      <input
                        type="number"
                        step={0.5}
                        min={0}
                        max={24}
                        value={otHours}
                        onChange={e => setOtHours(Math.max(0, Number(e.target.value)))}
                        className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg font-mono font-bold text-slate-900 text-center tabular-nums"
                      />
                    </div>
                  </div>

                  {isNightTimeOt(otStartTime, otEndTime) && (
                    <div className="p-2 bg-purple-50 border border-purple-200 rounded-lg text-purple-900 flex items-center gap-2 text-[11px]">
                      <Moon className="w-3.5 h-3.5 text-purple-700 shrink-0" />
                      <span>Khung giờ có làm đêm (22:00 – 06:00), được tính thêm phụ cấp làm đêm theo quy định.</span>
                    </div>
                  )}

                  <div>
                    <label className="block font-semibold text-slate-600 mb-1">Nội dung / Lý do tăng ca</label>
                    <input
                      type="text"
                      placeholder="VD: Tăng ca đơn hàng gấp, kiểm kê cuối tháng..."
                      value={otReason}
                      onChange={e => setOtReason(e.target.value)}
                      className="w-full px-3 py-1.5 border border-slate-300 rounded-lg text-xs focus:ring-2 focus:ring-orange-500 focus:outline-none"
                    />
                  </div>
                </div>
              )}
            </div>

            {/* Suất ăn ca */}
            <div className="pt-3 border-t border-slate-200/80 space-y-2.5">
              <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                <div className="flex items-center gap-2 font-bold text-slate-800">
                  <Utensils className="w-4 h-4 text-teal-600" />
                  <span>Suất Ăn Ca Trong Ngày</span>
                </div>
                <div className="flex items-center gap-1 p-1 bg-white border border-slate-200 rounded-lg flex-wrap">
                  <button
                    type="button"
                    onClick={() => setMealMode('by_registration')}
                    className={`px-2.5 py-1 rounded-md text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 ${
                      mealMode === 'by_registration' ? 'bg-teal-600 text-white' : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Theo ĐK tháng từng NV
                  </button>
                  <button
                    type="button"
                    onClick={() => setMealMode('keep')}
                    className={`px-2.5 py-1 rounded-md text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 ${
                      mealMode === 'keep' ? 'bg-slate-900 text-white' : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Giữ nguyên
                  </button>
                  <button
                    type="button"
                    onClick={() => setMealMode('custom')}
                    className={`px-2.5 py-1 rounded-md text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 ${
                      mealMode === 'custom' ? 'bg-emerald-600 text-white' : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Chọn bữa cụ thể
                  </button>
                  <button
                    type="button"
                    onClick={() => setMealMode('clear')}
                    className={`px-2.5 py-1 rounded-md text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 ${
                      mealMode === 'clear' ? 'bg-rose-600 text-white' : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Không ăn ca
                  </button>
                </div>
              </div>

              {mealMode === 'custom' && (
                <div className="flex items-center gap-4 p-2.5 bg-white border border-teal-200 rounded-xl flex-wrap">
                  <label className="flex items-center gap-2 cursor-pointer font-semibold text-slate-800">
                    <input
                      type="checkbox"
                      checked={customLunch}
                      onChange={e => setCustomLunch(e.target.checked)}
                      className="w-4 h-4 text-teal-600 rounded"
                    />
                    <span>Bữa Trưa</span>
                  </label>
                  <label className="flex items-center gap-2 cursor-pointer font-semibold text-slate-800">
                    <input
                      type="checkbox"
                      checked={customAfternoon}
                      onChange={e => setCustomAfternoon(e.target.checked)}
                      className="w-4 h-4 text-teal-600 rounded"
                    />
                    <span>Bữa Chiều</span>
                  </label>
                  <label className="flex items-center gap-2 cursor-pointer font-semibold text-slate-800">
                    <input
                      type="checkbox"
                      checked={customDinner}
                      onChange={e => setCustomDinner(e.target.checked)}
                      className="w-4 h-4 text-teal-600 rounded"
                    />
                    <span>Bữa Tối</span>
                  </label>
                </div>
              )}
            </div>
          </div>

          {/* 3. Danh sách chọn người lao động */}
          <div className="space-y-2.5">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
              <div className="font-bold text-slate-800">
                3. Chọn Người Lao Động Áp Dụng ({selectedEmpIds.size}/{activeEmployees.length} người đã chọn)
              </div>
              <div className="flex items-center gap-1.5 flex-wrap">
                <button
                  type="button"
                  onClick={toggleSelectAllFiltered}
                  className="px-2.5 py-1 bg-slate-100 hover:bg-slate-200 text-slate-800 font-semibold rounded-lg cursor-pointer whitespace-nowrap shrink-0"
                >
                  {allFilteredSelected ? 'Bỏ chọn danh sách lọc' : `Chọn tất cả đang lọc (${filteredEmployees.length})`}
                </button>
                <button
                  type="button"
                  onClick={handleSelectOnlyUnrecorded}
                  className="px-2.5 py-1 bg-amber-50 hover:bg-amber-100 text-amber-900 border border-amber-200 font-semibold rounded-lg cursor-pointer whitespace-nowrap shrink-0"
                >
                  Chỉ chọn người chưa chấm ngày {selectedDay}
                </button>
                <button
                  type="button"
                  onClick={() => setSelectedEmpIds(new Set())}
                  className="px-2.5 py-1 bg-white hover:bg-slate-100 text-slate-600 border border-slate-300 font-semibold rounded-lg cursor-pointer whitespace-nowrap shrink-0"
                >
                  Bỏ chọn hết
                </button>
              </div>
            </div>

            {/* Filters for employee picker */}
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
              <div className="relative">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-2.5" />
                <input
                  type="text"
                  placeholder="Tìm mã NV, họ tên, CCCD..."
                  value={searchQuery}
                  onChange={e => setSearchQuery(e.target.value)}
                  className="w-full pl-8 pr-3 py-1.5 border border-slate-300 rounded-lg text-xs focus:ring-2 focus:ring-emerald-500 focus:outline-none"
                />
              </div>

              <select
                value={deptFilter}
                onChange={e => setDeptFilter(e.target.value)}
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg text-xs bg-white"
              >
                <option value="all">Tất cả phòng ban</option>
                {buildDepartmentHierarchy(settings.departments).map(item => (
                  <option key={item.department.id} value={item.department.id}>
                    {getDepartmentOptionLabel(item)}
                  </option>
                ))}
              </select>

              <select
                value={statusFilter}
                onChange={e => setStatusFilter(e.target.value as StatusFilter)}
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg text-xs bg-white"
              >
                <option value="all">Tất cả trạng thái ngày {selectedDay}</option>
                <option value="unrecorded">Chưa chấm ngày {selectedDay}</option>
                <option value="recorded">Đã chấm ngày {selectedDay}</option>
                <option value="has_ot">Đã có OT ngày {selectedDay}</option>
              </select>
            </div>

            {/* Employee Selection Table */}
            <div className="border border-slate-200 rounded-xl overflow-hidden bg-white">
              <div className="max-h-64 overflow-y-auto">
                <table className="w-full text-left text-xs">
                  <thead className="bg-slate-50 text-slate-700 font-semibold border-b border-slate-200 sticky top-0 z-10">
                    <tr>
                      <th className="px-3 py-2.5 w-10 text-center">
                        <input
                          type="checkbox"
                          checked={allFilteredSelected}
                          onChange={toggleSelectAllFiltered}
                          className="w-4 h-4 text-emerald-600 rounded cursor-pointer"
                        />
                      </th>
                      <th className="px-3 py-2.5">Mã NV</th>
                      <th className="px-3 py-2.5">Họ và Tên</th>
                      <th className="px-3 py-2.5">Phòng Ban</th>
                      <th className="px-3 py-2.5">Hiện Trạng Ngày {selectedDay}/{month}</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {filteredEmployees.length === 0 ? (
                      <tr>
                        <td colSpan={5} className="px-4 py-8 text-center text-slate-400">
                          Không có người lao động nào phù hợp với điều kiện lọc.
                        </td>
                      </tr>
                    ) : (
                      filteredEmployees.map(emp => {
                        const checked = selectedEmpIds.has(emp.id);
                        const eff = getEffectiveWorkRecordForMonth(emp, year, month);
                        const deptName = depMap.get(eff.departmentId || emp.departmentId) || '—';
                        const dayRec = empTimekeepingMap.get(emp.id)?.days?.[selectedDay];
                        const curOt =
                          (dayRec?.otNormalHours || 0) +
                          (dayRec?.otWeekendHours || 0) +
                          (dayRec?.otHolidayHours || 0);
                        const shiftName = dayRec?.shift ? getShiftInfo(dayRec.shift).shortName : '';
                        const meals = [];
                        if (dayRec?.mealLunch) meals.push('Trưa');
                        if (dayRec?.mealAfternoon) meals.push('Chiều');
                        if (dayRec?.mealDinner) meals.push('Tối');

                        return (
                          <tr
                            key={emp.id}
                            onClick={() => toggleEmployee(emp.id)}
                            className={`cursor-pointer transition-colors ${
                              checked ? 'bg-emerald-50/40 hover:bg-emerald-50/70' : 'hover:bg-slate-50'
                            }`}
                          >
                            <td className="px-3 py-2 text-center" onClick={e => e.stopPropagation()}>
                              <input
                                type="checkbox"
                                checked={checked}
                                onChange={() => toggleEmployee(emp.id)}
                                className="w-4 h-4 text-emerald-600 rounded cursor-pointer"
                              />
                            </td>
                            <td className="px-3 py-2 font-mono font-semibold text-slate-700 whitespace-nowrap">
                              {emp.employeeCode}
                            </td>
                            <td className="px-3 py-2 font-semibold text-slate-900 whitespace-nowrap">
                              {emp.fullName}
                            </td>
                            <td className="px-3 py-2 text-slate-600 whitespace-nowrap">{deptName}</td>
                            <td className="px-3 py-2 text-slate-700 tabular-nums">
                              {dayRec?.symbol || curOt > 0 ? (
                                <div className="flex items-center gap-2 flex-wrap font-mono text-[11px]">
                                  <span className="font-bold text-emerald-800">{dayRec?.symbol || '—'}</span>
                                  {shiftName && <span className="text-slate-500">· {shiftName}</span>}
                                  {curOt > 0 && (
                                    <span className="text-orange-700 font-bold">· OT +{curOt}h</span>
                                  )}
                                  {meals.length > 0 && (
                                    <span className="text-teal-700">· Ăn: {meals.join(', ')}</span>
                                  )}
                                </div>
                              ) : (
                                <span className="text-slate-400">Chưa chấm</span>
                              )}
                            </td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          </div>

          {inlineError && (
            <div className="p-3 bg-rose-50 border border-rose-200 rounded-xl text-rose-800 flex items-center gap-2">
              <AlertCircle className="w-4 h-4 text-rose-600 shrink-0" />
              <span className="font-medium">{inlineError}</span>
            </div>
          )}

          {inlineToast && (
            <div className="p-3 bg-emerald-50 border border-emerald-200 rounded-xl text-emerald-900 flex items-center gap-2">
              <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
              <span className="font-medium">{inlineToast}</span>
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-5 py-3.5 border-t border-slate-200 bg-slate-50 flex flex-col sm:flex-row items-stretch sm:items-center justify-between gap-2.5 shrink-0">
          <div className="text-[11px] text-slate-500">
            Dữ liệu chấm công &amp; OT được cập nhật trực tiếp vào bảng công và đồng bộ tự động tính lương.
          </div>

          <div className="flex items-center justify-end gap-2 flex-wrap">
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-2 bg-white hover:bg-slate-100 text-slate-700 border border-slate-300 font-semibold rounded-xl cursor-pointer whitespace-nowrap shrink-0"
            >
              Đóng
            </button>

            {selectedDay < daysInMonth && (
              <button
                type="button"
                onClick={() => applyBatchForSelectedDay(true, false)}
                disabled={selectedEmpIds.size === 0}
                className="px-4 py-2 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 border border-emerald-300 font-bold rounded-xl cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed whitespace-nowrap shrink-0 tabular-nums"
              >
                Lưu &amp; Sang Ngày {selectedDay + 1}/{month}
              </button>
            )}

            <button
              type="button"
              onClick={() => applyBatchForSelectedDay(false, true)}
              disabled={selectedEmpIds.size === 0}
              className="px-5 py-2 bg-emerald-600 hover:bg-emerald-700 text-white font-bold rounded-xl shadow-xs flex items-center justify-center gap-1.5 cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed whitespace-nowrap shrink-0 tabular-nums"
            >
              <CalendarCheck className="w-4 h-4" />
              <span>Áp Dụng Ngày {selectedDay}/{month} ({selectedEmpIds.size} NLĐ)</span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
