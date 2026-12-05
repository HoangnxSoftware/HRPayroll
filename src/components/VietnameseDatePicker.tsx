import React, { useMemo, useState, useEffect } from 'react';
import {
  ChevronLeft,
  ChevronRight,
  Calendar as CalendarIcon,
  Sparkles,
  CheckCircle2,
  Moon,
  Sun,
  Info,
  X
} from 'lucide-react';
import {
  convertSolar2Lunar,
  formatLunarFull,
  formatLunarShort,
  getDayCanChi,
  getLunarMonthName,
  getMonthCanChi,
  getSolar2LunarFromIso,
  getVietnameseEventsForDate,
  getVietnameseEventsInSolarMonth,
  getWeekdayVN,
  getYearCanChi,
  parseIsoDate,
  toIsoDate,
  VietnameseEventInfo
} from '../utils/vietnameseLunarCalendar';

interface VietnameseDatePickerProps {
  selectedDate: string; // YYYY-MM-DD
  onSelectDate: (isoDate: string, suggestedEvent?: VietnameseEventInfo | null) => void;
  existingHolidayDates?: Set<string>;
  onFillEventName?: (name: string, isPaid?: boolean) => void;
  onClose?: () => void;
}

const WEEKDAY_HEADERS = ['T2', 'T3', 'T4', 'T5', 'T6', 'T7', 'CN'];

export const VietnameseDatePicker: React.FC<VietnameseDatePickerProps> = ({
  selectedDate,
  onSelectDate,
  existingHolidayDates,
  onFillEventName,
  onClose
}) => {
  const initialParsed = parseIsoDate(selectedDate);
  const [viewYear, setViewYear] = useState<number>(initialParsed?.yy || new Date().getFullYear());
  const [viewMonth, setViewMonth] = useState<number>(initialParsed?.mm || new Date().getMonth() + 1);
  const [hoveredDate, setHoveredDate] = useState<string | null>(null);

  useEffect(() => {
    const p = parseIsoDate(selectedDate);
    if (p) {
      setViewYear(p.yy);
      setViewMonth(p.mm);
    }
  }, [selectedDate]);

  const handlePrevMonth = () => {
    if (viewMonth === 1) {
      setViewMonth(12);
      setViewYear(y => y - 1);
    } else {
      setViewMonth(m => m - 1);
    }
  };

  const handleNextMonth = () => {
    if (viewMonth === 12) {
      setViewMonth(1);
      setViewYear(y => y + 1);
    } else {
      setViewMonth(m => m + 1);
    }
  };

  const handleGoToday = () => {
    const now = new Date();
    const y = now.getFullYear();
    const m = now.getMonth() + 1;
    const d = now.getDate();
    const iso = toIsoDate(d, m, y);
    setViewYear(y);
    setViewMonth(m);
    const events = getVietnameseEventsForDate(iso);
    onSelectDate(iso, events[0] || null);
  };

  const calendarCells = useMemo(() => {
    const firstDayOfMonth = new Date(viewYear, viewMonth - 1, 1);
    const daysInMonth = new Date(viewYear, viewMonth, 0).getDate();
    // Chuyển Chủ nhật (0) -> 6, Thứ 2 (1) -> 0 ...
    const leadingEmpty = (firstDayOfMonth.getDay() + 6) % 7;
    const totalCells = Math.ceil((leadingEmpty + daysInMonth) / 7) * 7;

    const cells: Array<{
      isoDate: string;
      day: number;
      inCurrentMonth: boolean;
      dayOfWeek: number;
      lunar: ReturnType<typeof convertSolar2Lunar>;
      events: VietnameseEventInfo[];
    }> = [];

    for (let i = 0; i < totalCells; i++) {
      const offset = i - leadingEmpty;
      const cellDate = new Date(viewYear, viewMonth - 1, 1 + offset);
      const yy = cellDate.getFullYear();
      const mm = cellDate.getMonth() + 1;
      const dd = cellDate.getDate();
      const isoDate = toIsoDate(dd, mm, yy);
      const lunar = convertSolar2Lunar(dd, mm, yy, 7);
      const events = getVietnameseEventsForDate(isoDate);

      cells.push({
        isoDate,
        day: dd,
        inCurrentMonth: mm === viewMonth && yy === viewYear,
        dayOfWeek: cellDate.getDay(),
        lunar,
        events
      });
    }

    return cells;
  }, [viewYear, viewMonth]);

  const monthEvents = useMemo(
    () => getVietnameseEventsInSolarMonth(viewYear, viewMonth),
    [viewYear, viewMonth]
  );

  // Dải tháng Âm lịch tương ứng trong tháng Dương lịch đang xem
  const lunarMonthSpanText = useMemo(() => {
    const firstLunar = convertSolar2Lunar(1, viewMonth, viewYear, 7);
    const daysInMonth = new Date(viewYear, viewMonth, 0).getDate();
    const lastLunar = convertSolar2Lunar(daysInMonth, viewMonth, viewYear, 7);
    const firstStr = `${getLunarMonthName(firstLunar.month, firstLunar.leap)} (${getYearCanChi(firstLunar.year)})`;
    if (firstLunar.month === lastLunar.month && firstLunar.leap === lastLunar.leap && firstLunar.year === lastLunar.year) {
      return firstStr;
    }
    const secondStr =
      firstLunar.year === lastLunar.year
        ? getLunarMonthName(lastLunar.month, lastLunar.leap)
        : `${getLunarMonthName(lastLunar.month, lastLunar.leap)} (${getYearCanChi(lastLunar.year)})`;
    return `${firstStr} → ${secondStr}`;
  }, [viewYear, viewMonth]);

  const activeDate = hoveredDate || selectedDate;
  const activeParsed = parseIsoDate(activeDate);
  const activeLunar = getSolar2LunarFromIso(activeDate);
  const activeWeekday = getWeekdayVN(activeDate);
  const activeEvents = getVietnameseEventsForDate(activeDate);

  const todayIso = useMemo(() => {
    const now = new Date();
    return toIsoDate(now.getDate(), now.getMonth() + 1, now.getFullYear());
  }, []);

  const yearsRange = useMemo(() => {
    const arr: number[] = [];
    for (let y = 2020; y <= 2035; y++) arr.push(y);
    if (!arr.includes(viewYear)) {
      arr.push(viewYear);
      arr.sort((a, b) => a - b);
    }
    return arr;
  }, [viewYear]);

  return (
    <div className="bg-white border border-emerald-200 rounded-2xl shadow-lg overflow-hidden animate-in fade-in duration-150">
      {/* Header bar */}
      <div className="px-4 py-3 bg-gradient-to-r from-emerald-700 to-teal-700 text-white flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2">
          <CalendarIcon className="w-4 h-4 text-emerald-200 shrink-0" />
          <div>
            <div className="font-bold text-xs sm:text-sm">Bộ Chọn Ngày Lịch Âm - Dương & Sự Kiện Việt Nam</div>
            <div className="text-[11px] text-emerald-100 flex items-center gap-1.5">
              <Moon className="w-3 h-3 shrink-0" />
              <span>{lunarMonthSpanText}</span>
            </div>
          </div>
        </div>

        <div className="flex items-center gap-1.5 flex-wrap">
          <button
            type="button"
            onClick={handlePrevMonth}
            className="p-1.5 rounded-lg bg-white/15 hover:bg-white/25 transition-colors cursor-pointer"
            title="Tháng trước"
          >
            <ChevronLeft className="w-4 h-4" />
          </button>

          <select
            value={viewMonth}
            onChange={e => setViewMonth(Number(e.target.value))}
            className="px-2 py-1 rounded-lg bg-white text-slate-900 font-bold text-xs cursor-pointer focus:outline-none"
          >
            {Array.from({ length: 12 }, (_, i) => i + 1).map(m => (
              <option key={m} value={m}>
                Tháng {m}
              </option>
            ))}
          </select>

          <select
            value={viewYear}
            onChange={e => setViewYear(Number(e.target.value))}
            className="px-2 py-1 rounded-lg bg-white text-slate-900 font-bold text-xs cursor-pointer focus:outline-none"
          >
            {yearsRange.map(y => (
              <option key={y} value={y}>
                Năm {y}
              </option>
            ))}
          </select>

          <button
            type="button"
            onClick={handleNextMonth}
            className="p-1.5 rounded-lg bg-white/15 hover:bg-white/25 transition-colors cursor-pointer"
            title="Tháng sau"
          >
            <ChevronRight className="w-4 h-4" />
          </button>

          <button
            type="button"
            onClick={handleGoToday}
            className="px-2.5 py-1 rounded-lg bg-amber-400 hover:bg-amber-300 text-slate-900 font-bold text-[11px] transition-colors cursor-pointer ml-1"
          >
            Hôm nay
          </button>

          {onClose && (
            <button
              type="button"
              onClick={onClose}
              className="p-1.5 rounded-lg bg-white/15 hover:bg-white/25 transition-colors cursor-pointer ml-1"
              title="Thu gọn lịch"
            >
              <X className="w-4 h-4" />
            </button>
          )}
        </div>
      </div>

      {/* Main content: Calendar grid + Event inspector */}
      <div className="grid grid-cols-1 lg:grid-cols-12 divide-y lg:divide-y-0 lg:divide-x divide-slate-200">
        {/* Left: Month grid */}
        <div className="lg:col-span-7 p-3.5">
          <div className="grid grid-cols-7 gap-1 mb-1.5">
            {WEEKDAY_HEADERS.map((wd, idx) => (
              <div
                key={wd}
                className={`text-center py-1 text-[11px] font-bold uppercase ${
                  idx === 6 ? 'text-rose-600' : idx === 5 ? 'text-blue-600' : 'text-slate-500'
                }`}
              >
                {wd}
              </div>
            ))}
          </div>

          <div className="grid grid-cols-7 gap-1">
            {calendarCells.map(cell => {
              const isSelected = cell.isoDate === selectedDate;
              const isToday = cell.isoDate === todayIso;
              const isExistingHoliday = existingHolidayDates?.has(cell.isoDate);
              const hasStatutory = cell.events.some(ev => ev.category === 'statutory');
              const hasOtherEvent = cell.events.length > 0 && !hasStatutory;
              const isLunarSpecial = cell.lunar.day === 1 || cell.lunar.day === 15;
              const lunarText =
                cell.lunar.day === 1 || cell.lunar.leap
                  ? `${cell.lunar.day}/${cell.lunar.month}${cell.lunar.leap ? 'N' : ''}`
                  : String(cell.lunar.day);

              return (
                <button
                  key={cell.isoDate}
                  type="button"
                  onMouseEnter={() => setHoveredDate(cell.isoDate)}
                  onMouseLeave={() => setHoveredDate(null)}
                  onClick={() => {
                    onSelectDate(cell.isoDate, cell.events[0] || null);
                    if (!cell.inCurrentMonth) {
                      const p = parseIsoDate(cell.isoDate);
                      if (p) {
                        setViewYear(p.yy);
                        setViewMonth(p.mm);
                      }
                    }
                  }}
                  title={
                    cell.events.length > 0
                      ? `${cell.isoDate} (${formatLunarShort(cell.lunar)} ÂL): ${cell.events.map(e => e.title).join(' • ')}`
                      : `${cell.isoDate} (${formatLunarShort(cell.lunar)} ÂL)`
                  }
                  className={`relative min-h-[54px] p-1.5 rounded-xl border text-left transition-all cursor-pointer flex flex-col justify-between ${
                    isSelected
                      ? 'bg-emerald-600 border-emerald-700 text-white shadow-sm ring-2 ring-emerald-300'
                      : hasStatutory && cell.inCurrentMonth
                      ? 'bg-rose-50/90 border-rose-200 hover:bg-rose-100/80'
                      : hasOtherEvent && cell.inCurrentMonth
                      ? 'bg-amber-50/80 border-amber-200 hover:bg-amber-100/70'
                      : isToday
                      ? 'bg-blue-50 border-blue-300 hover:bg-blue-100/70'
                      : cell.inCurrentMonth
                      ? 'bg-white border-slate-200/80 hover:bg-slate-50 hover:border-emerald-300'
                      : 'bg-slate-50/60 border-slate-100 text-slate-400 hover:bg-slate-100/70'
                  }`}
                >
                  <div className="flex items-start justify-between gap-1">
                    <span
                      className={`text-xs font-black leading-none ${
                        isSelected
                          ? 'text-white'
                          : !cell.inCurrentMonth
                          ? 'text-slate-400'
                          : hasStatutory || cell.dayOfWeek === 0
                          ? 'text-rose-600'
                          : cell.dayOfWeek === 6
                          ? 'text-blue-600'
                          : 'text-slate-800'
                      }`}
                    >
                      {cell.day}
                    </span>

                    <div className="flex items-center gap-0.5">
                      {isExistingHoliday && (
                        <span
                          className={`w-2 h-2 rounded-full ${isSelected ? 'bg-white' : 'bg-emerald-500'}`}
                          title="Đã có trong danh sách ngày nghỉ lễ"
                        />
                      )}
                      {cell.events.length > 0 && (
                        <span
                          className={`w-2 h-2 rounded-full ${
                            isSelected
                              ? 'bg-amber-300'
                              : hasStatutory
                              ? 'bg-rose-500'
                              : 'bg-amber-500'
                          }`}
                        />
                      )}
                    </div>
                  </div>

                  <div className="flex items-end justify-between gap-1 mt-1">
                    <span
                      className={`text-[10px] font-mono leading-none ${
                        isSelected
                          ? 'text-emerald-100 font-bold'
                          : !cell.inCurrentMonth
                          ? 'text-slate-400'
                          : isLunarSpecial || hasStatutory
                          ? 'text-rose-600 font-bold'
                          : 'text-slate-500'
                      }`}
                    >
                      {lunarText}
                    </span>
                  </div>
                </button>
              );
            })}
          </div>

          {/* Legend */}
          <div className="mt-3 pt-2.5 border-t border-slate-100 flex flex-wrap items-center gap-x-4 gap-y-1.5 text-[11px] text-slate-600">
            <span className="inline-flex items-center gap-1.5">
              <span className="w-2.5 h-2.5 rounded-full bg-rose-500" />
              <span>Nghỉ lễ Luật Lao động</span>
            </span>
            <span className="inline-flex items-center gap-1.5">
              <span className="w-2.5 h-2.5 rounded-full bg-amber-500" />
              <span>Sự kiện / Lễ truyền thống VN</span>
            </span>
            <span className="inline-flex items-center gap-1.5">
              <span className="w-2.5 h-2.5 rounded-full bg-emerald-500" />
              <span>Đã lưu trong danh sách nghỉ lễ</span>
            </span>
          </div>
        </div>

        {/* Right: Selected date detail + Vietnamese events in month */}
        <div className="lg:col-span-5 p-3.5 bg-slate-50/60 flex flex-col gap-3">
          {/* Selected / Hovered Day Details */}
          <div className="p-3 bg-white rounded-xl border border-slate-200 space-y-2">
            <div className="flex items-center justify-between gap-2">
              <span className="text-[11px] font-bold uppercase tracking-wider text-slate-500 flex items-center gap-1">
                <Sun className="w-3.5 h-3.5 text-amber-500" />
                <span>{hoveredDate ? 'Xem nhanh ngày' : 'Ngày đang chọn'}</span>
              </span>
              {existingHolidayDates?.has(activeDate) && (
                <span className="px-2 py-0.5 bg-emerald-100 text-emerald-800 rounded text-[10px] font-bold inline-flex items-center gap-1">
                  <CheckCircle2 className="w-3 h-3" />
                  Đã lưu
                </span>
              )}
            </div>

            {activeParsed && activeLunar ? (
              <div className="space-y-1">
                <div className="text-sm font-black text-slate-900">
                  {activeWeekday.label}, {String(activeParsed.dd).padStart(2, '0')}/
                  {String(activeParsed.mm).padStart(2, '0')}/{activeParsed.yy}
                </div>
                <div className="text-xs font-semibold text-emerald-800 bg-emerald-50 border border-emerald-200 rounded-lg px-2.5 py-1.5 flex items-start gap-1.5">
                  <Moon className="w-3.5 h-3.5 text-emerald-600 shrink-0 mt-0.5" />
                  <div>
                    <div>{formatLunarFull(activeLunar)}</div>
                    <div className="text-[11px] font-normal text-emerald-700 mt-0.5">
                      Ngày {getDayCanChi(activeLunar.jd)} • Tháng {getMonthCanChi(activeLunar.month, activeLunar.year)} • Năm {getYearCanChi(activeLunar.year)}
                    </div>
                  </div>
                </div>
              </div>
            ) : (
              <div className="text-xs text-slate-400">Chọn một ngày trên lịch để xem chi tiết Âm lịch và sự kiện.</div>
            )}

            {/* Events for this day */}
            <div className="pt-1 space-y-1.5">
              <span className="text-[11px] font-bold text-slate-700 block">Ghi chú sự kiện Việt Nam:</span>
              {activeEvents.length === 0 ? (
                <div className="text-[11px] text-slate-400 italic">
                  Không có ngày lễ hoặc sự kiện đặc biệt nào trong danh mục vào ngày này.
                </div>
              ) : (
                activeEvents.map((ev, idx) => (
                  <div
                    key={`${ev.title}-${idx}`}
                    className={`p-2 rounded-lg border text-xs space-y-1 ${
                      ev.category === 'statutory'
                        ? 'bg-rose-50 border-rose-200 text-rose-950'
                        : 'bg-amber-50 border-amber-200 text-amber-950'
                    }`}
                  >
                    <div className="flex items-start justify-between gap-2">
                      <span className="font-bold">{ev.title}</span>
                      <span
                        className={`px-1.5 py-0.5 rounded text-[10px] font-bold shrink-0 ${
                          ev.category === 'statutory'
                            ? 'bg-rose-200/80 text-rose-900'
                            : ev.category === 'traditional'
                            ? 'bg-amber-200/80 text-amber-900'
                            : 'bg-indigo-100 text-indigo-800'
                        }`}
                      >
                        {ev.category === 'statutory'
                          ? 'Nghỉ lễ Luật LĐ'
                          : ev.category === 'traditional'
                          ? 'Âm lịch / Truyền thống'
                          : 'Kỷ niệm VN'}
                      </span>
                    </div>
                    <p className="text-[11px] opacity-85 leading-snug">{ev.description}</p>
                    {onFillEventName && !hoveredDate && (
                      <button
                        type="button"
                        onClick={() => onFillEventName(ev.title, ev.defaultPaid ?? true)}
                        className="mt-1 inline-flex items-center gap-1 px-2 py-1 bg-white hover:bg-emerald-50 text-emerald-800 border border-emerald-300 rounded-md font-bold text-[11px] cursor-pointer transition-colors"
                      >
                        <Sparkles className="w-3 h-3 text-emerald-600" />
                        <span>Điền tên ngày nghỉ này</span>
                      </button>
                    )}
                  </div>
                ))
              )}
            </div>
          </div>

          {/* All Vietnamese Events in currently viewed solar month */}
          <div className="p-3 bg-white rounded-xl border border-slate-200 flex-1 flex flex-col min-h-[160px]">
            <div className="flex items-center justify-between gap-2 mb-2">
              <span className="text-[11px] font-bold uppercase tracking-wider text-slate-700 flex items-center gap-1">
                <Info className="w-3.5 h-3.5 text-emerald-600" />
                <span>Sự kiện Việt Nam trong Tháng {viewMonth}/{viewYear}</span>
              </span>
              <span className="text-[10px] font-mono font-bold px-1.5 py-0.5 bg-slate-100 text-slate-600 rounded">
                {monthEvents.length} ngày
              </span>
            </div>

            {monthEvents.length === 0 ? (
              <div className="text-[11px] text-slate-400 italic py-4 text-center">
                Tháng {viewMonth}/{viewYear} không có ngày lễ/sự kiện nổi bật trong danh mục.
              </div>
            ) : (
              <div className="space-y-1.5 max-h-56 overflow-y-auto pr-1">
                {monthEvents.map(item => {
                  const isSel = item.isoDate === selectedDate;
                  const primaryEv = item.events[0];
                  const isStat = item.events.some(e => e.category === 'statutory');
                  return (
                    <button
                      key={item.isoDate}
                      type="button"
                      onClick={() => {
                        onSelectDate(item.isoDate, primaryEv || null);
                        if (onFillEventName && primaryEv) {
                          onFillEventName(primaryEv.title, primaryEv.defaultPaid ?? true);
                        }
                      }}
                      className={`w-full text-left p-2 rounded-lg border transition-colors cursor-pointer flex items-start justify-between gap-2 ${
                        isSel
                          ? 'bg-emerald-50 border-emerald-400'
                          : 'bg-slate-50/70 border-slate-200/80 hover:bg-emerald-50/60 hover:border-emerald-300'
                      }`}
                    >
                      <div className="min-w-0">
                        <div className="flex items-center gap-1.5 flex-wrap">
                          <span className="font-mono font-bold text-[11px] text-slate-900">
                            {String(item.day).padStart(2, '0')}/{String(viewMonth).padStart(2, '0')}
                          </span>
                          <span className="text-[10px] font-mono px-1.5 py-0.2 bg-white border border-slate-200 rounded text-emerald-700 font-semibold">
                            {formatLunarShort(item.lunar)} ÂL
                          </span>
                          {isStat && (
                            <span className="text-[9px] font-bold px-1.5 py-0.2 bg-rose-100 text-rose-800 rounded">
                              Nghỉ lễ LĐ
                            </span>
                          )}
                        </div>
                        <div className="text-xs font-semibold text-slate-800 mt-0.5">
                          {item.events.map(e => e.title).join(' • ')}
                        </div>
                      </div>
                      <span className="text-[10px] font-bold text-emerald-700 shrink-0 mt-0.5">
                        Chọn
                      </span>
                    </button>
                  );
                })}
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
