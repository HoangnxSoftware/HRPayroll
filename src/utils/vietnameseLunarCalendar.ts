/**
 * Thuật toán Lịch Âm - Dương Việt Nam (múi giờ UTC+7)
 * Dựa theo công trình tính lịch thiên văn của Hồ Ngọc Đức / Jean Meeus.
 */

export interface LunarDateInfo {
  day: number;
  month: number;
  year: number;
  leap: boolean;
  jd: number;
}

export interface VietnameseEventInfo {
  title: string;
  category: 'statutory' | 'traditional' | 'commemorative';
  calendarType: 'solar' | 'lunar';
  description: string;
  defaultPaid?: boolean;
}

export interface SuggestedHolidayItem {
  id: string;
  date: string; // YYYY-MM-DD
  name: string;
  lunarLabel: string;
  weekdayLabel: string;
  isWeekend: boolean;
  isStatutory: boolean;
  isPaid: boolean;
  group: 'tet_duong' | 'tet_nguyen_dan' | 'gio_to' | '30_4_1_5' | 'quoc_khanh' | 'other_vn';
  note: string;
}

const PI = Math.PI;

function INT(d: number): number {
  return Math.floor(d);
}

/**
 * Đổi ngày Dương lịch (dd/mm/yyyy) sang Số ngày Julius (Julian Day Number)
 */
export function jdFromDate(dd: number, mm: number, yy: number): number {
  const a = INT((14 - mm) / 12);
  const y = yy + 4800 - a;
  const m = mm + 12 * a - 3;
  let jd = dd + INT((153 * m + 2) / 5) + 365 * y + INT(y / 4) - INT(y / 100) + INT(y / 400) - 32045;
  if (jd < 2299161) {
    jd = dd + INT((153 * m + 2) / 5) + 365 * y + INT(y / 4) - 32083;
  }
  return jd;
}

/**
 * Đổi Số ngày Julius sang ngày Dương lịch [dd, mm, yyyy]
 */
export function jdToDate(jd: number): [number, number, number] {
  let a: number;
  let b: number;
  let c: number;
  if (jd > 2299160) {
    a = jd + 32044;
    b = INT((4 * a + 3) / 146097);
    c = a - INT((b * 146097) / 4);
  } else {
    b = 0;
    c = jd + 32082;
  }
  const d = INT((4 * c + 3) / 1461);
  const e = c - INT((1461 * d) / 4);
  const m = INT((5 * e + 2) / 153);
  const day = e - INT((153 * m + 2) / 5) + 1;
  const month = m + 3 - 12 * INT(m / 10);
  const year = b * 100 + d - 4800 + INT(m / 10);
  return [day, month, year];
}

/**
 * Tính ngày Sóc (New Moon) thứ k kể từ 1/1/1900 theo múi giờ timeZone (Việt Nam = 7)
 */
function getNewMoonDay(k: number, timeZone: number): number {
  const T = k / 1236.85;
  const T2 = T * T;
  const T3 = T2 * T;
  const dr = PI / 180;
  let Jd1 = 2415020.75933 + 29.53058868 * k + 0.0001178 * T2 - 0.000000155 * T3;
  Jd1 = Jd1 + 0.00033 * Math.sin((166.56 + 132.87 * T - 0.009173 * T2) * dr);
  const M = 359.2242 + 29.10535608 * k - 0.0000333 * T2 - 0.00000347 * T3;
  const Mpr = 306.0253 + 385.81691806 * k + 0.0107306 * T2 + 0.00001236 * T3;
  const F = 21.2964 + 390.67050646 * k - 0.0016528 * T2 - 0.00000239 * T3;
  let C1 = (0.1734 - 0.000393 * T) * Math.sin(M * dr) + 0.0021 * Math.sin(2 * dr * M);
  C1 = C1 - 0.4068 * Math.sin(Mpr * dr) + 0.0161 * Math.sin(dr * 2 * Mpr);
  C1 = C1 - 0.0004 * Math.sin(dr * 3 * Mpr);
  C1 = C1 + 0.0104 * Math.sin(dr * 2 * F) - 0.0051 * Math.sin(dr * (M + Mpr));
  C1 = C1 - 0.0074 * Math.sin(dr * (M - Mpr)) + 0.0004 * Math.sin(dr * (2 * F + M));
  C1 = C1 - 0.0004 * Math.sin(dr * (2 * F - M)) - 0.0006 * Math.sin(dr * (2 * F + Mpr));
  C1 = C1 + 0.001 * Math.sin(dr * (2 * F - Mpr)) + 0.0005 * Math.sin(dr * (2 * Mpr + M));
  let deltat: number;
  if (T < -11) {
    deltat = 0.001 + 0.000839 * T + 0.0002261 * T2 - 0.00000845 * T3 - 0.000000081 * T * T3;
  } else {
    deltat = -0.000278 + 0.000265 * T + 0.000262 * T2;
  }
  const JdNew = Jd1 + C1 - deltat;
  return INT(JdNew + 0.5 + timeZone / 24);
}

/**
 * Tính kinh độ Mặt Trời (0..11 tương ứng 12 Trung khí) tại 0h địa phương
 */
function getSunLongitude(jdn: number, timeZone: number): number {
  const T = (jdn - 2451545.5 - timeZone / 24) / 36525;
  const T2 = T * T;
  const dr = PI / 180;
  const M = 357.5291 + 35999.0503 * T - 0.0001559 * T2 - 0.00000048 * T * T2;
  const L0 = 280.46645 + 36000.76983 * T + 0.0003032 * T2;
  let DL = (1.9146 - 0.004817 * T - 0.000014 * T2) * Math.sin(dr * M);
  DL = DL + (0.019993 - 0.000101 * T) * Math.sin(dr * 2 * M) + 0.00029 * Math.sin(dr * 3 * M);
  let L = L0 + DL;
  L = L * dr;
  L = L - PI * 2 * INT(L / (PI * 2));
  return INT((L / PI) * 6);
}

function getLunarMonth11(yy: number, timeZone: number): number {
  const off = jdFromDate(31, 12, yy) - 2415021;
  const k = INT(off / 29.530588853);
  let nm = getNewMoonDay(k, timeZone);
  const sunLong = getSunLongitude(nm, timeZone);
  if (sunLong >= 9) {
    nm = getNewMoonDay(k - 1, timeZone);
  }
  return nm;
}

function getLeapMonthOffset(a11: number, timeZone: number): number {
  const k = INT((a11 - 2415021.076998695) / 29.530588853 + 0.5);
  let last = 0;
  let i = 1;
  let arc = getSunLongitude(getNewMoonDay(k + i, timeZone), timeZone);
  do {
    last = arc;
    i++;
    arc = getSunLongitude(getNewMoonDay(k + i, timeZone), timeZone);
  } while (arc !== last && i < 14);
  return i - 1;
}

/**
 * Chuyển đổi Dương lịch -> Âm lịch Việt Nam (múi giờ mặc định UTC+7)
 */
export function convertSolar2Lunar(dd: number, mm: number, yy: number, timeZone = 7): LunarDateInfo {
  const dayNumber = jdFromDate(dd, mm, yy);
  const k = INT((dayNumber - 2415021.076998695) / 29.530588853);
  let monthStart = getNewMoonDay(k + 1, timeZone);
  if (monthStart > dayNumber) {
    monthStart = getNewMoonDay(k, timeZone);
  }
  let a11 = getLunarMonth11(yy, timeZone);
  let b11 = a11;
  let lunarYear: number;
  if (a11 >= monthStart) {
    lunarYear = yy;
    a11 = getLunarMonth11(yy - 1, timeZone);
  } else {
    lunarYear = yy + 1;
    b11 = getLunarMonth11(yy + 1, timeZone);
  }
  const lunarDay = dayNumber - monthStart + 1;
  const diff = INT((monthStart - a11) / 29);
  let lunarLeap = false;
  let lunarMonth = diff + 11;
  if (b11 - a11 > 365) {
    const leapMonthDiff = getLeapMonthOffset(a11, timeZone);
    if (diff >= leapMonthDiff) {
      lunarMonth = diff + 10;
      if (diff === leapMonthDiff) {
        lunarLeap = true;
      }
    }
  }
  if (lunarMonth > 12) {
    lunarMonth = lunarMonth - 12;
  }
  if (lunarMonth >= 11 && diff < 4) {
    lunarYear -= 1;
  }
  return {
    day: lunarDay,
    month: lunarMonth,
    year: lunarYear,
    leap: lunarLeap,
    jd: dayNumber
  };
}

/**
 * Chuyển đổi Âm lịch Việt Nam -> Dương lịch [dd, mm, yy]
 */
export function convertLunar2Solar(
  lunarDay: number,
  lunarMonth: number,
  lunarYear: number,
  lunarLeap = false,
  timeZone = 7
): [number, number, number] {
  let a11: number;
  let b11: number;
  if (lunarMonth < 11) {
    a11 = getLunarMonth11(lunarYear - 1, timeZone);
    b11 = getLunarMonth11(lunarYear, timeZone);
  } else {
    a11 = getLunarMonth11(lunarYear, timeZone);
    b11 = getLunarMonth11(lunarYear + 1, timeZone);
  }
  const k = INT(0.5 + (a11 - 2415021.076998695) / 29.530588853);
  let off = lunarMonth - 11;
  if (off < 0) {
    off += 12;
  }
  if (b11 - a11 > 365) {
    const leapOff = getLeapMonthOffset(a11, timeZone);
    let leapMonth = leapOff - 2;
    if (leapMonth < 0) {
      leapMonth += 12;
    }
    if (lunarLeap && lunarMonth !== leapMonth) {
      return [0, 0, 0];
    } else if (lunarLeap || off >= leapOff) {
      off += 1;
    }
  }
  const monthStart = getNewMoonDay(k + off, timeZone);
  return jdToDate(monthStart + lunarDay - 1);
}

const CAN = ['Giáp', 'Ất', 'Bính', 'Đinh', 'Mậu', 'Kỷ', 'Canh', 'Tân', 'Nhâm', 'Quý'];
const CHI = ['Tý', 'Sửu', 'Dần', 'Mão', 'Thìn', 'Tỵ', 'Ngọ', 'Mùi', 'Thân', 'Dậu', 'Tuất', 'Hợi'];
const WEEKDAYS_VN = ['Chủ nhật', 'Thứ 2', 'Thứ 3', 'Thứ 4', 'Thứ 5', 'Thứ 6', 'Thứ 7'];

export function getYearCanChi(lunarYear: number): string {
  const can = CAN[(lunarYear + 6) % 10];
  const chi = CHI[(lunarYear + 8) % 12];
  return `${can} ${chi}`;
}

export function getMonthCanChi(lunarMonth: number, lunarYear: number): string {
  const canIndex = (lunarYear * 12 + lunarMonth + 3) % 10;
  const chiIndex = (lunarMonth + 1) % 12;
  return `${CAN[canIndex]} ${CHI[chiIndex]}`;
}

export function getDayCanChi(jd: number): string {
  return `${CAN[(jd + 9) % 10]} ${CHI[(jd + 1) % 12]}`;
}

export function getLunarMonthName(lunarMonth: number, leap = false): string {
  const base =
    lunarMonth === 1
      ? 'Giêng'
      : lunarMonth === 12
      ? 'Chạp'
      : String(lunarMonth);
  return leap ? `Tháng ${base} nhuận` : `Tháng ${base}`;
}

export function toIsoDate(dd: number, mm: number, yy: number): string {
  return `${yy}-${String(mm).padStart(2, '0')}-${String(dd).padStart(2, '0')}`;
}

export function parseIsoDate(isoDate: string): { yy: number; mm: number; dd: number } | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec((isoDate || '').trim());
  if (!m) return null;
  const yy = Number(m[1]);
  const mm = Number(m[2]);
  const dd = Number(m[3]);
  if (yy < 1900 || yy > 2100 || mm < 1 || mm > 12 || dd < 1 || dd > 31) return null;
  return { yy, mm, dd };
}

export function getWeekdayVN(isoDate: string): { label: string; isWeekend: boolean; dayOfWeek: number } {
  const parsed = parseIsoDate(isoDate);
  if (!parsed) return { label: '', isWeekend: false, dayOfWeek: 1 };
  const d = new Date(parsed.yy, parsed.mm - 1, parsed.dd);
  const dow = d.getDay();
  return {
    label: WEEKDAYS_VN[dow],
    isWeekend: dow === 0 || dow === 6,
    dayOfWeek: dow
  };
}

export function getSolar2LunarFromIso(isoDate: string): LunarDateInfo | null {
  const parsed = parseIsoDate(isoDate);
  if (!parsed) return null;
  return convertSolar2Lunar(parsed.dd, parsed.mm, parsed.yy, 7);
}

export function formatLunarShort(lunar: LunarDateInfo): string {
  return `${lunar.day}/${lunar.month}${lunar.leap ? 'N' : ''}`;
}

export function formatLunarFull(lunar: LunarDateInfo): string {
  const prefix = lunar.day <= 10 ? `Mùng ${lunar.day}` : `Ngày ${lunar.day}`;
  return `${prefix} ${getLunarMonthName(lunar.month, lunar.leap)} năm ${getYearCanChi(lunar.year)} (${formatLunarShort(lunar)} ÂL)`;
}

/**
 * Danh mục các ngày lễ & sự kiện Việt Nam theo Dương lịch (MM-DD)
 */
const SOLAR_VIETNAM_EVENTS: Record<string, Omit<VietnameseEventInfo, 'calendarType'>> = {
  '01-01': {
    title: 'Tết Dương Lịch',
    category: 'statutory',
    description: 'Ngày nghỉ lễ chính thức theo Điều 112 Bộ luật Lao động (hưởng 100% lương).',
    defaultPaid: true
  },
  '01-09': {
    title: 'Ngày Truyền thống Học sinh - Sinh viên Việt Nam',
    category: 'commemorative',
    description: 'Kỷ niệm Ngày truyền thống Học sinh, Sinh viên và Hội Sinh viên Việt Nam (09/01/1950).'
  },
  '02-03': {
    title: 'Ngày thành lập Đảng Cộng sản Việt Nam',
    category: 'commemorative',
    description: 'Kỷ niệm ngày thành lập Đảng Cộng sản Việt Nam (03/02/1930).'
  },
  '02-27': {
    title: 'Ngày Thầy thuốc Việt Nam',
    category: 'commemorative',
    description: 'Ngày tôn vinh đội ngũ y bác sĩ và cán bộ ngành Y tế Việt Nam.'
  },
  '03-08': {
    title: 'Ngày Quốc tế Phụ nữ 8/3',
    category: 'commemorative',
    description: 'Ngày tôn vinh phụ nữ và phong trào đấu tranh vì bình đẳng giới.'
  },
  '03-26': {
    title: 'Ngày thành lập Đoàn TNCS Hồ Chí Minh',
    category: 'commemorative',
    description: 'Kỷ niệm ngày thành lập Đoàn Thanh niên Cộng sản Hồ Chí Minh (26/03/1931).'
  },
  '04-30': {
    title: 'Ngày Giải phóng miền Nam, thống nhất đất nước',
    category: 'statutory',
    description: 'Ngày Chiến thắng 30/04 — Nghỉ lễ chính thức theo Điều 112 Bộ luật Lao động (hưởng 100% lương).',
    defaultPaid: true
  },
  '05-01': {
    title: 'Ngày Quốc tế Lao động 1/5',
    category: 'statutory',
    description: 'Ngày Quốc tế Lao động — Nghỉ lễ chính thức theo Điều 112 Bộ luật Lao động (hưởng 100% lương).',
    defaultPaid: true
  },
  '05-07': {
    title: 'Ngày Chiến thắng Điện Biên Phủ',
    category: 'commemorative',
    description: 'Kỷ niệm chiến thắng lịch sử Điện Biên Phủ (07/05/1954).'
  },
  '05-19': {
    title: 'Ngày sinh Chủ tịch Hồ Chí Minh',
    category: 'commemorative',
    description: 'Kỷ niệm ngày sinh Chủ tịch Hồ Chí Minh (19/05/1890).'
  },
  '06-01': {
    title: 'Ngày Quốc tế Thiếu nhi 1/6',
    category: 'commemorative',
    description: 'Ngày Tết của thiếu nhi trên toàn quốc.'
  },
  '06-21': {
    title: 'Ngày Báo chí Cách mạng Việt Nam',
    category: 'commemorative',
    description: 'Kỷ niệm ngày ra số đầu tiên Báo Thanh Niên (21/06/1925).'
  },
  '06-28': {
    title: 'Ngày Gia đình Việt Nam',
    category: 'commemorative',
    description: 'Ngày tôn vinh giá trị văn hóa truyền thống gia đình Việt Nam.'
  },
  '07-27': {
    title: 'Ngày Thương binh - Liệt sĩ',
    category: 'commemorative',
    description: 'Ngày tri ân các anh hùng liệt sĩ, thương binh, bệnh binh và người có công với cách mạng.'
  },
  '08-19': {
    title: 'Ngày Cách mạng Tháng Tám thành công',
    category: 'commemorative',
    description: 'Kỷ niệm Tổng khởi nghĩa Cách mạng Tháng Tám (19/08/1945).'
  },
  '09-02': {
    title: 'Ngày Quốc khánh nước CHXHCN Việt Nam',
    category: 'statutory',
    description: 'Ngày Quốc khánh 02/09 (nghỉ 02 ngày: 02/09 và 01 ngày liền kề trước hoặc sau theo Điều 112 BLLĐ).',
    defaultPaid: true
  },
  '10-10': {
    title: 'Ngày Giải phóng Thủ đô',
    category: 'commemorative',
    description: 'Kỷ niệm ngày Giải phóng Thủ đô Hà Nội (10/10/1954).'
  },
  '10-13': {
    title: 'Ngày Doanh nhân Việt Nam',
    category: 'commemorative',
    description: 'Ngày tôn vinh cộng đồng doanh nhân, doanh nghiệp Việt Nam.'
  },
  '10-20': {
    title: 'Ngày Phụ nữ Việt Nam 20/10',
    category: 'commemorative',
    description: 'Kỷ niệm ngày thành lập Hội Liên hiệp Phụ nữ Việt Nam (20/10/1930).'
  },
  '11-20': {
    title: 'Ngày Nhà giáo Việt Nam 20/11',
    category: 'commemorative',
    description: 'Ngày Hiến chương các Nhà giáo Việt Nam.'
  },
  '12-22': {
    title: 'Ngày thành lập Quân đội Nhân dân Việt Nam',
    category: 'commemorative',
    description: 'Kỷ niệm ngày thành lập QĐND Việt Nam (22/12/1944) & Ngày hội Quốc phòng toàn dân.'
  },
  '12-25': {
    title: 'Lễ Giáng sinh (Noel)',
    category: 'commemorative',
    description: 'Lễ Giáng sinh — ngày lễ văn hóa phổ biến cuối năm.'
  }
};

/**
 * Danh mục các ngày lễ & truyền thống Việt Nam theo Âm lịch (M-D, không tính tháng nhuận)
 */
const LUNAR_VIETNAM_EVENTS: Record<string, Omit<VietnameseEventInfo, 'calendarType'>> = {
  '1-1': {
    title: 'Mùng 1 Tết Nguyên Đán',
    category: 'statutory',
    description: 'Ngày đầu năm mới Âm lịch — Nghỉ Tết Nguyên Đán chính thức theo Bộ luật Lao động.',
    defaultPaid: true
  },
  '1-2': {
    title: 'Mùng 2 Tết Nguyên Đán',
    category: 'statutory',
    description: 'Nghỉ Tết Nguyên Đán chính thức theo Bộ luật Lao động (hưởng 100% lương).',
    defaultPaid: true
  },
  '1-3': {
    title: 'Mùng 3 Tết Nguyên Đán',
    category: 'statutory',
    description: 'Nghỉ Tết Nguyên Đán chính thức theo Bộ luật Lao động (hưởng 100% lương).',
    defaultPaid: true
  },
  '1-4': {
    title: 'Mùng 4 Tết Nguyên Đán',
    category: 'statutory',
    description: 'Thường nằm trong kỳ nghỉ 5 ngày Tết Nguyên Đán theo Bộ luật Lao động.',
    defaultPaid: true
  },
  '1-5': {
    title: 'Mùng 5 Tết Nguyên Đán',
    category: 'traditional',
    description: 'Ngày lễ truyền thống đầu xuân (Mùng 5 Tết — Chiến thắng Ngọc Hồi Đống Đa).'
  },
  '1-15': {
    title: 'Rằm tháng Giêng (Tết Nguyên Tiêu)',
    category: 'traditional',
    description: 'Ngày Rằm đầu tiên của năm mới Âm lịch.'
  },
  '3-3': {
    title: 'Tết Hàn Thực (3/3 Âm lịch)',
    category: 'traditional',
    description: 'Ngày Tết truyền thống dân tộc (bánh trôi, bánh chay).'
  },
  '3-10': {
    title: 'Giỗ Tổ Hùng Vương (10/3 Âm lịch)',
    category: 'statutory',
    description: 'Ngày Quốc giỗ — Nghỉ lễ chính thức theo Điều 112 Bộ luật Lao động (hưởng 100% lương).',
    defaultPaid: true
  },
  '4-15': {
    title: 'Đại lễ Phật Đản (15/4 Âm lịch)',
    category: 'traditional',
    description: 'Ngày lễ lớn của Phật giáo Việt Nam.'
  },
  '5-5': {
    title: 'Tết Đoan Ngọ (5/5 Âm lịch)',
    category: 'traditional',
    description: 'Ngày Tết giữa năm truyền thống của người Việt.'
  },
  '7-15': {
    title: 'Lễ Vu Lan báo hiếu (15/7 Âm lịch)',
    category: 'traditional',
    description: 'Ngày lễ Vu Lan báo hiếu cha mẹ, tổ tiên.'
  },
  '8-15': {
    title: 'Tết Trung Thu (15/8 Âm lịch)',
    category: 'traditional',
    description: 'Tết Trung Thu — Tết trông trăng, Tết thiếu nhi truyền thống.'
  },
  '10-15': {
    title: 'Tết Hạ Nguyên (Rằm tháng 10 ÂL)',
    category: 'traditional',
    description: 'Rằm tháng Mười — Tết cơm mới truyền thống.'
  },
  '12-23': {
    title: 'Lễ Ông Công Ông Táo (23 tháng Chạp)',
    category: 'traditional',
    description: 'Ngày tiễn Táo Quân về trời theo phong tục cổ truyền Việt Nam.'
  }
};

/**
 * Lấy danh sách các ngày lễ / sự kiện Việt Nam cho một ngày Dương lịch YYYY-MM-DD
 */
export function getVietnameseEventsForDate(isoDate: string): VietnameseEventInfo[] {
  const parsed = parseIsoDate(isoDate);
  if (!parsed) return [];
  const { yy, mm, dd } = parsed;

  const events: VietnameseEventInfo[] = [];

  // 1. Sự kiện Dương lịch
  const solarKey = `${String(mm).padStart(2, '0')}-${String(dd).padStart(2, '0')}`;
  if (SOLAR_VIETNAM_EVENTS[solarKey]) {
    events.push({ ...SOLAR_VIETNAM_EVENTS[solarKey], calendarType: 'solar' });
  }

  // 2. Sự kiện Âm lịch
  const lunar = convertSolar2Lunar(dd, mm, yy, 7);
  if (!lunar.leap) {
    const lunarKey = `${lunar.month}-${lunar.day}`;
    if (LUNAR_VIETNAM_EVENTS[lunarKey]) {
      events.push({ ...LUNAR_VIETNAM_EVENTS[lunarKey], calendarType: 'lunar' });
    }
  }

  // 3. Kiểm tra ngày Tất niên / Đêm Giao thừa (ngày cuối cùng của tháng Chạp - tức ngày mai là Mùng 1 Tết)
  const tomorrow = jdToDate(lunar.jd + 1);
  const tomorrowLunar = convertSolar2Lunar(tomorrow[0], tomorrow[1], tomorrow[2], 7);
  if (tomorrowLunar.day === 1 && tomorrowLunar.month === 1 && !tomorrowLunar.leap) {
    events.push({
      title: `Tất Niên / Giao Thừa (${lunar.day} tháng Chạp)`,
      category: 'statutory',
      calendarType: 'lunar',
      description: 'Ngày cuối năm Âm lịch (29 hoặc 30 Tết) — thường là ngày đầu kỳ nghỉ Tết Nguyên Đán 5 ngày.',
      defaultPaid: true
    });
  }

  return events;
}

/**
 * Lấy tất cả các ngày sự kiện Việt Nam nằm trong 1 tháng Dương lịch cụ thể
 */
export function getVietnameseEventsInSolarMonth(
  solarYear: number,
  solarMonth: number
): Array<{ isoDate: string; day: number; lunar: LunarDateInfo; events: VietnameseEventInfo[] }> {
  const daysInMonth = new Date(solarYear, solarMonth, 0).getDate();
  const list: Array<{ isoDate: string; day: number; lunar: LunarDateInfo; events: VietnameseEventInfo[] }> = [];

  for (let d = 1; d <= daysInMonth; d++) {
    const isoDate = toIsoDate(d, solarMonth, solarYear);
    const events = getVietnameseEventsForDate(isoDate);
    if (events.length > 0) {
      const lunar = convertSolar2Lunar(d, solarMonth, solarYear, 7);
      list.push({ isoDate, day: d, lunar, events });
    }
  }
  return list;
}

/**
 * Sinh danh sách Gợi ý Ngày Nghỉ Lễ Trong Năm theo từng năm dương lịch
 * Bao gồm các ngày nghỉ lễ hưởng nguyên lương theo Điều 112 BLLĐ 2019 (chính xác từng năm Âm/Dương)
 * và nhóm ngày kỷ niệm Việt Nam tiêu biểu để chọn nhanh.
 */
export function getSuggestedHolidaysForYear(solarYear: number): SuggestedHolidayItem[] {
  const items: SuggestedHolidayItem[] = [];

  const pushItem = (
    id: string,
    isoDate: string,
    name: string,
    isStatutory: boolean,
    group: SuggestedHolidayItem['group'],
    note: string
  ) => {
    const lunar = getSolar2LunarFromIso(isoDate);
    const wd = getWeekdayVN(isoDate);
    const lunarLabel = lunar
      ? `${lunar.day}/${lunar.month}${lunar.leap ? 'N' : ''} ÂL (${getYearCanChi(lunar.year)})`
      : '';
    const weekendWarning = wd.isWeekend && isStatutory
      ? ` • Rơi vào ${wd.label} (lưu ý nghỉ bù nếu áp dụng)`
      : '';

    items.push({
      id,
      date: isoDate,
      name,
      lunarLabel,
      weekdayLabel: wd.label,
      isWeekend: wd.isWeekend,
      isStatutory,
      isPaid: true,
      group,
      note: `${note}${weekendWarning}`
    });
  };

  // 1. Tết Dương lịch (01/01)
  pushItem(
    `sug-${solarYear}-01-01`,
    toIsoDate(1, 1, solarYear),
    'Tết Dương Lịch',
    true,
    'tet_duong',
    'Nghỉ 01 ngày theo Điều 112 BLLĐ 2019'
  );

  // 2. Tết Nguyên Đán rơi vào năm dương lịch solarYear
  // Mùng 1 Tết Âm lịch của năm âm lịch = solarYear
  const mung1 = convertLunar2Solar(1, 1, solarYear, false, 7);
  if (mung1[2] === solarYear) {
    const mung1Jd = jdFromDate(mung1[0], mung1[1], mung1[2]);
    const canChiYear = getYearCanChi(solarYear);

    // Đêm Giao thừa (29 hoặc 30 tháng Chạp năm trước)
    const eve = jdToDate(mung1Jd - 1);
    const eveLunar = convertSolar2Lunar(eve[0], eve[1], eve[2], 7);
    pushItem(
      `sug-${solarYear}-tet-0`,
      toIsoDate(eve[0], eve[1], eve[2]),
      `Nghỉ Tết Nguyên Đán ${canChiYear} (${eveLunar.day} Tết / Tất niên)`,
      true,
      'tet_nguyen_dan',
      'Ngày liền kề trước Mùng 1 Tết (phương án nghỉ 5 ngày Tết Âm lịch)'
    );

    // Mùng 1 -> Mùng 4 (chuẩn 5 ngày gồm Tất niên + Mùng 1..4)
    for (let offset = 0; offset <= 3; offset++) {
      const d = jdToDate(mung1Jd + offset);
      const dayNum = offset + 1;
      pushItem(
        `sug-${solarYear}-tet-${dayNum}`,
        toIsoDate(d[0], d[1], d[2]),
        `Tết Nguyên Đán ${canChiYear} (Mùng ${dayNum})`,
        true,
        'tet_nguyen_dan',
        'Ngày nghỉ Tết Âm lịch chính thức theo Điều 112 BLLĐ 2019'
      );
    }

    // Mùng 5 Tết (tùy chọn nếu nghỉ từ Mùng 1 đến Mùng 5 hoặc nghỉ bù)
    const mung5 = jdToDate(mung1Jd + 4);
    pushItem(
      `sug-${solarYear}-tet-5`,
      toIsoDate(mung5[0], mung5[1], mung5[2]),
      `Tết Nguyên Đán ${canChiYear} (Mùng 5)`,
      false,
      'tet_nguyen_dan',
      'Tùy chọn thêm nếu công ty chọn lịch nghỉ Mùng 1 – Mùng 5 hoặc nghỉ bù Tết'
    );
  }

  // 3. Giỗ Tổ Hùng Vương (Mùng 10/3 Âm lịch)
  const gioTo = convertLunar2Solar(10, 3, solarYear, false, 7);
  if (gioTo[2] === solarYear) {
    pushItem(
      `sug-${solarYear}-gioto`,
      toIsoDate(gioTo[0], gioTo[1], gioTo[2]),
      'Giỗ Tổ Hùng Vương (10/3 Âm lịch)',
      true,
      'gio_to',
      'Nghỉ 01 ngày theo Điều 112 BLLĐ 2019'
    );
  }

  // 4. Ngày Giải phóng miền Nam 30/04 & Quốc tế Lao động 01/05
  pushItem(
    `sug-${solarYear}-04-30`,
    toIsoDate(30, 4, solarYear),
    'Ngày Chiến thắng / Giải phóng miền Nam (30/4)',
    true,
    '30_4_1_5',
    'Nghỉ 01 ngày theo Điều 112 BLLĐ 2019'
  );
  pushItem(
    `sug-${solarYear}-05-01`,
    toIsoDate(1, 5, solarYear),
    'Ngày Quốc tế Lao động (1/5)',
    true,
    '30_4_1_5',
    'Nghỉ 01 ngày theo Điều 112 BLLĐ 2019'
  );

  // 5. Quốc khánh 02/09 + ngày liền kề (01/09 hoặc 03/09)
  pushItem(
    `sug-${solarYear}-09-02`,
    toIsoDate(2, 9, solarYear),
    'Quốc khánh nước CHXHCN Việt Nam (2/9)',
    true,
    'quoc_khanh',
    'Nghỉ ngày 02/09 + 01 ngày liền kề trước hoặc sau theo Điều 112 BLLĐ 2019'
  );
  pushItem(
    `sug-${solarYear}-09-03`,
    toIsoDate(3, 9, solarYear),
    'Nghỉ liền kề Quốc khánh (3/9)',
    true,
    'quoc_khanh',
    'Ngày nghỉ liền kề sau Quốc khánh 2/9 (hoặc chọn ngày 01/09 tùy phương án hàng năm)'
  );
  pushItem(
    `sug-${solarYear}-09-01`,
    toIsoDate(1, 9, solarYear),
    'Nghỉ liền kề Quốc khánh (1/9)',
    false,
    'quoc_khanh',
    'Phương án thay thế: chọn 01/09 làm ngày liền kề trước Quốc khánh 2/9'
  );

  // 6. Một số ngày lễ / sự kiện Việt Nam tham khảo thêm (tùy chọn nếu đơn vị cho nghỉ)
  pushItem(
    `sug-${solarYear}-03-08`,
    toIsoDate(8, 3, solarYear),
    'Ngày Quốc tế Phụ nữ (8/3)',
    false,
    'other_vn',
    'Ngày sự kiện Việt Nam & quốc tế (tham khảo nếu công ty cho nghỉ)'
  );
  pushItem(
    `sug-${solarYear}-10-20`,
    toIsoDate(20, 10, solarYear),
    'Ngày Phụ nữ Việt Nam (20/10)',
    false,
    'other_vn',
    'Ngày kỷ niệm truyền thống Việt Nam (tham khảo)'
  );
  pushItem(
    `sug-${solarYear}-11-20`,
    toIsoDate(20, 11, solarYear),
    'Ngày Nhà giáo Việt Nam (20/11)',
    false,
    'other_vn',
    'Ngày truyền thống Việt Nam (tham khảo)'
  );
  pushItem(
    `sug-${solarYear}-12-25`,
    toIsoDate(25, 12, solarYear),
    'Lễ Giáng sinh (25/12)',
    false,
    'other_vn',
    'Ngày lễ cuối năm (tham khảo nếu công ty cho nghỉ)'
  );

  return items.sort((a, b) => a.date.localeCompare(b.date));
}
