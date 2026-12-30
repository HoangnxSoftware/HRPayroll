import * as XLSX from 'xlsx';
import { 
  Employee, 
  Department, 
  Position, 
  TimekeepingRecord, 
  PayrollRecord, 
  SystemSettings,
  InsuranceRecord,
  MealRegistration,
  SpecialAllowance,
  Dependent,
  RelationshipType,
  SalaryDisbursement,
  DisbursementPaymentMethod
} from '../types';
import { buildDepartmentHierarchy } from './departmentHelper';

export interface ParsedEmployeeImportRow {
  rowIndex: number; // Số dòng trên Excel (1-based)
  selected: boolean;
  data: Partial<Employee>;
  rawValues: {
    gender: string;
    department: string;
    position: string;
    workStatus: string;
    salaryBasis: string;
  };
  matchStatus: {
    genderMatched: boolean;
    departmentMatched: boolean;
    positionMatched: boolean;
    workStatusMatched: boolean;
    salaryBasisMatched: boolean;
  };
  presentFields?: Partial<Record<keyof Employee, boolean>>;
}

const normalizeExcelKey = (val: unknown): string => {
  return String(val ?? '')
    .normalize('NFC')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
};

const stripViAccents = (val: string): string => {
  return val
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D');
};

const cleanHeaderKey = (val: unknown): string => {
  return stripViAccents(normalizeExcelKey(val))
    .replace(/[*():/\\[\]-]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
};

const setWorksheetTextColumns = (worksheet: XLSX.WorkSheet, headerNames: string[]) => {
  if (!worksheet['!ref']) return;
  const range = XLSX.utils.decode_range(worksheet['!ref']);
  const targetCols = new Set<number>();
  for (let c = range.s.c; c <= range.e.c; c++) {
    const headerCell = worksheet[XLSX.utils.encode_cell({ r: 0, c })];
    const headerText = String(headerCell?.v ?? '').trim();
    if (headerNames.includes(headerText)) {
      targetCols.add(c);
    }
  }
  for (let r = 1; r <= range.e.r; r++) {
    targetCols.forEach(c => {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = worksheet[addr];
      if (cell && cell.v !== undefined && cell.v !== null) {
        cell.t = 's';
        cell.v = String(cell.v);
        cell.z = '@';
      }
    });
  }
};

const parseExcelDate = (rawVal: unknown, formattedVal: unknown, fallback: string): string => {
  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    return rawVal.toISOString().slice(0, 10);
  }
  if (typeof rawVal === 'number' && rawVal > 1000 && rawVal < 100000) {
    const utcDays = Math.floor(rawVal - 25569);
    const d = new Date(utcDays * 86400 * 1000);
    if (!isNaN(d.getTime())) {
      return d.toISOString().slice(0, 10);
    }
  }
  const str = String(formattedVal || rawVal || '').trim();
  if (!str) return fallback;

  const ymd = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (ymd) {
    return `${ymd[1]}-${ymd[2].padStart(2, '0')}-${ymd[3].padStart(2, '0')}`;
  }
  const dmy = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
  if (dmy) {
    return `${dmy[3]}-${dmy[2].padStart(2, '0')}-${dmy[1].padStart(2, '0')}`;
  }
  return fallback;
};

const parseExcelGender = (raw: string): { value: 'Nam' | 'Nữ' | 'Khác'; matched: boolean } => {
  const cleaned = stripViAccents(normalizeExcelKey(raw));
  if (!cleaned) return { value: 'Nam', matched: true };
  if (['nam', 'male', 'm', 'trai', 'ong', '1'].includes(cleaned)) {
    return { value: 'Nam', matched: true };
  }
  if (['nu', 'female', 'f', 'gai', 'ba', 'chi', '0', '2'].includes(cleaned)) {
    return { value: 'Nữ', matched: true };
  }
  if (['khac', 'other', 'kh'].includes(cleaned)) {
    return { value: 'Khác', matched: true };
  }
  return { value: 'Nam', matched: false };
};

const matchExcelDepartment = (
  raw: string,
  departments: Department[]
): { departmentId: string; matched: boolean } => {
  const trimmed = normalizeExcelKey(raw);
  if (!trimmed) {
    return { departmentId: departments[0]?.id || '', matched: departments.length > 0 };
  }
  const tree = buildDepartmentHierarchy(departments);
  // Hỗ trợ chuỗi phân cấp dạng "Khối sản xuất > Bộ phận máy > Tổ 1" hoặc "Khối sản xuất / Bộ phận máy / Tổ 1"
  const pathSegments = raw.split(/[>›/\\]+/).map(s => normalizeExcelKey(s)).filter(Boolean);
  const candidateLeaf = pathSegments.length > 1 ? pathSegments[pathSegments.length - 1] : trimmed;
  const noAccent = stripViAccents(candidateLeaf);
  const fullNoAccent = stripViAccents(pathSegments.join(' > '));
  const noPrefix = noAccent.replace(/^phong\s+/, '').trim();

  // 0. Khớp đường dẫn phân cấp đầy đủ
  if (pathSegments.length > 1) {
    const pathExact = tree.find(item => {
      const itemPathNoAcc = stripViAccents(item.pathNames.map(p => normalizeExcelKey(p)).join(' > '));
      return itemPathNoAcc === fullNoAccent;
    });
    if (pathExact) return { departmentId: pathExact.department.id, matched: true };
  }

  // 1. Khớp chính xác id, code, name hoặc "name (code)"
  const exact = departments.find(d => {
    const idNorm = normalizeExcelKey(d.id);
    const codeNorm = normalizeExcelKey(d.code);
    const nameNorm = normalizeExcelKey(d.name);
    const nameWithCode = `${nameNorm} (${codeNorm})`;
    return (
      idNorm === trimmed ||
      codeNorm === trimmed ||
      nameNorm === trimmed ||
      nameWithCode === trimmed ||
      idNorm === candidateLeaf ||
      codeNorm === candidateLeaf ||
      nameNorm === candidateLeaf ||
      nameWithCode === candidateLeaf
    );
  });
  if (exact) return { departmentId: exact.id, matched: true };

  // 2. Khớp không dấu chính xác
  const accentExact = departments.find(d => {
    const codeNoAcc = stripViAccents(normalizeExcelKey(d.code));
    const nameNoAcc = stripViAccents(normalizeExcelKey(d.name));
    const nameNoPrefix = nameNoAcc.replace(/^phong\s+/, '').trim();
    const withCodeNoAcc = `${nameNoAcc} (${codeNoAcc})`;
    return (
      codeNoAcc === noAccent ||
      nameNoAcc === noAccent ||
      nameNoPrefix === noPrefix ||
      withCodeNoAcc === noAccent
    );
  });
  if (accentExact) return { departmentId: accentExact.id, matched: true };

  // 3. Khớp chứa từ khóa (bỏ qua tiền tố "Phòng ")
  const partial = departments.find(d => {
    const nameNoAcc = stripViAccents(normalizeExcelKey(d.name));
    const nameNoPrefix = nameNoAcc.replace(/^phong\s+/, '').trim();
    return (
      (noPrefix.length >= 2 && (nameNoPrefix.includes(noPrefix) || noPrefix.includes(nameNoPrefix))) ||
      (noAccent.length >= 2 && (nameNoAcc.includes(noAccent) || noAccent.includes(nameNoAcc)))
    );
  });
  if (partial) return { departmentId: partial.id, matched: true };

  return { departmentId: '', matched: false };
};

const matchExcelPosition = (
  raw: string,
  positions: Position[]
): { positionId: string; matched: boolean } => {
  const trimmed = normalizeExcelKey(raw);
  if (!trimmed) {
    return { positionId: positions[0]?.id || '', matched: positions.length > 0 };
  }
  const noAccent = stripViAccents(trimmed);

  // 1. Khớp chính xác id, code, name hoặc "name (code)"
  const exact = positions.find(p => {
    const idNorm = normalizeExcelKey(p.id);
    const codeNorm = normalizeExcelKey(p.code);
    const nameNorm = normalizeExcelKey(p.name);
    const nameWithCode = `${nameNorm} (${codeNorm})`;
    return (
      idNorm === trimmed ||
      codeNorm === trimmed ||
      nameNorm === trimmed ||
      nameWithCode === trimmed
    );
  });
  if (exact) return { positionId: exact.id, matched: true };

  // 2. Khớp không dấu chính xác
  const accentExact = positions.find(p => {
    const codeNoAcc = stripViAccents(normalizeExcelKey(p.code));
    const nameNoAcc = stripViAccents(normalizeExcelKey(p.name));
    const withCodeNoAcc = `${nameNoAcc} (${codeNoAcc})`;
    return (
      codeNoAcc === noAccent ||
      nameNoAcc === noAccent ||
      withCodeNoAcc === noAccent
    );
  });
  if (accentExact) return { positionId: accentExact.id, matched: true };

  // 3. Khớp chứa từ khóa
  const partial = positions.find(p => {
    const nameNoAcc = stripViAccents(normalizeExcelKey(p.name));
    return noAccent.length >= 2 && (nameNoAcc.includes(noAccent) || noAccent.includes(nameNoAcc));
  });
  if (partial) return { positionId: partial.id, matched: true };

  return { positionId: '', matched: false };
};

const parseExcelWorkStatus = (
  raw: string
): { workStatus: Employee['workStatus']; matched: boolean } => {
  const cleaned = stripViAccents(normalizeExcelKey(raw));
  if (!cleaned) return { workStatus: 'active', matched: true };

  if (
    ['active', 'dang lam viec', 'dang lam', 'chinh thuc', 'lam viec', 'con lam', 'hoat dong', 'chinh thuc (dang lam viec)'].includes(cleaned) ||
    cleaned.includes('dang lam') ||
    cleaned.includes('chinh thuc')
  ) {
    return { workStatus: 'active', matched: true };
  }
  if (
    ['probation', 'thu viec', 'hoc viec', 'thuc tap'].includes(cleaned) ||
    cleaned.includes('thu viec') ||
    cleaned.includes('thuc tap')
  ) {
    return { workStatus: 'probation', matched: true };
  }
  if (
    ['resigned', 'da nghi viec', 'nghi viec', 'thoi viec', 'da nghi'].includes(cleaned) ||
    cleaned.includes('nghi viec') ||
    cleaned.includes('thoi viec')
  ) {
    return { workStatus: 'resigned', matched: true };
  }
  if (
    ['transferred', 'dieu chuyen', 'dieu chuyen cong tac', 'chuyen cong tac'].includes(cleaned) ||
    cleaned.includes('dieu chuyen') ||
    cleaned.includes('chuyen cong tac')
  ) {
    return { workStatus: 'transferred', matched: true };
  }
  if (
    ['maternity', 'nghi thai san', 'thai san'].includes(cleaned) ||
    cleaned.includes('thai san')
  ) {
    return { workStatus: 'maternity', matched: true };
  }
  return { workStatus: 'active', matched: false };
};

const parseExcelSalaryBasis = (
  raw: string
): { salaryBasis: Employee['salaryBasis']; matched: boolean; parsedPercent?: number } => {
  const cleaned = stripViAccents(normalizeExcelKey(raw));
  if (!cleaned) return { salaryBasis: 'monthly', matched: true };

  if (
    ['monthly', 'luong thang', 'luong thang co dinh', 'theo thang', 'co dinh', 'thang'].includes(cleaned) ||
    cleaned.includes('luong thang') ||
    cleaned.includes('theo thang')
  ) {
    return { salaryBasis: 'monthly', matched: true };
  }
  if (
    ['daily', 'theo ngay cong', 'theo ngay cong thuc te', 'luong theo ngay cong', 'luong theo ngay cong thuc te', 'ngay cong', 'theo ngay'].includes(cleaned) ||
    cleaned.includes('ngay cong') ||
    cleaned.includes('theo ngay')
  ) {
    return { salaryBasis: 'daily', matched: true };
  }
  if (
    ['hourly', 'theo gio', 'luong theo gio', 'luong theo gio lam viec', 'gio'].includes(cleaned) ||
    cleaned.includes('theo gio') ||
    cleaned.includes('hourly')
  ) {
    return { salaryBasis: 'hourly', matched: true };
  }
  if (
    ['percent', 'theo %', 'theo phan tram', 'kpi', '%', 'theo % kpi'].includes(cleaned) ||
    cleaned.includes('%') ||
    cleaned.includes('kpi') ||
    cleaned.includes('phan tram') ||
    cleaned.includes('hieu qua')
  ) {
    const pctMatch = cleaned.match(/(\d+(?:\.\d+)?)\s*%/);
    const parsedPercent = pctMatch ? Number(pctMatch[1]) : undefined;
    return { salaryBasis: 'percent', matched: true, parsedPercent };
  }
  if (
    ['department', 'theo bo phan', 'luong theo bo phan', 'bo phan'].includes(cleaned) ||
    cleaned.includes('bo phan')
  ) {
    return { salaryBasis: 'department', matched: true };
  }
  return { salaryBasis: 'monthly', matched: false };
};

/**
 * Xuất danh sách nhân viên ra Excel
 */
export const exportEmployeesToExcel = (
  employees: Employee[],
  departments: Department[],
  positions: Position[]
) => {
  const depMap = new Map(departments.map(d => [d.id, d.name]));
  const posMap = new Map(positions.map(p => [p.id, p.name]));

  const data = employees.map(emp => ({
    'Mã Nhân Viên': emp.employeeCode,
    'Họ và Tên': (emp.fullName || '').toLocaleUpperCase('vi-VN'),
    'Giới Tính': emp.gender || 'Nam',
    'Quốc Tịch': emp.nationality || 'Việt Nam',
    'Số CCCD': emp.idCardNumber,
    'Ngày Sinh': emp.birthDate,
    'Ngày Cấp': emp.issueDate,
    'Nơi Cấp': emp.issuePlace || '',
    'Địa Chỉ': emp.address,
    'Số Điện Thoại': emp.phoneNumber || '',
    'Email': emp.email || '',
    'Phòng Ban': depMap.get(emp.departmentId) || emp.departmentId,
    'Chức Vụ': posMap.get(emp.positionId) || emp.positionId,
    'Trạng Thái': emp.workStatus === 'active' ? 'Đang làm việc' :
                  emp.workStatus === 'probation' ? 'Thử việc' :
                  emp.workStatus === 'resigned' ? 'Đã nghỉ việc' :
                  emp.workStatus === 'transferred' ? 'Điều chuyển' : 'Nghỉ thai sản',
    'Ngày Vào Làm': emp.startDate,
    'Hình Thức Lương': emp.salaryBasis === 'monthly' ? 'Lương tháng' :
                       emp.salaryBasis === 'daily' ? 'Theo ngày công' :
                       emp.salaryBasis === 'hourly' ? 'Theo giờ' :
                       emp.salaryBasis === 'percent' ? 'Theo %' : 'Theo bộ phận',
    'Lương Cơ Bản (VNĐ)': emp.baseSalary,
    '% Lương': emp.salaryPercent || 100,
    'Đơn Giá Giờ': emp.hourlyRate || 0,
    'Số Tài Khoản': emp.bankAccount || '',
    'Ngân Hàng': emp.bankName || '',
    'Mã Số Thuế': emp.taxId || ''
  }));

  const worksheet = XLSX.utils.json_to_sheet(data);
  setWorksheetTextColumns(worksheet, ['Số CCCD', 'Số Điện Thoại', 'Số Tài Khoản', 'Mã Số Thuế']);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Danh_Sach_Nhan_Vien');
  XLSX.writeFile(workbook, `Danh_Sach_Nhan_Vien_${new Date().toISOString().slice(0, 10)}.xlsx`);
};

/**
 * Tải file Excel mẫu danh sách nhân viên
 */
export const downloadEmployeeTemplate = () => {
  const sample = [
    {
      'Mã Nhân Viên': 'NV-1234',
      'Họ và Tên': 'Nguyễn Văn A',
      'Giới Tính': 'Nam',
      'Quốc Tịch': 'Việt Nam',
      'Số CCCD': '001090001234',
      'Ngày Sinh': '1990-05-20',
      'Ngày Cấp': '2021-05-15',
      'Nơi Cấp': 'Cục Cảnh sát QLHC về TTXH',
      'Địa Chỉ': 'Hà Nội',
      'Số Điện Thoại': '0912345678',
      'Email': 'nguyenvana@gmail.com',
      'Phòng Ban': 'Phòng Kỹ thuật & Công nghệ',
      'Chức Vụ': 'Kỹ sư Phần mềm',
      'Trạng Thái': 'Đang làm việc',
      'Ngày Vào Làm': '2022-01-01',
      'Hình Thức Lương': 'Lương tháng',
      'Lương Cơ Bản': 15000000,
      '% Lương': 100,
      'Số Tài Khoản': '190288889999',
      'Ngân Hàng': 'Vietcombank',
      'Mã Số Thuế': '001090001234'
    },
    {
      'Mã Nhân Viên': 'NV-5678',
      'Họ và Tên': 'Trần Thị B',
      'Giới Tính': 'Nữ',
      'Quốc Tịch': 'Việt Nam',
      'Số CCCD': '001195005678',
      'Ngày Sinh': '1995-08-12',
      'Ngày Cấp': '2022-03-10',
      'Nơi Cấp': 'Cục Cảnh sát QLHC về TTXH',
      'Địa Chỉ': 'TP. Hồ Chí Minh',
      'Số Điện Thoại': '0987654321',
      'Email': 'tranthib@gmail.com',
      'Phòng Ban': 'Phòng Kinh doanh & Marketing',
      'Chức Vụ': 'Chuyên viên Kinh doanh',
      'Trạng Thái': 'Thử việc',
      'Ngày Vào Làm': '2026-09-01',
      'Hình Thức Lương': 'Theo ngày công',
      'Lương Cơ Bản': 12000000,
      '% Lương': 85,
      'Số Tài Khoản': '190366667777',
      'Ngân Hàng': 'Techcombank',
      'Mã Số Thuế': '001195005678'
    }
  ];
  const ws = XLSX.utils.json_to_sheet(sample);
  setWorksheetTextColumns(ws, ['Số CCCD', 'Số Điện Thoại', 'Số Tài Khoản', 'Mã Số Thuế']);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Mau_Nhap_Nhan_Vien');
  XLSX.writeFile(wb, 'Mau_Nhap_Nhan_Vien.xlsx');
};

/**
 * Đọc file Excel import nhân viên (hỗ trợ đối chiếu Giới tính, Phòng ban, Chức vụ, Trạng thái, Hình thức lương & chuẩn bị dữ liệu kiểm tra trước khi tải lên)
 */
export const readEmployeeExcel = async (
  file: File,
  departments: Department[] = [],
  positions: Position[] = []
): Promise<ParsedEmployeeImportRow[]> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];

        // Tự động phát hiện dòng tiêu đề trong 10 dòng đầu
        const matrix = XLSX.utils.sheet_to_json<any[]>(worksheet, { header: 1, defval: '' });
        let headerRowIdx = 0;
        const headerHints = ['ho va ten', 'ho ten', 'so cccd', 'cccd', 'ma nhan vien', 'ma nv', 'phong ban', 'chuc vu'];
        for (let r = 0; r < Math.min(matrix.length, 10); r++) {
          const rowCells = (matrix[r] || []).map(cell => cleanHeaderKey(cell));
          const hitCount = rowCells.filter(c => headerHints.some(h => c.includes(h))).length;
          if (hitCount >= 2) {
            headerRowIdx = r;
            break;
          }
        }

        const jsonRaw = XLSX.utils.sheet_to_json<Record<string, any>>(worksheet, { range: headerRowIdx, raw: true, defval: '' });
        const jsonFormatted = XLSX.utils.sheet_to_json<Record<string, any>>(worksheet, { range: headerRowIdx, raw: false, defval: '' });

        const extractField = (
          rawRow: Record<string, any>,
          fmtRow: Record<string, any>,
          aliases: string[],
          preferFormatted = false
        ): { raw: any; formatted: string } => {
          const rawKeys = Object.keys(rawRow);
          const findMatchingKey = (targetAliases: string[]) => {
            // 1. Khớp chính xác theo normalizeExcelKey
            for (const alias of targetAliases) {
              const aliasNorm = normalizeExcelKey(alias);
              const k = rawKeys.find(rk => normalizeExcelKey(rk) === aliasNorm);
              if (k !== undefined) return k;
            }
            // 2. Khớp không dấu & loại bỏ ký tự đặc biệt
            for (const alias of targetAliases) {
              const aliasClean = cleanHeaderKey(alias);
              const k = rawKeys.find(rk => cleanHeaderKey(rk) === aliasClean);
              if (k !== undefined) return k;
            }
            return undefined;
          };

          const matchedKey = findMatchingKey(aliases);
          if (!matchedKey) return { raw: '', formatted: '' };

          const rawVal = rawRow[matchedKey];
          const fmtVal = fmtRow?.[matchedKey];
          const fmtStr = fmtVal !== undefined && fmtVal !== null ? String(fmtVal).trim() : '';
          const rawStr = rawVal !== undefined && rawVal !== null ? String(rawVal).trim() : '';

          if (preferFormatted) {
            // Tránh lấy dạng 1.09E+11 từ formatted nếu raw là chuỗi số đầy đủ, ngược lại ưu tiên formatted để giữ số 0 đầu
            const usableFmt = fmtStr && !/e\+/i.test(fmtStr) ? fmtStr : rawStr;
            return { raw: rawVal, formatted: usableFmt };
          }
          return { raw: rawVal, formatted: fmtStr || rawStr };
        };

        const parsedRows: ParsedEmployeeImportRow[] = [];

        jsonRaw.forEach((rawRow, index) => {
          const fmtRow = jsonFormatted[index] || {};
          const allEmpty = Object.values(rawRow).every(v => String(v ?? '').trim() === '');
          if (allEmpty) return;

          const empCodeField = extractField(rawRow, fmtRow, ['Mã Nhân Viên', 'Mã NV', 'MNV', 'Mã Số NV'], true);
          const fullNameField = extractField(rawRow, fmtRow, ['Họ và Tên', 'Họ Tên', 'Họ và Tên NLĐ', 'Họ và Tên Nhân Viên', 'Tên Nhân Viên']);
          const genderField = extractField(rawRow, fmtRow, ['Giới Tính', 'Phái', 'Gender']);
          const nationalityField = extractField(rawRow, fmtRow, ['Quốc Tịch', 'Nationality']);
          const cccdField = extractField(
            rawRow,
            fmtRow,
            ['Số CCCD', 'CCCD', 'Số Căn Cước', 'Số CCCD / MST TNCN', 'Số CCCD / MST', 'CMND/CCCD', 'CCCD/CMND', 'CMND'],
            true
          );
          const birthDateField = extractField(rawRow, fmtRow, ['Ngày Sinh', 'Sinh Nhật']);
          const issueDateField = extractField(rawRow, fmtRow, ['Ngày Cấp', 'Ngày Cấp CCCD']);
          const issuePlaceField = extractField(rawRow, fmtRow, ['Nơi Cấp', 'Nơi Cấp CCCD']);
          const addressField = extractField(rawRow, fmtRow, ['Địa Chỉ', 'Địa Chỉ Thường Trú', 'Quê Quán']);
          const phoneField = extractField(rawRow, fmtRow, ['Số Điện Thoại', 'SĐT', 'Điện Thoại', 'Di Động'], true);
          const emailField = extractField(rawRow, fmtRow, ['Email', 'Thư Điện Tử']);
          const departmentField = extractField(rawRow, fmtRow, ['Phòng Ban', 'Bộ Phận', 'Đơn Vị', 'Mã Phòng Ban', 'Phòng']);
          const positionField = extractField(rawRow, fmtRow, ['Chức Vụ', 'Chức Danh', 'Vị Trí', 'Mã Chức Vụ']);
          const statusField = extractField(rawRow, fmtRow, ['Trạng Thái', 'Trạng Thái Công Việc', 'Trạng Thái Làm Việc', 'Tình Trạng']);
          const startDateField = extractField(rawRow, fmtRow, ['Ngày Vào Làm', 'Ngày Vào', 'Ngày Nhận Việc']);
          const salaryBasisField = extractField(rawRow, fmtRow, ['Hình Thức Lương', 'Hình Thức Tính Lương', 'Hình Thức Trả Lương', 'Cách Tính Lương']);
          const baseSalaryField = extractField(rawRow, fmtRow, ['Lương Cơ Bản', 'Lương Cơ Bản (VNĐ)', 'Lương Cơ Bản / HĐ', 'Lương HĐ', 'Mức Lương']);
          const salaryPercentField = extractField(rawRow, fmtRow, ['% Lương', 'Phần Trăm Lương', 'Tỷ Lệ Hưởng Lương', 'Tỷ Lệ Lương']);
          const hourlyRateField = extractField(rawRow, fmtRow, ['Đơn Giá Giờ', 'Đơn Giá Lương / Giờ', 'Lương Giờ']);
          const bankAccField = extractField(rawRow, fmtRow, ['Số Tài Khoản', 'STK', 'Số TK', 'Tài Khoản Ngân Hàng'], true);
          const bankNameField = extractField(rawRow, fmtRow, ['Ngân Hàng', 'Tên Ngân Hàng']);
          const taxIdField = extractField(rawRow, fmtRow, ['Mã Số Thuế', 'MST', 'MST TNCN'], true);

          const cleanCccd = cccdField.formatted.replace(/^['"`]+/, '').replace(/\s+/g, '').trim();
          const genderRes = parseExcelGender(genderField.formatted);
          const depRes = matchExcelDepartment(departmentField.formatted, departments);
          const posRes = matchExcelPosition(positionField.formatted, positions);
          const statusRes = parseExcelWorkStatus(statusField.formatted);
          const salaryBasisRes = parseExcelSalaryBasis(salaryBasisField.formatted);

          const rawSalaryNum = typeof baseSalaryField.raw === 'number'
            ? Math.round(baseSalaryField.raw)
            : Number(String(baseSalaryField.formatted || '0').replace(/[^\d]/g, '')) || 0;
          const baseSalaryVal = String(baseSalaryField.formatted || baseSalaryField.raw || '').trim() !== ''
            ? rawSalaryNum
            : 10000000;

          const rawPctStr = String(salaryPercentField.formatted || salaryPercentField.raw || '').trim();
          const parsedPct = rawPctStr
            ? Number(rawPctStr.replace(/[^\d.]/g, '')) || 100
            : (salaryBasisRes.parsedPercent ?? 100);

          const rawHourly = typeof hourlyRateField.raw === 'number'
            ? Math.round(hourlyRateField.raw)
            : Number(String(hourlyRateField.formatted || '0').replace(/[^\d]/g, '')) || 0;

          let empCode = empCodeField.formatted.replace(/^['"`]+/, '').trim();
          if (!empCode) {
            const matchedPos = positions.find(p => p.id === posRes.positionId);
            const last4 = cleanCccd.replace(/\D/g, '').slice(-4);
            empCode = matchedPos && last4.length === 4
              ? `${matchedPos.code}-${last4}`
              : `NV-${1000 + index}`;
          }

          const hasVal = (f: { raw: any; formatted: string }) =>
            String(f.formatted || '').trim() !== '' || String(f.raw ?? '').trim() !== '';

          const presentFields: Partial<Record<keyof Employee, boolean>> = {
            employeeCode: hasVal(empCodeField),
            fullName: hasVal(fullNameField),
            gender: hasVal(genderField),
            nationality: hasVal(nationalityField),
            idCardNumber: Boolean(cleanCccd),
            birthDate: hasVal(birthDateField),
            issueDate: hasVal(issueDateField),
            issuePlace: hasVal(issuePlaceField),
            address: hasVal(addressField),
            phoneNumber: hasVal(phoneField),
            email: hasVal(emailField),
            departmentId: hasVal(departmentField),
            positionId: hasVal(positionField),
            workStatus: hasVal(statusField),
            startDate: hasVal(startDateField),
            salaryBasis: hasVal(salaryBasisField),
            baseSalary: hasVal(baseSalaryField),
            salaryPercent: hasVal(salaryPercentField),
            hourlyRate: hasVal(hourlyRateField),
            bankAccount: hasVal(bankAccField),
            bankName: hasVal(bankNameField),
            taxId: hasVal(taxIdField)
          };

          parsedRows.push({
            rowIndex: headerRowIdx + index + 2,
            selected: true,
            data: {
              employeeCode: empCode,
              fullName: fullNameField.formatted.trim().toLocaleUpperCase('vi-VN'),
              gender: genderRes.value,
              nationality: nationalityField.formatted || 'Việt Nam',
              idCardNumber: cleanCccd,
              birthDate: parseExcelDate(birthDateField.raw, birthDateField.formatted, '1995-01-01'),
              issueDate: parseExcelDate(issueDateField.raw, issueDateField.formatted, '2021-01-01'),
              issuePlace: issuePlaceField.formatted || 'Cục Cảnh sát QLHC về TTXH',
              address: addressField.formatted,
              phoneNumber: phoneField.formatted.replace(/^['"`]+/, '').trim(),
              email: emailField.formatted,
              departmentId: depRes.departmentId,
              positionId: posRes.positionId,
              workStatus: statusRes.workStatus,
              startDate: parseExcelDate(startDateField.raw, startDateField.formatted, new Date().toISOString().slice(0, 10)),
              salaryBasis: salaryBasisRes.salaryBasis,
              baseSalary: baseSalaryVal,
              salaryPercent: parsedPct,
              hourlyRate: rawHourly || (salaryBasisRes.salaryBasis === 'hourly' ? 50000 : 0),
              bankAccount: bankAccField.formatted.replace(/^['"`]+/, '').trim(),
              bankName: bankNameField.formatted,
              taxId: taxIdField.formatted.replace(/^['"`]+/, '').trim() || cleanCccd
            },
            rawValues: {
              gender: genderField.formatted,
              department: departmentField.formatted,
              position: positionField.formatted,
              workStatus: statusField.formatted,
              salaryBasis: salaryBasisField.formatted
            },
            matchStatus: {
              genderMatched: genderRes.matched,
              departmentMatched: depRes.matched,
              positionMatched: posRes.matched,
              workStatusMatched: statusRes.matched,
              salaryBasisMatched: salaryBasisRes.matched
            },
            presentFields
          });
        });

        resolve(parsedRows);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = (err) => reject(err);
    reader.readAsArrayBuffer(file);
  });
};

/**
 * Xuất bảng chấm công ra Excel (kèm ca làm việc & khung giờ tăng ca từ... đến...)
 */
export const exportTimekeepingToExcel = (
  timekeepings: TimekeepingRecord[],
  employees: Employee[],
  year: number,
  month: number
) => {
  const empMap = new Map(employees.map(e => [e.id, e]));

  const shiftLabelMap: Record<string, string> = {
    ca_hanh_chinh: 'Hành chính (08:00-17:00)',
    ca_sang: 'Ca sáng (08:00-12:00)',
    ca_chieu: 'Ca chiều (13:00-17:00)',
    ca_1: 'Ca 1 (06:00-14:00)',
    ca_2: 'Ca 2 (14:00-22:00)',
    ca_3: 'Ca 3 (22:00-06:00)',
  };

  const daysCount = new Date(year, month, 0).getDate();
  
  // Sheet 1: Bảng tổng quan tháng
  const rows = timekeepings.map(tk => {
    const emp = empMap.get(tk.employeeId);
    const rowObj: any = {
      'Mã Nhân Viên': emp?.employeeCode || '',
      'Số CCCD': emp?.idCardNumber || '',
      'Họ và Tên': emp?.fullName || '',
    };

    for (let d = 1; d <= daysCount; d++) {
      const dayData = tk.days[d];
      let cellText = dayData?.symbol || '';
      if (cellText && dayData?.shift) {
        const sCode = dayData.shift === 'ca_hanh_chinh' ? 'HC' : 
                      dayData.shift === 'ca_sang' ? 'S' : 
                      dayData.shift === 'ca_chieu' ? 'C' : 
                      dayData.shift === 'ca_1' ? 'C1' : 
                      dayData.shift === 'ca_2' ? 'C2' : 'C3';
        cellText += ` [${sCode}]`;
      }
      const totalOt = (dayData?.otNormalHours || 0) + (dayData?.otWeekendHours || 0) + (dayData?.otHolidayHours || 0);
      if (totalOt > 0) {
        const timeStr = dayData?.otStartTime && dayData?.otEndTime ? ` ${dayData.otStartTime}-${dayData.otEndTime}` : '';
        cellText += ` (+${totalOt}h${timeStr})`;
      }
      rowObj[`N${d}`] = cellText;
    }

    rowObj['Công Đi Làm (X)'] = tk.actualWorkDays;
    rowObj['Nghỉ Phép (P)'] = tk.paidLeaveDays;
    rowObj['Nghỉ Lễ (L)'] = tk.holidayDays;
    rowObj['Nghỉ Ốm (O)'] = tk.insuranceLeaveDays;
    rowObj['Nghỉ Ko Lương (Ro)'] = tk.unpaidLeaveDays;
    rowObj['Tổng Ngày Hưởng Lương'] = tk.totalPaidDays;
    rowObj['Tăng Ca Thường (h)'] = tk.totalOtNormalHours;
    rowObj['Tăng Ca CN (h)'] = tk.totalOtWeekendHours;
    rowObj['Tăng Ca Lễ (h)'] = tk.totalOtHolidayHours;
    rowObj['Tổng Giờ Tăng Ca (h)'] = tk.totalOtNormalHours + tk.totalOtWeekendHours + tk.totalOtHolidayHours;
    rowObj['Số Suất Ăn Ca'] = tk.totalMeals;

    return rowObj;
  });

  // Sheet 2: Chi tiết ca làm việc & lịch làm thêm giờ (OT) từ mấy giờ đến mấy giờ
  const detailRows: any[] = [];
  timekeepings.forEach(tk => {
    const emp = empMap.get(tk.employeeId);
    for (let d = 1; d <= daysCount; d++) {
      const dayData = tk.days[d];
      const hasWork = dayData && (dayData.symbol || dayData.shift);
      const totalOt = (dayData?.otNormalHours || 0) + (dayData?.otWeekendHours || 0) + (dayData?.otHolidayHours || 0);
      
      if (hasWork) {
        const dateStr = `${year}-${String(month).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
        const dayOfWeek = new Date(year, month - 1, d).getDay();
        const dowStr = dayOfWeek === 0 ? 'Chủ nhật' : `Thứ ${dayOfWeek + 1}`;
        
        detailRows.push({
          'Ngày': `${d}/${month}/${year}`,
          'Thứ': dowStr,
          'Mã NV': emp?.employeeCode || '',
          'Họ và Tên': emp?.fullName || '',
          'Ký Hiệu Công': dayData.symbol || '-',
          'Ca Làm Việc': dayData.shift ? (shiftLabelMap[dayData.shift] || dayData.shift) : 'Chưa xếp ca',
          'Thời Gian Làm Thêm (Từ - Đến)': (dayData.otStartTime && dayData.otEndTime) 
            ? `${dayData.otStartTime} - ${dayData.otEndTime}` 
            : (totalOt > 0 ? `${totalOt}h` : '-'),
          'Giờ Bắt Đầu OT': dayData.otStartTime || '',
          'Giờ Kết Thúc OT': dayData.otEndTime || '',
          'Số Giờ OT Thường': dayData.otNormalHours || 0,
          'Số Giờ OT Cuối Tuần': dayData.otWeekendHours || 0,
          'Số Giờ OT Ngày Lễ': dayData.otHolidayHours || 0,
          'Tổng Giờ OT (h)': totalOt,
          'Lý Do / Nội Dung Tăng Ca': dayData.otReason || '',
          'Suất Ăn Ca': dayData.hadMeal || dayData.mealEaten ? 'Có' : 'Không'
        });
      }
    }
  });

  const wb = XLSX.utils.book_new();
  const ws1 = XLSX.utils.json_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, ws1, `Bang_Tong_Hop_Cong_T${month}`);

  if (detailRows.length > 0) {
    const ws2 = XLSX.utils.json_to_sheet(detailRows);
    XLSX.utils.book_append_sheet(wb, ws2, 'Chi_Tiet_Ca_Va_Tang_Ca');
  }

  XLSX.writeFile(wb, `Bang_Cham_Cong_Va_Tang_Ca_T${month}_${year}.xlsx`);
};

/**
 * Xuất Bảng Thanh Toán Lương ra Excel
 */
export const exportPayrollToExcel = (
  payrolls: PayrollRecord[],
  employees: Employee[],
  settings: SystemSettings,
  month: string
) => {
  const empMap = new Map(employees.map(e => [e.id, e]));
  const depMap = new Map(settings.departments.map(d => [d.id, d.name]));
  const posMap = new Map(settings.positions.map(p => [p.id, p.name]));

  const rows = payrolls.map((p, idx) => {
    const emp = empMap.get(p.employeeId);
    return {
      'STT': idx + 1,
      'Mã Nhân Viên': emp?.employeeCode || '',
      'Số CCCD': emp?.idCardNumber || '',
      'Họ và Tên': emp?.fullName || '',
      'Phòng Ban': depMap.get(emp?.departmentId || '') || '',
      'Chức Vụ': posMap.get(emp?.positionId || '') || '',
      'Hình Thức Lương': emp?.salaryBasis === 'monthly' ? 'Lương tháng' :
        emp?.salaryBasis === 'daily' ? 'Theo ngày công' :
        emp?.salaryBasis === 'hourly' ? 'Theo giờ' :
        emp?.salaryBasis === 'percent' ? `Theo KPI (${emp.salaryPercent || 100}%)` : 'Theo bộ phận',
      'Lương Cơ Bản (HĐ)': p.baseSalary,
      'Ngày Công Chuẩn': p.standardDays,
      'Công / Giờ / KPI': emp?.salaryBasis === 'hourly' 
        ? `${p.actualWorkHours ?? (p.actualPaidDays * 8)} giờ`
        : emp?.salaryBasis === 'daily'
        ? `${p.actualPaidDays} ngày công`
        : emp?.salaryBasis === 'percent'
        ? `${p.actualPaidDays} công (${emp.salaryPercent || 100}% KPI)`
        : `${p.actualPaidDays} ngày công`,
      'Lương Chính': p.mainSalary,
      'Làm Thêm Giờ (Tính thuế)': p.otPayTaxable,
      'Làm Thêm Giờ (Miễn thuế)': p.otPayTaxExempt,
      'Phụ Cấp Tính Thuế': p.taxableAllowances,
      'Phụ Cấp Miễn Thuế': p.taxExemptAllowances,
      'Tiền Ăn Trưa/Ca': p.mealAllowance,
      'TỔNG THU NHẬP (GROSS)': p.grossIncome,
      'Mức Lương Đóng BHXH': p.insuranceSalary,
      'BHXH NLĐ (8%)': p.socialInsuranceEmp,
      'BHYT NLĐ (1.5%)': p.healthInsuranceEmp,
      'BHTN NLĐ (1%)': p.unempInsuranceEmp,
      'TỔNG TRÍCH BHXH NLĐ (10.5%)': p.totalInsuranceEmp,
      'Giảm Trừ Bản Thân': p.personalDeduction,
      'Số Người Phụ Thuộc': p.dependentCount,
      'Giảm Trừ Người Phụ Thuộc': p.dependentDeduction,
      'Tổng Giảm Trừ Thuế TNCN': p.totalDeductionsForTax,
      'Thu Nhập Chịu Thuế': p.taxableIncome,
      'Thu Nhập Tính Thuế': p.assessableIncome,
      'THUẾ TNCN PHẢI NỘP': p.personalIncomeTax,
      'Tạm Ứng': p.advancePayment,
      'Khấu Trừ Khác': p.mealDeduction + p.otherDeductions,
      'THỰC LĨNH (NET)': p.netSalary,
      'Tài Khoản Ngân Hàng': `${emp?.bankAccount || ''} - ${emp?.bankName || ''}`,
      'Trạng Thái Thanh Toán': p.paymentStatus === 'paid' ? 'Đã thanh toán' : p.paymentStatus === 'approved' ? 'Đã duyệt' : 'Dự thảo'
    };
  });

  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, `Bang_Luong_${month}`);
  XLSX.writeFile(wb, `Bang_Thanh_Toan_Luong_${month}.xlsx`);
};

/**
 * Xuất Báo cáo Thuế TNCN ra Excel
 */
export const exportTaxReportToExcel = (
  payrolls: PayrollRecord[],
  employees: Employee[],
  settings: SystemSettings,
  month: string
) => {
  const empMap = new Map(employees.map(e => [e.id, e]));

  const rows = payrolls.map((p, idx) => {
    const emp = empMap.get(p.employeeId);
    const mealExempt = p.mealTaxExempt !== undefined ? p.mealTaxExempt : (p.mealAllowance || 0);
    const totalExempt = p.otPayTaxExempt + p.taxExemptAllowances + mealExempt;

    return {
      'STT': idx + 1,
      'Mã Nhân Viên': emp?.employeeCode || '',
      'Họ và Tên': emp?.fullName || '',
      'Mã Số Thuế': emp?.taxId || '',
      // Nhóm Chịu thuế
      'Lương Chính (Chịu Thuế)': p.mainSalary,
      'OT Tính Thuế (100%)': p.otPayTaxable,
      'Phụ Cấp Tính Thuế': p.taxableAllowances,
      'TỔNG THU NHẬP CHỊU THUẾ': p.taxableIncome,
      // Nhóm Miễn thuế / Không chịu thuế
      'OT Vượt Mức Miễn Thuế': p.otPayTaxExempt,
      'Tiền Ăn Ca Định Mức Miễn Thuế': mealExempt,
      'Phụ Cấp Miễn Thuế': p.taxExemptAllowances,
      'TỔNG THU NHẬP MIỄN THUẾ': totalExempt,
      // Tổng thu nhập
      'TỔNG THU NHẬP (GROSS)': p.grossIncome,
      // Các khoản giảm trừ
      'Giảm Trừ Bản Thân': p.personalDeduction,
      'Số Người Phụ Thuộc': p.dependentCount,
      'Giảm Trừ NPT': p.dependentDeduction,
      'Bảo Hiểm Được Trừ (10.5%)': p.totalInsuranceEmp,
      'Giảm Trừ Khác': p.otherTaxDeduction || 0,
      'Ghi Chú Giảm Trừ Khác': p.otherTaxDeductionNote || '',
      'TỔNG CÁC KHOẢN GIẢM TRỪ': p.totalDeductionsForTax,
      // Tính thuế
      'Thu Nhập Tính Thuế (TNTT)': p.assessableIncome,
      'THUẾ TNCN PHẢI KHẤU TRỪ': p.personalIncomeTax
    };
  });

  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, `Thue_TNCN_${month}`);
  XLSX.writeFile(wb, `Bao_Cao_Thue_TNCN_${month}.xlsx`);
};

/**
 * Xuất Báo cáo quyết toán thuế TNCN cả năm ra Excel (Tích hợp tính gộp lao động trùng CCCD khác mã NV)
 */
export const exportAnnualTaxReportToExcel = (
  records: any[],
  year: number
) => {
  const rows = records.map((r, idx) => ({
    'STT': idx + 1,
    'Số CCCD / Mã Số Thuế TNCN': r.idCardNumber,
    'Họ và Tên': r.fullName,
    'Mã Nhân Viên': r.employeeCodes.join(', '),
    'Phòng Ban': r.departmentNames.join(', '),
    'Chức Vụ': r.positionNames.join(', '),
    'Trùng CCCD Khác Mã NV': r.hasMultipleCodes ? 'Có (Tính gộp)' : 'Không',
    'Thuế Khấu Trừ T1': r.monthlyTaxWithheld[1] || 0,
    'Thuế Khấu Trừ T2': r.monthlyTaxWithheld[2] || 0,
    'Thuế Khấu Trừ T3': r.monthlyTaxWithheld[3] || 0,
    'Thuế Khấu Trừ T4': r.monthlyTaxWithheld[4] || 0,
    'Thuế Khấu Trừ T5': r.monthlyTaxWithheld[5] || 0,
    'Thuế Khấu Trừ T6': r.monthlyTaxWithheld[6] || 0,
    'Thuế Khấu Trừ T7': r.monthlyTaxWithheld[7] || 0,
    'Thuế Khấu Trừ T8': r.monthlyTaxWithheld[8] || 0,
    'Thuế Khấu Trừ T9': r.monthlyTaxWithheld[9] || 0,
    'Thuế Khấu Trừ T10': r.monthlyTaxWithheld[10] || 0,
    'Thuế Khấu Trừ T11': r.monthlyTaxWithheld[11] || 0,
    'Thuế Khấu Trừ T12': r.monthlyTaxWithheld[12] || 0,
    'TỔNG THUẾ ĐÃ KHẤU TRỪ CẢ NĂM [1]': r.totalTaxWithheldYear,
    'TỔNG THU NHẬP CHỊU THUẾ CẢ NĂM [2]': r.totalTaxableIncomeYear,
    'TỔNG CÁC KHOẢN GIẢM TRỪ CẢ NĂM [3]': r.totalDeductionsYear,
    'Trong Đó Giảm Trừ Khác Cả Năm': r.totalOtherTaxDeductionYear || 0,
    'THU NHẬP TÍNH THUẾ CẢ NĂM [4]': r.totalAssessableIncomeYear,
    'THUẾ TNCN TÍNH THEO CẢ NĂM [5]': r.annualPayableTax,
    'CHÊNH LỆCH QUYẾT TOÁN [6 = 1 - 5]': r.taxDifference,
    'KẾT QUẢ': r.taxDifference > 0 ? `Nộp thừa (+${r.taxDifference.toLocaleString('vi-VN')} đ)` : r.taxDifference < 0 ? `Nộp thiếu (${r.taxDifference.toLocaleString('vi-VN')} đ)` : 'Đã khớp (0 đ)'
  }));

  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, `Quyet_Toan_TNCN_${year}`);
  XLSX.writeFile(wb, `Bao_Cao_Quyet_Toan_Thue_TNCN_Ca_Nam_${year}.xlsx`);
};

export interface ParsedDependentImportRow {
  rowIndex: number;
  selected: boolean;
  employeeCccd: string;
  employeeCodeFromExcel: string;
  employeeNameFromExcel: string;
  employeeId: string;
  employeeMatchedByCccd: boolean;
  fullName: string;
  taxCodeOrId: string;
  relationship: RelationshipType;
  relationshipMatched: boolean;
  rawRelationship: string;
  birthDate: string;
  startDate: string;
  endDate: string;
  deductionAmount: number;
  note: string;
}

const parseExcelMonthKey = (rawVal: unknown, formattedVal: unknown, fallback: string): string => {
  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    return rawVal.toISOString().slice(0, 7);
  }
  if (typeof rawVal === 'number' && rawVal > 1000 && rawVal < 100000) {
    const utcDays = Math.floor(rawVal - 25569);
    const d = new Date(utcDays * 86400 * 1000);
    if (!isNaN(d.getTime())) {
      return d.toISOString().slice(0, 7);
    }
  }
  const str = String(formattedVal || rawVal || '').trim();
  if (!str) return fallback;
  const lower = stripViAccents(normalizeExcelKey(str));
  if (['hien tai', 'nay', 'den nay', 'dang ap dung'].includes(lower)) return '';

  const ym = str.match(/^(\d{4})[-/](\d{1,2})(?:[-/]\d{1,2})?$/);
  if (ym) return `${ym[1]}-${ym[2].padStart(2, '0')}`;

  const my = str.match(/^(\d{1,2})[-/](\d{4})$/);
  if (my) return `${my[2]}-${my[1].padStart(2, '0')}`;

  const dmy = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
  if (dmy) return `${dmy[3]}-${dmy[2].padStart(2, '0')}`;

  return fallback;
};

const parseDependentRelationship = (
  raw: string
): { value: RelationshipType; matched: boolean } => {
  const cleaned = stripViAccents(normalizeExcelKey(raw));
  if (!cleaned) return { value: 'Con đẻ/Con nuôi', matched: true };

  const validRels: RelationshipType[] = [
    'Con đẻ/Con nuôi',
    'Vợ/Chồng',
    'Cha mẹ ruột',
    'Cha mẹ vợ/chồng',
    'Người không nơi nương tựa',
    'Khác'
  ];

  const exact = validRels.find(r => stripViAccents(normalizeExcelKey(r)) === cleaned);
  if (exact) return { value: exact, matched: true };

  if (cleaned.includes('con') && !cleaned.includes('vo/chong') && !cleaned.includes('chong') && !cleaned.includes('vo')) {
    return { value: 'Con đẻ/Con nuôi', matched: true };
  }
  if (cleaned === 'vo' || cleaned === 'chong' || cleaned.includes('vo/chong') || cleaned.includes('vo chong')) {
    return { value: 'Vợ/Chồng', matched: true };
  }
  if (cleaned.includes('vo/chong') || cleaned.includes('vo chong') || cleaned.includes('ben vo') || cleaned.includes('ben chong') || cleaned.includes('cha me vo') || cleaned.includes('cha me chong') || cleaned.includes('bo me vo') || cleaned.includes('bo me chong')) {
    return { value: 'Cha mẹ vợ/chồng', matched: true };
  }
  if (cleaned.includes('cha me') || cleaned.includes('bo me') || cleaned.includes('cha de') || cleaned.includes('me de') || cleaned === 'cha' || cleaned === 'me' || cleaned === 'bo') {
    return { value: 'Cha mẹ ruột', matched: true };
  }
  if (cleaned.includes('nuong tua')) {
    return { value: 'Người không nơi nương tựa', matched: true };
  }
  if (cleaned === 'khac') {
    return { value: 'Khác', matched: true };
  }

  return { value: 'Con đẻ/Con nuôi', matched: false };
};

/**
 * Tải file Excel mẫu danh sách người phụ thuộc
 */
export const downloadDependentTemplate = () => {
  const sample = [
    {
      'Mã Nhân Viên': 'NV-0001',
      'Số CCCD Người Lao Động': '001090001234',
      'Họ và Tên Nhân Viên': 'Nguyễn Văn A',
      'Họ và Tên Người Phụ Thuộc': 'Nguyễn Minh Khang',
      'Số Định Danh / CCCD / MST NPT': '001216009823',
      'Mối Quan Hệ': 'Con đẻ/Con nuôi',
      'Ngày Sinh': '2016-06-18',
      'Tháng Bắt Đầu Giảm Trừ': '2026-01',
      'Tháng Kết Thúc Giảm Trừ': '',
      'Mức Giảm Trừ': 6200000,
      'Ghi Chú': 'Con trai đầu'
    },
    {
      'Mã Nhân Viên': 'NV-0001',
      'Số CCCD Người Lao Động': '001090001234',
      'Họ và Tên Nhân Viên': 'Nguyễn Văn A',
      'Họ và Tên Người Phụ Thuộc': 'Nguyễn Bảo Anh',
      'Số Định Danh / CCCD / MST NPT': '001220005412',
      'Mối Quan Hệ': 'Con đẻ/Con nuôi',
      'Ngày Sinh': '2020-09-02',
      'Tháng Bắt Đầu Giảm Trừ': '2026-01',
      'Tháng Kết Thúc Giảm Trừ': '',
      'Mức Giảm Trừ': 6200000,
      'Ghi Chú': 'Con gái thứ hai'
    }
  ];
  const ws = XLSX.utils.json_to_sheet(sample);
  setWorksheetTextColumns(ws, ['Số CCCD Người Lao Động', 'Số Định Danh / CCCD / MST NPT']);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Mau_Nguoi_Phu_Thuoc');
  XLSX.writeFile(wb, 'Mau_Nhap_Nguoi_Phu_Thuoc.xlsx');
};

/**
 * Đọc file Excel import người phụ thuộc (trả về danh sách có kiểm tra trước khi tải lên, bắt buộc Số CCCD NLĐ & Số CCCD/MST NPT)
 */
export const readDependentExcel = async (
  file: File,
  employees: Employee[],
  defaultDeductionAmount = 6200000
): Promise<ParsedDependentImportRow[]> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];

        // Tự động phát hiện dòng tiêu đề trong 10 dòng đầu
        const matrix = XLSX.utils.sheet_to_json<any[]>(worksheet, { header: 1, defval: '' });
        let headerRowIdx = 0;
        const headerHints = [
          'nguoi phu thuoc',
          'cccd',
          'mst',
          'dinh danh',
          'moi quan he',
          'giam tru',
          'ma nhan vien',
          'ma nv'
        ];
        for (let r = 0; r < Math.min(matrix.length, 10); r++) {
          const rowCells = (matrix[r] || []).map(cell => cleanHeaderKey(cell));
          const hitCount = rowCells.filter(c => headerHints.some(h => c.includes(h))).length;
          if (hitCount >= 2) {
            headerRowIdx = r;
            break;
          }
        }

        const jsonRaw = XLSX.utils.sheet_to_json<Record<string, any>>(worksheet, { range: headerRowIdx, raw: true, defval: '' });
        const jsonFormatted = XLSX.utils.sheet_to_json<Record<string, any>>(worksheet, { range: headerRowIdx, raw: false, defval: '' });

        const extractField = (
          rawRow: Record<string, any>,
          fmtRow: Record<string, any>,
          aliases: string[],
          preferFormatted = false
        ): { raw: any; formatted: string } => {
          const rawKeys = Object.keys(rawRow);
          let matchedKey: string | undefined;
          for (const alias of aliases) {
            const aliasNorm = normalizeExcelKey(alias);
            matchedKey = rawKeys.find(rk => normalizeExcelKey(rk) === aliasNorm);
            if (matchedKey !== undefined) break;
          }
          if (matchedKey === undefined) {
            for (const alias of aliases) {
              const aliasClean = cleanHeaderKey(alias);
              matchedKey = rawKeys.find(rk => cleanHeaderKey(rk) === aliasClean);
              if (matchedKey !== undefined) break;
            }
          }
          if (matchedKey === undefined) return { raw: '', formatted: '' };

          const rawVal = rawRow[matchedKey];
          const fmtVal = fmtRow?.[matchedKey];
          const fmtStr = fmtVal !== undefined && fmtVal !== null ? String(fmtVal).trim() : '';
          const rawStr = rawVal !== undefined && rawVal !== null ? String(rawVal).trim() : '';

          if (preferFormatted) {
            const usableFmt = fmtStr && !/e\+/i.test(fmtStr) ? fmtStr : rawStr;
            return { raw: rawVal, formatted: usableFmt };
          }
          return { raw: rawVal, formatted: fmtStr || rawStr };
        };

        const results: ParsedDependentImportRow[] = [];

        jsonRaw.forEach((rawRow, idx) => {
          const fmtRow = jsonFormatted[idx] || {};
          const allEmpty = Object.values(rawRow).every(v => String(v ?? '').trim() === '');
          if (allEmpty) return;

          const empCodeField = extractField(rawRow, fmtRow, ['Mã Nhân Viên', 'Mã NV', 'MNV'], true);
          const empNameField = extractField(rawRow, fmtRow, ['Họ và Tên Nhân Viên', 'Họ Tên Nhân Viên', 'Họ và Tên NLĐ', 'Họ Tên NLĐ', 'Tên Nhân Viên']);
          const empCccdField = extractField(
            rawRow,
            fmtRow,
            [
              'Số CCCD Người Lao Động',
              'Số CCCD NLĐ',
              'Số CCCD Nhân Viên',
              'CCCD NLĐ',
              'CCCD Người Lao Động',
              'Số CCCD / MST NLĐ',
              'Số CCCD'
            ],
            true
          );

          const depNameField = extractField(rawRow, fmtRow, [
            'Họ và Tên Người Phụ Thuộc',
            'Họ Tên Người Phụ Thuộc',
            'Tên Người Phụ Thuộc',
            'Họ và Tên NPT',
            'Họ Tên NPT',
            'Họ và Tên'
          ]);
          const depIdField = extractField(
            rawRow,
            fmtRow,
            [
              'Số Định Danh / CCCD / MST NPT',
              'CCCD / Mã Định Danh / MST NPT',
              'CCCD / Mã Định Danh / MST',
              'Số CCCD / MST Người Phụ Thuộc',
              'Số CCCD/MST NPT',
              'Số CCCD NPT',
              'Mã Số Thuế NPT',
              'MST NPT',
              'Số Định Danh'
            ],
            true
          );
          const relField = extractField(rawRow, fmtRow, ['Mối Quan Hệ', 'Quan Hệ']);
          const birthField = extractField(rawRow, fmtRow, ['Ngày Sinh', 'Ngày Sinh NPT']);
          const startField = extractField(rawRow, fmtRow, ['Tháng Bắt Đầu Giảm Trừ', 'Bắt Đầu Giảm Trừ', 'Từ Tháng']);
          const endField = extractField(rawRow, fmtRow, ['Tháng Kết Thúc Giảm Trừ', 'Kết Thúc Giảm Trừ', 'Đến Tháng']);
          const dedField = extractField(rawRow, fmtRow, ['Mức Giảm Trừ', 'Mức Giảm Trừ (VNĐ/tháng)', 'Mức Giảm Trừ (VNĐ)']);
          const noteField = extractField(rawRow, fmtRow, ['Ghi Chú', 'Lý Do']);

          const cleanEmpCccd = empCccdField.formatted.replace(/^['"`]+/, '').replace(/\s+/g, '').trim();
          const cleanDepId = depIdField.formatted.replace(/^['"`]+/, '').replace(/\s+/g, '').trim();
          const empCodeClean = empCodeField.formatted.replace(/^['"`]+/, '').trim();
          const empNameClean = empNameField.formatted.trim();

          // Khớp nhân viên ưu tiên theo Số CCCD NLĐ
          const cccdMatches = cleanEmpCccd
            ? employees.filter(emp => (emp.idCardNumber || '').trim() === cleanEmpCccd)
            : [];
          let matchedByCccd: Employee | undefined;
          if (cccdMatches.length === 1) {
            matchedByCccd = cccdMatches[0];
          } else if (cccdMatches.length > 1) {
            matchedByCccd =
              cccdMatches.find(emp => empCodeClean && emp.employeeCode.trim().toLowerCase() === empCodeClean.toLowerCase()) ||
              cccdMatches[0];
          }

          const relRes = parseDependentRelationship(relField.formatted);

          const rawDedNum = typeof dedField.raw === 'number'
            ? Math.round(dedField.raw)
            : Number(String(dedField.formatted || '').replace(/[^\d]/g, '')) || 0;
          const deductionAmount = String(dedField.formatted || dedField.raw || '').trim() !== '' && rawDedNum > 0
            ? rawDedNum
            : defaultDeductionAmount;

          results.push({
            rowIndex: headerRowIdx + idx + 2,
            selected: true,
            employeeCccd: cleanEmpCccd,
            employeeCodeFromExcel: empCodeClean,
            employeeNameFromExcel: empNameClean,
            employeeId: matchedByCccd?.id || '',
            employeeMatchedByCccd: Boolean(matchedByCccd),
            fullName: depNameField.formatted.trim().toLocaleUpperCase('vi-VN'),
            taxCodeOrId: cleanDepId,
            relationship: relRes.value,
            relationshipMatched: relRes.matched,
            rawRelationship: relField.formatted,
            birthDate: parseExcelDate(birthField.raw, birthField.formatted, '2018-01-01'),
            startDate: parseExcelMonthKey(startField.raw, startField.formatted, new Date().toISOString().slice(0, 7)),
            endDate: parseExcelMonthKey(endField.raw, endField.formatted, ''),
            deductionAmount,
            note: noteField.formatted.trim()
          });
        });

        resolve(results);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = (err) => reject(err);
    reader.readAsArrayBuffer(file);
  });
};

/**
 * Tải file Excel mẫu phụ cấp đặc thù
 */
export const downloadAllowanceTemplate = () => {
  const sample = [
    {
      'Mã Nhân Viên': 'NV-0001',
      'Họ và Tên Nhân Viên': 'Nguyễn Văn A',
      'Tên Khoản Phụ Cấp': 'Phụ cấp trách nhiệm quản lý',
      'Số Tiền (VNĐ)': 2000000,
      'Tính Thuế TNCN': 'Có tính thuế', // Có tính thuế hoặc Miễn thuế
      'Tháng Áp Dụng': '2026-09',
      'Ghi Chú': 'Phụ cấp trách nhiệm ban điều hành'
    },
    {
      'Mã Nhân Viên': 'NV-0001',
      'Họ và Tên Nhân Viên': 'Nguyễn Văn A',
      'Tên Khoản Phụ Cấp': 'Phụ cấp cước điện thoại công tác',
      'Số Tiền (VNĐ)': 500000,
      'Tính Thuế TNCN': 'Miễn thuế',
      'Tháng Áp Dụng': '2026-09',
      'Ghi Chú': 'Khoán chi điện thoại theo định mức'
    }
  ];
  const ws = XLSX.utils.json_to_sheet(sample);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Mau_Phu_Cap_Dac_Thu');
  XLSX.writeFile(wb, 'Mau_Nhap_Phu_Cap_Dac_Thu.xlsx');
};

/**
 * Đọc file Excel import phụ cấp đặc thù
 */
export const readAllowanceExcel = async (
  file: File,
  employees: Employee[]
): Promise<SpecialAllowance[]> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        const json = XLSX.utils.sheet_to_json<any>(worksheet);

        const codeMap = new Map(employees.map(emp => [emp.employeeCode.trim().toLowerCase(), emp]));
        const nameMap = new Map(employees.map(emp => [emp.fullName.trim().toLowerCase(), emp]));
        const idCardMap = new Map(employees.map(emp => [emp.idCardNumber.trim(), emp]));

        const results: SpecialAllowance[] = [];

        json.forEach((row, idx) => {
          const empCode = String(row['Mã Nhân Viên'] || '').trim().toLowerCase();
          const empName = String(row['Họ và Tên Nhân Viên'] || row['Họ Tên Nhân Viên'] || '').trim().toLowerCase();
          const empCard = String(row['Số CCCD'] || row['CCCD'] || '').trim();

          const matchedEmp = codeMap.get(empCode) || idCardMap.get(empCard) || nameMap.get(empName);
          const empId = matchedEmp ? matchedEmp.id : (employees[0]?.id || `emp-${idx}`);

          const allowanceName = String(row['Tên Khoản Phụ Cấp'] || row['Tên Phụ Cấp'] || '').trim();
          if (!allowanceName) return;

          const amountRaw = row['Số Tiền (VNĐ)'] || row['Số Tiền'] || row['Mức Phụ Cấp'] || 0;
          const amount = Number(String(amountRaw).replace(/\D/g, '')) || 0;

          const taxStr = String(row['Tính Thuế TNCN'] || row['Tính Thuế'] || row['Chịu Thuế'] || '').trim().toLowerCase();
          const isTaxable = taxStr.includes('có') || taxStr.includes('true') || taxStr.includes('1') || taxStr.includes('tính thuế');

          const month = String(row['Tháng Áp Dụng'] || row['Tháng'] || '2026-09').trim();
          const note = String(row['Ghi Chú'] || '').trim();

          results.push({
            id: `allow-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
            employeeId: empId,
            name: allowanceName,
            amount,
            isTaxable,
            month,
            note
          });
        });

        resolve(results);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = (err) => reject(err);
    reader.readAsArrayBuffer(file);
  });
};

/**
 * Xuất Báo cáo lương cả năm (12 tháng) ra file Excel
 */
export const exportAnnualPayrollToExcel = (
  annualData: {
    employee: Employee;
    departmentName: string;
    positionName: string;
    statusLabel: string;
    monthlyNet: { [month: number]: number };
    totalBaseSalaryYear: number;
    totalGrossYear: number;
    totalOtYear: number;
    totalInsuranceEmpYear: number;
    totalTaxYear: number;
    totalNetYear: number;
    avgMonthlyNet: number;
  }[],
  year: number,
  companyName: string
) => {
  const excelRows = annualData.map((row, idx) => ({
    'STT': idx + 1,
    'Mã Nhân Viên': row.employee.employeeCode,
    'Số CCCD': row.employee.idCardNumber || '',
    'Họ và Tên': row.employee.fullName,
    'Phòng Ban': row.departmentName,
    'Chức Vụ': row.positionName,
    'Trạng Thái': row.statusLabel,
    'Tháng 1': row.monthlyNet[1] || 0,
    'Tháng 2': row.monthlyNet[2] || 0,
    'Tháng 3': row.monthlyNet[3] || 0,
    'Tháng 4': row.monthlyNet[4] || 0,
    'Tháng 5': row.monthlyNet[5] || 0,
    'Tháng 6': row.monthlyNet[6] || 0,
    'Tháng 7': row.monthlyNet[7] || 0,
    'Tháng 8': row.monthlyNet[8] || 0,
    'Tháng 9': row.monthlyNet[9] || 0,
    'Tháng 10': row.monthlyNet[10] || 0,
    'Tháng 11': row.monthlyNet[11] || 0,
    'Tháng 12': row.monthlyNet[12] || 0,
    'Tổng Lương CB Cả Năm': row.totalBaseSalaryYear,
    'Tổng Gross Cả Năm': row.totalGrossYear,
    'Tổng Tiền Làm Thêm (OT)': row.totalOtYear,
    'Tổng BHXH Trừ Lương': row.totalInsuranceEmpYear,
    'Tổng Thuế TNCN Đã Khấu Trừ': row.totalTaxYear,
    'Tổng Thực Lĩnh Cả Năm (Net)': row.totalNetYear,
    'Bình Quân / Tháng': Math.round(row.avgMonthlyNet)
  }));

  const worksheet = XLSX.utils.json_to_sheet(excelRows);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, `BaoCaoLuong_${year}`);
  XLSX.writeFile(workbook, `Bao_Cao_Luong_Ca_Nam_${year}_${companyName.replace(/\s+/g, '_').slice(0, 20)}.xlsx`);
};

/**
 * Xuất Báo cáo đóng BHXH cả năm (12 tháng) ra file Excel
 */
export const exportAnnualInsuranceToExcel = (
  annualData: {
    employee: Employee;
    departmentName: string;
    positionName: string;
    isParticipatingYear: boolean;
    activeMonthsCount: number;
    monthlySalary: { [month: number]: number };
    monthlyEmpTotal: { [month: number]: number };
    monthlyErTotal: { [month: number]: number };
    monthlyGrandTotal: { [month: number]: number };
    totalInsuranceSalaryYear: number;
    totalSocEmpYear: number;
    totalMedEmpYear: number;
    totalUnempEmpYear: number;
    totalEmpYear: number;
    totalSocErYear: number;
    totalMedErYear: number;
    totalUnempErYear: number;
    totalUnionErYear: number;
    totalErYear: number;
    totalContributionYear: number;
    avgMonthlyContribution: number;
  }[],
  year: number,
  companyName: string,
  settings?: SystemSettings
) => {
  const empSoc = settings?.socialInsRateEmployee ?? 8;
  const empHea = settings?.healthInsRateEmployee ?? 1.5;
  const empUne = settings?.unemploymentInsRateEmployee ?? 1;
  const empTot = Number((empSoc + empHea + empUne).toFixed(1));

  const erSoc = settings?.socialInsRateEmployer ?? 17.5;
  const erHea = settings?.healthInsRateEmployer ?? 3;
  const erUne = settings?.unemploymentInsRateEmployer ?? 1;
  const erUnion = settings?.tradeUnionRateEmployer ?? 2;
  const erTot = Number((erSoc + erHea + erUne + erUnion).toFixed(1));

  const grandTotRate = Number((empTot + erTot).toFixed(1));

  // Sheet 1: Tổng nộp từng tháng trong 12 tháng
  const sheet1Rows = annualData.map((row, idx) => ({
    'STT': idx + 1,
    'Mã Nhân Viên': row.employee.employeeCode,
    'Số CCCD': row.employee.idCardNumber || '',
    'Họ và Tên': row.employee.fullName,
    'Phòng Ban': row.departmentName,
    'Chức Vụ': row.positionName,
    'Số Tháng Tham Gia': row.activeMonthsCount,
    'Tháng 1': row.monthlyGrandTotal[1] || 0,
    'Tháng 2': row.monthlyGrandTotal[2] || 0,
    'Tháng 3': row.monthlyGrandTotal[3] || 0,
    'Tháng 4': row.monthlyGrandTotal[4] || 0,
    'Tháng 5': row.monthlyGrandTotal[5] || 0,
    'Tháng 6': row.monthlyGrandTotal[6] || 0,
    'Tháng 7': row.monthlyGrandTotal[7] || 0,
    'Tháng 8': row.monthlyGrandTotal[8] || 0,
    'Tháng 9': row.monthlyGrandTotal[9] || 0,
    'Tháng 10': row.monthlyGrandTotal[10] || 0,
    'Tháng 11': row.monthlyGrandTotal[11] || 0,
    'Tháng 12': row.monthlyGrandTotal[12] || 0,
    'Tổng Quỹ Lương Năm': row.totalInsuranceSalaryYear,
    'Tổng NLĐ Đóng Cả Năm': row.totalEmpYear,
    'Tổng DN Đóng Cả Năm': row.totalErYear,
    [`Tổng Nộp Cả Năm (${grandTotRate}%)`]: row.totalContributionYear,
    'Bình Quân / Tháng': Math.round(row.avgMonthlyContribution)
  }));

  // Sheet 1B: Mức lương đóng BHXH 12 tháng
  const sheetSalaryRows = annualData.map((row, idx) => ({
    'STT': idx + 1,
    'Mã Nhân Viên': row.employee.employeeCode,
    'Số CCCD': row.employee.idCardNumber || '',
    'Họ và Tên': row.employee.fullName,
    'Phòng Ban': row.departmentName,
    'Chức Vụ': row.positionName,
    'Số Tháng Tham Gia': row.activeMonthsCount,
    'Tháng 1': row.monthlySalary[1] || 0,
    'Tháng 2': row.monthlySalary[2] || 0,
    'Tháng 3': row.monthlySalary[3] || 0,
    'Tháng 4': row.monthlySalary[4] || 0,
    'Tháng 5': row.monthlySalary[5] || 0,
    'Tháng 6': row.monthlySalary[6] || 0,
    'Tháng 7': row.monthlySalary[7] || 0,
    'Tháng 8': row.monthlySalary[8] || 0,
    'Tháng 9': row.monthlySalary[9] || 0,
    'Tháng 10': row.monthlySalary[10] || 0,
    'Tháng 11': row.monthlySalary[11] || 0,
    'Tháng 12': row.monthlySalary[12] || 0,
    'Tổng Quỹ Lương Năm': row.totalInsuranceSalaryYear,
    'Tổng NLĐ Đóng Cả Năm': row.totalEmpYear,
    'Tổng DN Đóng Cả Năm': row.totalErYear,
    [`Tổng Nộp Cả Năm (${grandTotRate}%)`]: row.totalContributionYear,
    'Bình Quân Lương / Tháng': row.activeMonthsCount > 0 ? Math.round(row.totalInsuranceSalaryYear / row.activeMonthsCount) : 0
  }));

  // Sheet 2: Chi tiết các quỹ BHXH, BHYT, BHTN, KPCĐ
  const sheet2Rows = annualData.map((row, idx) => ({
    'STT': idx + 1,
    'Mã Nhân Viên': row.employee.employeeCode,
    'Số CCCD': row.employee.idCardNumber || '',
    'Họ và Tên': row.employee.fullName,
    'Phòng Ban': row.departmentName,
    'Số Tháng Tham Gia': row.activeMonthsCount,
    'Tổng Quỹ Lương Năm': row.totalInsuranceSalaryYear,
    [`BHXH NLĐ (${empSoc}%)`]: row.totalSocEmpYear,
    [`BHYT NLĐ (${empHea}%)`]: row.totalMedEmpYear,
    [`BHTN NLĐ (${empUne}%)`]: row.totalUnempEmpYear,
    [`TỔNG TRÍCH NLĐ (${empTot}%)`]: row.totalEmpYear,
    [`BHXH DN (${erSoc}%)`]: row.totalSocErYear,
    [`BHYT DN (${erHea}%)`]: row.totalMedErYear,
    [`BHTN DN (${erUne}%)`]: row.totalUnempErYear,
    [`KPCĐ DN (${erUnion}%)`]: row.totalUnionErYear,
    [`TỔNG ĐÓNG DN (${erTot}%)`]: row.totalErYear,
    [`TỔNG CỘNG NỘP CƠ QUAN BHXH (${grandTotRate}%)`]: row.totalContributionYear
  }));

  const wb = XLSX.utils.book_new();
  const ws1 = XLSX.utils.json_to_sheet(sheet1Rows);
  const wsSalary = XLSX.utils.json_to_sheet(sheetSalaryRows);
  const ws2 = XLSX.utils.json_to_sheet(sheet2Rows);

  XLSX.utils.book_append_sheet(wb, ws1, `BHXH_12_Thang_${year}`);
  XLSX.utils.book_append_sheet(wb, wsSalary, `Muc_Luong_Dong_12T_${year}`);
  XLSX.utils.book_append_sheet(wb, ws2, `Chi_Tiet_Cac_Quy_${year}`);

  XLSX.writeFile(wb, `Bao_Cao_Dong_BHXH_Ca_Nam_${year}_${companyName.replace(/\s+/g, '_').slice(0, 20)}.xlsx`);
};

/**
 * Trích xuất Nhật Ký Làm Thêm Giờ (OT) ra Excel
 */
export const exportOvertimeLogToExcel = (
  timekeepings: TimekeepingRecord[],
  employees: Employee[],
  settings: SystemSettings,
  month: number,
  year: number
) => {
  const empMap = new Map(employees.map(e => [e.id, e]));
  const depMap = new Map(settings.departments.map(d => [d.id, d.name]));
  const posMap = new Map(settings.positions.map(p => [p.id, p.name]));
  const daysCount = new Date(year, month, 0).getDate();
  const monthKey = `${year}-${String(month).padStart(2, '0')}`;

  const shiftLabelMap: Record<string, string> = {
    ca_hanh_chinh: 'Hành chính (08:00 - 17:00)',
    ca_sang: 'Ca Sáng (06:00 - 14:00)',
    ca_chieu: 'Ca Chiều (14:00 - 22:00)',
    ca_toi: 'Ca Tối (18:00 - 22:00)',
    ca_1: 'Ca 1 (06:00 - 14:00)',
    ca_2: 'Ca 2 (14:00 - 22:00)',
    ca_3: 'Ca 3 (22:00 - 06:00)',
    ca_gay: 'Ca Gãy (10:00 - 14:00 & 17:00 - 21:00)'
  };

  const otRows: any[] = [];
  let stt = 1;

  timekeepings.forEach(tk => {
    const emp = empMap.get(tk.employeeId);
    for (let d = 1; d <= daysCount; d++) {
      const dayData = tk.days?.[d];
      if (!dayData) continue;

      const otNormal = dayData.otNormalHours || 0;
      const otWeekend = dayData.otWeekendHours || 0;
      const otHoliday = dayData.otHolidayHours || 0;
      const totalOt = otNormal + otWeekend + otHoliday;

      if (totalOt > 0 || (dayData.otStartTime && dayData.otEndTime)) {
        const dateStr = `${year}-${String(month).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
        const dayOfWeek = new Date(year, month - 1, d).getDay();
        const dowStr = dayOfWeek === 0 ? 'Chủ nhật' : `Thứ ${dayOfWeek + 1}`;

        otRows.push({
          'STT': stt++,
          'Ngày Thực Hiện': `${String(d).padStart(2, '0')}/${String(month).padStart(2, '0')}/${year}`,
          'Thứ': dowStr,
          'Mã Nhân Viên': emp?.employeeCode || '',
          'Họ và Tên': emp?.fullName || '',
          'Số CCCD': emp?.idCardNumber || '',
          'Phòng Ban': depMap.get(emp?.departmentId || '') || '',
          'Chức Vụ': posMap.get(emp?.positionId || '') || '',
          'Ca Làm Việc Chính': dayData.shift ? (shiftLabelMap[dayData.shift] || dayData.shift) : 'Hành chính',
          'Khung Giờ Làm Thêm (Từ - Đến)': (dayData.otStartTime && dayData.otEndTime)
            ? `${dayData.otStartTime} - ${dayData.otEndTime}`
            : (totalOt > 0 ? `${totalOt} giờ` : '-'),
          'Giờ Bắt Đầu': dayData.otStartTime || '',
          'Giờ Kết Thúc': dayData.otEndTime || '',
          'OT Ngày Thường (h)': otNormal,
          'OT Cuối Tuần (h)': otWeekend,
          'OT Ngày Lễ (h)': otHoliday,
          'Tổng Giờ Tăng Ca (h)': totalOt,
          'Lý Do / Nội Dung Tăng Ca': dayData.otReason || 'Hoàn thành tiến độ công việc',
          'Suất Ăn Tăng Ca': dayData.hadMeal || dayData.mealDinner ? 'Có cơm OT' : 'Không'
        });
      }
    }
  });

  const summaryRows = employees.map((emp, idx) => {
    const tk = timekeepings.find(t => t.employeeId === emp.id && (String(t.month) === monthKey || Number(t.month) === month));
    const otNormal = tk?.totalOtNormalHours || 0;
    const otWeekend = tk?.totalOtWeekendHours || 0;
    const otHoliday = tk?.totalOtHolidayHours || 0;
    const totalOt = otNormal + otWeekend + otHoliday;

    return {
      'STT': idx + 1,
      'Mã Nhân Viên': emp.employeeCode,
      'Số CCCD': emp.idCardNumber || '',
      'Họ và Tên': emp.fullName,
      'Phòng Ban': depMap.get(emp.departmentId) || '',
      'Chức Vụ': posMap.get(emp.positionId) || '',
      'Số Ngày Có Làm Thêm': tk?.days ? Object.values(tk.days).filter(d => (d.otNormalHours || 0) + (d.otWeekendHours || 0) + (d.otHolidayHours || 0) > 0).length : 0,
      'Giờ OT Thường (150%)': otNormal,
      'Giờ OT Cuối Tuần (200%)': otWeekend,
      'Giờ OT Ngày Lễ (300%)': otHoliday,
      'TỔNG GIỜ LÀM THÊM (h)': totalOt,
      'Hạn Mức Miễn Thuế Tháng (40h)': totalOt <= 40 ? 'Trong hạn mức' : `Vượt trần ${(totalOt - 40).toFixed(1)}h`,
      'Ký Xác Nhận': ''
    };
  });

  const wb = XLSX.utils.book_new();
  const ws1 = XLSX.utils.json_to_sheet(otRows.length > 0 ? otRows : [{ 'Thông Báo': 'Không có dữ liệu làm thêm giờ trong tháng' }]);
  const ws2 = XLSX.utils.json_to_sheet(summaryRows);

  XLSX.utils.book_append_sheet(wb, ws1, `Nhat_Ky_OT_Chi_Tiet_T${month}`);
  XLSX.utils.book_append_sheet(wb, ws2, `Tong_Hop_OT_Nhan_Vien_T${month}`);

  XLSX.writeFile(wb, `Nhat_Ky_Lam_Them_Gio_T${month}_${year}.xlsx`);
};

/**
 * Trích xuất Bảng Chấm Công Ăn Ca ra Excel
 */
export const exportMealAttendanceToExcel = (
  timekeepings: TimekeepingRecord[],
  employees: Employee[],
  mealRegistrations: MealRegistration[],
  settings: SystemSettings,
  month: number,
  year: number
) => {
  const depMap = new Map(settings.departments.map(d => [d.id, d.name]));
  const tkMap = new Map(timekeepings.map(t => [t.employeeId, t]));
  const mealMap = new Map(mealRegistrations.map(m => [m.employeeId, m]));
  const daysCount = new Date(year, month, 0).getDate();

  const exemptLimit = settings.taxExemptionRules?.mealExemptMonthlyCap ?? settings.monthlyMealFlatRate ?? 1200000;
  const mealExemptMode = settings.taxExemptionRules?.mealExemptMode || 'capped';

  // Sheet 1: Bảng tổng hợp ăn ca và chi phí
  const summaryRows = employees.map((emp, idx) => {
    const reg = mealMap.get(emp.id);
    const tk = tkMap.get(emp.id);
    const actualMeals = tk?.totalMeals ?? 0;
    const effectivePlan = reg?.mealType || (reg?.planType === 'registered' ? 'canteen' : reg?.planType) || 'canteen';
    const rate = reg?.ratePerMeal ?? reg?.customRatePerMeal ?? settings.standardMealPerDay ?? 35000;
    const flatAmount = reg?.monthlyAllowance ?? reg?.monthlyFlatAmount ?? (settings.monthlyMealFlatRate || 1200000);

    let canteenCost = 0;
    let cashAllowance = 0;
    let totalCost = 0;
    let taxableCash = 0;
    let exemptAmount = 0;

    if (effectivePlan === 'canteen') {
      canteenCost = actualMeals * rate;
      totalCost = canteenCost;
      exemptAmount = canteenCost;
      taxableCash = 0;
    } else if (effectivePlan === 'cash') {
      cashAllowance = reg?.cashMethod === 'by_attendance' ? (actualMeals * rate) : flatAmount;
      totalCost = cashAllowance;
      if (mealExemptMode === 'fully_exempt') {
        exemptAmount = cashAllowance;
        taxableCash = 0;
      } else if (mealExemptMode === 'fully_taxable') {
        exemptAmount = 0;
        taxableCash = cashAllowance;
      } else {
        exemptAmount = Math.min(cashAllowance, exemptLimit);
        taxableCash = Math.max(0, cashAllowance - exemptLimit);
      }
    }

    return {
      'STT': idx + 1,
      'Mã Nhân Viên': emp.employeeCode,
      'Số CCCD': emp.idCardNumber || '',
      'Họ và Tên': emp.fullName,
      'Phòng Ban': depMap.get(emp.departmentId) || '',
      'Hình Thức Ăn': effectivePlan === 'canteen' ? 'Ăn tại bếp' : effectivePlan === 'cash' ? (reg?.cashMethod === 'by_attendance' ? 'Tiền mặt (Chấm công)' : 'Tiền mặt (Tự điền)') : 'Không ăn',
      'Đơn Giá / Suất (đ)': (effectivePlan === 'canteen' || (effectivePlan === 'cash' && reg?.cashMethod === 'by_attendance')) ? rate : 0,
      'Số Bữa Trưa (suất)': tk?.totalMealsLunch || 0,
      'Số Bữa Chiều (suất)': tk?.totalMealsAfternoon || 0,
      'Số Bữa Tối (suất)': tk?.totalMealsDinner || 0,
      'Tổng Suất Thực Ăn': actualMeals,
      'Tiền Ăn Căng Tin (VNĐ)': canteenCost,
      'Tiền Mặt Chi Trả (VNĐ)': cashAllowance,
      'Tổng Chi Phí Ăn Ca (VNĐ)': totalCost,
      'Phần Miễn Thuế TNCN (VNĐ)': exemptAmount,
      [`Chịu Thuế (Vượt ${new Intl.NumberFormat('vi-VN').format(exemptLimit)}đ)`]: taxableCash,
      'Ghi Chú': reg?.note || ''
    };
  });

  // Sheet 2: Chi tiết chấm ăn ca từng ngày (1 -> 31)
  const gridRows = employees.map((emp, idx) => {
    const tk = tkMap.get(emp.id);
    const rowObj: any = {
      'STT': idx + 1,
      'Mã Nhân Viên': emp.employeeCode,
      'Họ và Tên': emp.fullName,
      'Phòng Ban': depMap.get(emp.departmentId) || ''
    };

    for (let d = 1; d <= daysCount; d++) {
      const dayData = tk?.days?.[d];
      let dayVal = '';
      if (dayData) {
        const parts: string[] = [];
        if (dayData.mealLunch) parts.push('Trưa');
        if (dayData.mealAfternoon) parts.push('Chiều');
        if (dayData.mealDinner) parts.push('Tối');
        dayVal = parts.length > 0 ? parts.join('+') : (dayData.hadMeal || dayData.mealEaten ? '1' : '-');
      } else {
        dayVal = '-';
      }
      rowObj[`Ngày ${d}`] = dayVal;
    }

    rowObj['Tổng Số Suất'] = tk?.totalMeals || 0;
    return rowObj;
  });

  const wb = XLSX.utils.book_new();
  const ws1 = XLSX.utils.json_to_sheet(summaryRows);
  const ws2 = XLSX.utils.json_to_sheet(gridRows);

  XLSX.utils.book_append_sheet(wb, ws1, `Tong_Hop_An_Ca_T${month}`);
  XLSX.utils.book_append_sheet(wb, ws2, `Cham_Cong_An_Ca_Chi_Tiet_T${month}`);

  XLSX.writeFile(wb, `Bang_Cham_Cong_An_Ca_T${month}_${year}.xlsx`);
};

/**
 * Trích xuất Nhật Ký Làm Thêm Giờ (OT Chi Tiết) ra Excel
 */
export const exportOvertimeLogsToExcel = (
  timekeepings: TimekeepingRecord[],
  employees: Employee[],
  settings: SystemSettings,
  month: number,
  year: number
) => {
  const depMap = new Map(settings.departments.map(d => [d.id, d.name]));
  const daysInMonth = new Date(year, month, 0).getDate();
  const rows: any[] = [];
  let stt = 1;

  employees.forEach(emp => {
    const tk = timekeepings.find(t => 
      t.employeeId === emp.id && (
        String(t.month) === `${year}-${String(month).padStart(2, '0')}` ||
        (Number(t.month) === month && (!t.year || t.year === year)) ||
        (!t.month && month === settings.currentMonth && year === settings.currentYear)
      )
    );
    if (!tk) return;

    for (let d = 1; d <= daysInMonth; d++) {
      const dayData = tk.days?.[d];
      if (!dayData) continue;

      const otNormal = dayData.otNormalHours || 0;
      const otWeekend = dayData.otWeekendHours || 0;
      const otHoliday = dayData.otHolidayHours || 0;
      const totalOt = otNormal + otWeekend + otHoliday;

      // Chỉ xuất các ngày có làm thêm giờ (hoặc nếu người dùng muốn xuất tất cả các ca có OT)
      if (totalOt <= 0 && !dayData.otStartTime && !dayData.otReason) continue;

      const dateStr = `${year}-${String(month).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
      const dayOfWeek = new Date(year, month - 1, d).getDay();
      const dayNames = ['Chủ nhật', 'Thứ hai', 'Thứ ba', 'Thứ tư', 'Thứ năm', 'Thứ sáu', 'Thứ bảy'];
      const dayOfWeekStr = dayNames[dayOfWeek];

      const otTypeLabel = dayData.otType === 'holiday' || otHoliday > 0
        ? 'Ngày Lễ Tết (300%)'
        : dayData.otType === 'weekend' || otWeekend > 0
        ? 'Ngày Nghỉ Tuần / CN (200%)'
        : 'Ngày Thường (150%)';

      const shiftLabel = dayData.shift === 'ca_sang' ? 'Ca sáng' :
                         dayData.shift === 'ca_chieu' ? 'Ca chiều' :
                         dayData.shift === 'ca_1' ? 'Ca 1' :
                         dayData.shift === 'ca_2' ? 'Ca 2' :
                         dayData.shift === 'ca_3' ? 'Ca 3 (Đêm)' : 'Ca hành chính';

      const isNight = dayData.shift === 'ca_3' || 
                      (dayData.otStartTime && dayData.otStartTime >= '22:00') || 
                      (dayData.otEndTime && dayData.otEndTime <= '06:00');

      rows.push({
        'STT': stt++,
        'Ngày': dateStr,
        'Thứ': dayOfWeekStr,
        'Mã Nhân Viên': emp.employeeCode,
        'Số CCCD': emp.idCardNumber || '—',
        'Họ và Tên': emp.fullName,
        'Phòng Ban': depMap.get(emp.departmentId) || '',
        'Ký Hiệu Công': dayData.symbol || 'X',
        'Ca Làm Việc': shiftLabel,
        'Giờ Bắt Đầu OT': dayData.otStartTime || '—',
        'Giờ Kết Thúc OT': dayData.otEndTime || '—',
        'Số Giờ Tăng Ca (h)': totalOt,
        'Loại Tăng Ca': otTypeLabel,
        'Tăng Ca Đêm (22h - 6h)': isNight ? 'Có' : 'Không',
        'Nội Dung / Lý Do Làm Thêm': dayData.otReason || 'Hoàn thành tiến độ công việc',
        'Suất Ăn Ca': (dayData.hadMeal || dayData.mealLunch || dayData.mealAfternoon || dayData.mealDinner) ? 'Có' : 'Không'
      });
    }
  });

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(rows.length > 0 ? rows : [{
    'Thông báo': `Không có dữ liệu làm thêm giờ (OT) trong tháng ${month}/${year}`
  }]);
  XLSX.utils.book_append_sheet(wb, ws, `Nhat_Ky_OT_T${month}`);
  XLSX.writeFile(wb, `Nhat_Ky_Lam_Them_Gio_OT_T${month}_${year}.xlsx`);
};

// =============================================================================
// BẢNG CHI LƯƠNG (THEO DÕI CÔNG NỢ LƯƠNG): MẪU EXCEL, ĐỌC & KIỂM TRA, XUẤT FILE
// =============================================================================

export interface ParsedDisbursementImportRow {
  rowIndex: number;
  selected: boolean;
  paymentDate: string; // YYYY-MM-DD
  rawPaymentDate: string;
  payrollMonth: string; // YYYY-MM
  rawPayrollMonth: string;
  payrollMonthMissing: boolean;
  employeeCodeFromExcel: string;
  idCardNumberFromExcel: string;
  fullNameFromExcel: string;
  departmentFromExcel: string;
  excelNetSalary?: number;
  paidAmount: number;
  paymentMethod: DisbursementPaymentMethod;
  referenceCode: string;
  note: string;
  // Kết quả đối chiếu nhân viên hệ thống
  matchedEmployeeId: string;
  matchedByCodeId: string;
  matchedByCccdId: string;
  matchConflict: boolean; // Mã NV và Số CCCD trỏ đến 2 người khác nhau!
  nameMismatch: boolean; // Họ tên Excel khác Họ tên hệ thống
  departmentMismatch: boolean; // Phòng ban Excel khác Phòng ban hệ thống
}

const parseExcelMoneyAmount = (rawVal: unknown, formattedVal: unknown): number => {
  if (typeof rawVal === 'number' && Number.isFinite(rawVal)) {
    return Math.round(rawVal);
  }
  const str = String(formattedVal || rawVal || '').trim();
  if (!str) return 0;
  // Loại bỏ đơn vị tiền tệ và khoảng trắng
  let cleaned = str.replace(/[^\d.,-]/g, '');
  if (!cleaned) return 0;
  // Xử lý dạng "12.500.000" hoặc "12,500,000" hoặc "12,500,000.00"
  const lastDot = cleaned.lastIndexOf('.');
  const lastComma = cleaned.lastIndexOf(',');
  if (lastDot !== -1 && lastComma !== -1) {
    if (lastDot > lastComma) {
      cleaned = cleaned.replace(/,/g, '');
    } else {
      cleaned = cleaned.replace(/\./g, '').replace(/,/g, '.');
    }
  } else if (lastDot !== -1) {
    const parts = cleaned.split('.');
    if (parts.length > 2 || (parts[1] && parts[1].length === 3)) {
      cleaned = cleaned.replace(/\./g, '');
    }
  } else if (lastComma !== -1) {
    const parts = cleaned.split(',');
    if (parts.length > 2 || (parts[1] && parts[1].length === 3)) {
      cleaned = cleaned.replace(/,/g, '');
    } else {
      cleaned = cleaned.replace(/,/g, '.');
    }
  }
  const num = Number(cleaned);
  return Number.isFinite(num) ? Math.round(num) : 0;
};

const parseExcelPayrollMonthLoose = (rawVal: unknown, formattedVal: unknown): string => {
  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    return rawVal.toISOString().slice(0, 7);
  }
  if (typeof rawVal === 'number' && rawVal > 1000 && rawVal < 100000) {
    const utcDays = Math.floor(rawVal - 25569);
    const d = new Date(utcDays * 86400 * 1000);
    if (!isNaN(d.getTime())) return d.toISOString().slice(0, 7);
  }
  const str = String(formattedVal || rawVal || '').trim();
  if (!str) return '';
  const cleaned = stripViAccents(normalizeExcelKey(str));
  // "thang 09/2026" hoặc "t9/2026"
  const tmy = cleaned.match(/(?:thang|t)\s*(\d{1,2})\s*[-/]\s*(\d{4})/);
  if (tmy) return `${tmy[2]}-${tmy[1].padStart(2, '0')}`;
  const ym = str.match(/^(\d{4})[-/](\d{1,2})(?:[-/]\d{1,2})?$/);
  if (ym) return `${ym[1]}-${ym[2].padStart(2, '0')}`;
  const my = str.match(/^(\d{1,2})[-/](\d{4})$/);
  if (my) return `${my[2]}-${my[1].padStart(2, '0')}`;
  const dmy = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
  if (dmy) return `${dmy[3]}-${dmy[2].padStart(2, '0')}`;
  return '';
};

const compareViNamesNormalized = (a: string, b: string): boolean => {
  const na = stripViAccents(normalizeExcelKey(a)).replace(/[^a-z0-9 ]/g, '').replace(/\s+/g, ' ').trim();
  const nb = stripViAccents(normalizeExcelKey(b)).replace(/[^a-z0-9 ]/g, '').replace(/\s+/g, ' ').trim();
  if (!na || !nb) return true;
  return na === nb;
};

const evaluateDisbursementEmployeeMatch = (
  codeRaw: string,
  cccdRaw: string,
  nameRaw: string,
  deptRaw: string,
  employees: Employee[],
  departments: Department[]
) => {
  const codeNorm = codeRaw.trim().toLowerCase();
  const cccdNorm = cccdRaw.trim().replace(/\s+/g, '');

  const byCode = codeNorm
    ? employees.find(e => (e.employeeCode || '').trim().toLowerCase() === codeNorm)
    : undefined;
  const byCccdMatches = cccdNorm
    ? employees.filter(e => (e.idCardNumber || '').trim().replace(/\s+/g, '') === cccdNorm)
    : [];
  const byCccd =
    byCccdMatches.length === 1
      ? byCccdMatches[0]
      : byCccdMatches.length > 1
      ? (byCode && byCccdMatches.some(e => e.id === byCode.id)
          ? byCode
          : byCccdMatches.find(e => nameRaw && compareViNamesNormalized(e.fullName, nameRaw)) || byCccdMatches[0])
      : undefined;

  const matchConflict = Boolean(byCode && byCccd && byCode.id !== byCccd.id);
  // Ưu tiên khớp theo Số CCCD nếu có, sau đó theo Mã NV
  const matchedEmp = matchConflict ? byCccd : (byCccd || byCode);

  const nameMismatch = Boolean(matchedEmp && nameRaw.trim() && !compareViNamesNormalized(matchedEmp.fullName, nameRaw));

  let departmentMismatch = false;
  if (matchedEmp && deptRaw.trim()) {
    const depNorm = stripViAccents(normalizeExcelKey(deptRaw));
    const empDep = departments.find(d => d.id === matchedEmp.departmentId);
    if (empDep) {
      const empDepName = stripViAccents(normalizeExcelKey(empDep.name));
      const empDepCode = stripViAccents(normalizeExcelKey(empDep.code));
      const matchesDep =
        depNorm === empDepName ||
        depNorm === empDepCode ||
        depNorm.includes(empDepName) ||
        empDepName.includes(depNorm);
      if (!matchesDep) {
        departmentMismatch = true;
      }
    }
  }

  return {
    matchedEmployeeId: matchedEmp?.id || '',
    matchedByCodeId: byCode?.id || '',
    matchedByCccdId: byCccd?.id || '',
    matchConflict,
    nameMismatch,
    departmentMismatch
  };
};

/**
 * Tải file Excel mẫu Bảng Chi Lương (định dạng text cho Mã NV, CCCD, Ngày chi, Kỳ lương).
 * Nếu đã có danh sách nhân sự, điền sẵn thông tin thật & công nợ tháng hiện hành để đối chiếu nhanh.
 */
export const downloadDisbursementTemplate = (
  employees: Employee[],
  settings: SystemSettings,
  currentMonthNetMap?: Map<string, number>,
  remainingDebtMap?: Map<string, number>
) => {
  const depMap = new Map((settings.departments || []).map(d => [d.id, d.name]));
  const todayStr = new Date().toISOString().slice(0, 10);
  const currentMonthKey = `${settings.currentYear}-${String(settings.currentMonth).padStart(2, '0')}`;

  const activeEmps = employees.filter(e => e.workStatus !== 'resigned');
  const rows = activeEmps.length > 0
    ? activeEmps.map(emp => {
        const netVal = currentMonthNetMap?.get(emp.id) ?? 0;
        const remainVal = remainingDebtMap?.get(emp.id) ?? netVal;
        return {
          'Ngày Chi Lương (YYYY-MM-DD)': todayStr,
          'Kỳ Lương (YYYY-MM)': currentMonthKey,
          'Mã Nhân Viên': emp.employeeCode,
          'Số CCCD': emp.idCardNumber || '',
          'Họ Tên Người Lao Động': emp.fullName,
          'Phòng Ban': depMap.get(emp.departmentId) || '',
          'Lương Thực Lĩnh (Tham chiếu)': netVal,
          'Số Tiền Đã Thanh Toán': remainVal > 0 ? remainVal : 0,
          'Hình Thức Chi Trả': 'Chuyển khoản',
          'Số Chứng Từ / UNC': '',
          'Ghi Chú': `Chi lương kỳ ${currentMonthKey}`
        };
      })
    : [
        {
          'Ngày Chi Lương (YYYY-MM-DD)': todayStr,
          'Kỳ Lương (YYYY-MM)': currentMonthKey,
          'Mã Nhân Viên': '',
          'Số CCCD': '',
          'Họ Tên Người Lao Động': '',
          'Phòng Ban': '',
          'Lương Thực Lĩnh (Tham chiếu)': 0,
          'Số Tiền Đã Thanh Toán': 0,
          'Hình Thức Chi Trả': 'Chuyển khoản',
          'Số Chứng Từ / UNC': '',
          'Ghi Chú': 'Điền thông tin chi lương theo đúng Mã NV & Số CCCD'
        }
      ];

  const ws = XLSX.utils.json_to_sheet(rows);
  setWorksheetTextColumns(ws, [
    'Ngày Chi Lương (YYYY-MM-DD)',
    'Kỳ Lương (YYYY-MM)',
    'Mã Nhân Viên',
    'Số CCCD'
  ]);
  ws['!cols'] = [
    { wch: 24 },
    { wch: 18 },
    { wch: 15 },
    { wch: 18 },
    { wch: 26 },
    { wch: 22 },
    { wch: 22 },
    { wch: 22 },
    { wch: 16 },
    { wch: 18 },
    { wch: 28 }
  ];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Mau_Bang_Chi_Luong');
  XLSX.writeFile(wb, `Mau_Bang_Chi_Luong_${settings.currentMonth}_${settings.currentYear}.xlsx`);
};

/**
 * Đọc file Excel Bảng Chi Lương để đưa vào bảng kiểm tra thông tin lao động trước khi lưu.
 */
export const readDisbursementExcel = async (
  file: File,
  employees: Employee[],
  departments: Department[],
  defaultMonthKey: string
): Promise<ParsedDisbursementImportRow[]> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];

        const matrix = XLSX.utils.sheet_to_json<any[]>(worksheet, { header: 1, defval: '' });
        let headerRowIdx = 0;
        const headerHints = [
          'ngay chi',
          'ngay thanh toan',
          'ma nv',
          'ma nhan vien',
          'cccd',
          'can cuoc',
          'ho ten',
          'thanh toan',
          'tien chi',
          'chi luong',
          'thuc linh',
          'ky luong'
        ];
        for (let r = 0; r < Math.min(matrix.length, 10); r++) {
          const rowCells = (matrix[r] || []).map(cell => cleanHeaderKey(cell));
          const hitCount = rowCells.filter(c => headerHints.some(h => c.includes(h))).length;
          if (hitCount >= 2) {
            headerRowIdx = r;
            break;
          }
        }

        const jsonRaw = XLSX.utils.sheet_to_json<Record<string, any>>(worksheet, { range: headerRowIdx, raw: true, defval: '' });
        const jsonFormatted = XLSX.utils.sheet_to_json<Record<string, any>>(worksheet, { range: headerRowIdx, raw: false, defval: '' });

        const extractField = (
          rawRow: Record<string, any>,
          fmtRow: Record<string, any>,
          aliases: string[],
          preferFormatted = false
        ): { raw: any; formatted: string } => {
          const rawKeys = Object.keys(rawRow);
          let matchedKey: string | undefined;
          for (const alias of aliases) {
            const aliasNorm = normalizeExcelKey(alias);
            matchedKey = rawKeys.find(rk => normalizeExcelKey(rk) === aliasNorm);
            if (matchedKey !== undefined) break;
          }
          if (matchedKey === undefined) {
            for (const alias of aliases) {
              const aliasClean = cleanHeaderKey(alias);
              matchedKey = rawKeys.find(rk => cleanHeaderKey(rk) === aliasClean);
              if (matchedKey !== undefined) break;
            }
          }
          if (matchedKey === undefined) {
            for (const alias of aliases) {
              const aliasClean = cleanHeaderKey(alias);
              matchedKey = rawKeys.find(rk => cleanHeaderKey(rk).includes(aliasClean));
              if (matchedKey !== undefined) break;
            }
          }
          if (matchedKey === undefined) return { raw: '', formatted: '' };
          const rawVal = rawRow[matchedKey];
          const fmtVal = fmtRow?.[matchedKey];
          const fmtStr = fmtVal !== undefined && fmtVal !== null ? String(fmtVal).trim() : '';
          const rawStr = rawVal !== undefined && rawVal !== null ? String(rawVal).trim() : '';
          if (preferFormatted) {
            const usableFmt = fmtStr && !/e\+/i.test(fmtStr) ? fmtStr : rawStr;
            return { raw: rawVal, formatted: usableFmt };
          }
          return { raw: rawVal, formatted: fmtStr || rawStr };
        };

        const results: ParsedDisbursementImportRow[] = [];

        jsonRaw.forEach((rawRow, idx) => {
          const fmtRow = jsonFormatted[idx] || {};

          const payDateF = extractField(rawRow, fmtRow, [
            'Ngày Chi Lương (YYYY-MM-DD)',
            'Ngày chi lương',
            'Ngày thanh toán',
            'Ngày trả lương',
            'Ngày chi',
            'Ngày chứng từ',
            'Ngày',
            'Payment Date'
          ]);
          const monthF = extractField(rawRow, fmtRow, [
            'Kỳ Lương (YYYY-MM)',
            'Kỳ lương',
            'Tháng lương',
            'Kỳ thanh toán',
            'Tháng chi',
            'Tháng',
            'Payroll Month',
            'Month'
          ]);
          const codeF = extractField(rawRow, fmtRow, [
            'Mã Nhân Viên',
            'Mã NV',
            'Ma NV',
            'Employee Code',
            'Code'
          ], true);
          const cccdF = extractField(rawRow, fmtRow, [
            'Số CCCD',
            'Số Căn Cước',
            'Số căn cước công dân',
            'CCCD',
            'CMND',
            'CCCD/CMND',
            'ID Card'
          ], true);
          const nameF = extractField(rawRow, fmtRow, [
            'Họ Tên Người Lao Động',
            'Họ và Tên Người Lao Động',
            'Họ và tên',
            'Họ tên',
            'Tên nhân viên',
            'Tên NLĐ',
            'Người lao động',
            'Full Name'
          ]);
          const deptF = extractField(rawRow, fmtRow, [
            'Phòng Ban',
            'Bộ Phận',
            'Đơn Vị',
            'Department'
          ]);
          const netF = extractField(rawRow, fmtRow, [
            'Lương Thực Lĩnh (Tham chiếu)',
            'Lương thực lĩnh các tháng',
            'Lương thực lĩnh',
            'Thực lĩnh',
            'Thực lãnh',
            'Net Salary'
          ]);
          const paidF = extractField(rawRow, fmtRow, [
            'Số Tiền Đã Thanh Toán',
            'Số tiền chi lương',
            'Số tiền chi',
            'Số tiền thanh toán',
            'Đã thanh toán',
            'Tiền chi lương',
            'Chi lương',
            'Thanh toán',
            'Paid Amount',
            'Amount'
          ]);
          const methodF = extractField(rawRow, fmtRow, [
            'Hình Thức Chi Trả',
            'Hình thức thanh toán',
            'Hình thức',
            'Phương thức',
            'Payment Method'
          ]);
          const refF = extractField(rawRow, fmtRow, [
            'Số Chứng Từ / UNC',
            'Số chứng từ',
            'Số UNC',
            'UNC',
            'Phiếu chi',
            'Mã giao dịch',
            'Reference'
          ], true);
          const noteF = extractField(rawRow, fmtRow, [
            'Ghi Chú',
            'Diễn Giải',
            'Nội Dung',
            'Note'
          ]);

          // Bỏ qua dòng hoàn toàn trống
          const isEmpty =
            !codeF.formatted &&
            !cccdF.formatted &&
            !nameF.formatted &&
            !paidF.formatted &&
            !String(paidF.raw || '').trim();
          if (isEmpty) return;

          const parsedPaymentDate = parseExcelDate(payDateF.raw, payDateF.formatted, '');
          const parsedMonth = parseExcelPayrollMonthLoose(monthF.raw, monthF.formatted);
          const payrollMonthMissing = !parsedMonth;
          const paidAmount = parseExcelMoneyAmount(paidF.raw, paidF.formatted);
          const excelNetVal = netF.formatted || String(netF.raw || '').trim()
            ? parseExcelMoneyAmount(netF.raw, netF.formatted)
            : undefined;
          const methodNorm = stripViAccents(normalizeExcelKey(methodF.formatted));
          const paymentMethod: DisbursementPaymentMethod =
            methodNorm.includes('tien mat') || methodNorm === 'tm' || methodNorm === 'cash'
              ? 'cash'
              : 'transfer';

          const cleanCode = codeF.formatted.trim();
          const cleanCccd = cccdF.formatted.replace(/\s+/g, '').trim();
          const cleanName = nameF.formatted.trim();
          const cleanDept = deptF.formatted.trim();

          const matchInfo = evaluateDisbursementEmployeeMatch(
            cleanCode,
            cleanCccd,
            cleanName,
            cleanDept,
            employees,
            departments
          );

          results.push({
            rowIndex: headerRowIdx + idx + 2,
            selected: true,
            paymentDate: parsedPaymentDate,
            rawPaymentDate: payDateF.formatted,
            payrollMonth: parsedMonth || defaultMonthKey,
            rawPayrollMonth: monthF.formatted,
            payrollMonthMissing,
            employeeCodeFromExcel: cleanCode,
            idCardNumberFromExcel: cleanCccd,
            fullNameFromExcel: cleanName,
            departmentFromExcel: cleanDept,
            excelNetSalary: excelNetVal,
            paidAmount,
            paymentMethod,
            referenceCode: refF.formatted.trim(),
            note: noteF.formatted.trim(),
            ...matchInfo
          });
        });

        resolve(results);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = () => reject(new Error('Không thể đọc file Excel chi lương.'));
    reader.readAsArrayBuffer(file);
  });
};

/**
 * Xuất Bảng Chi Lương & Tổng Hợp Công Nợ Lương ra file Excel gồm 2 sheet.
 */
export const exportDisbursementsToExcel = (
  detailRows: Array<{
    paymentDate: string;
    payrollMonth: string;
    employeeCode: string;
    idCardNumber: string;
    fullName: string;
    departmentName: string;
    monthNetSalary: number;
    paidAmount: number;
    remainingAfterPayment: number;
    paymentMethodLabel: string;
    referenceCode: string;
    note: string;
  }>,
  summaryRows: Array<{
    employeeCode: string;
    idCardNumber: string;
    fullName: string;
    departmentName: string;
    monthsBreakdown: string;
    totalNetSalary: number;
    totalPaidAmount: number;
    remainingAmount: number;
    lastPaymentDate: string;
    statusLabel: string;
  }>,
  periodLabel: string
) => {
  const wb = XLSX.utils.book_new();

  const detailSheetData = detailRows.map((r, i) => ({
    'STT': i + 1,
    'Ngày Chi Lương': r.paymentDate,
    'Kỳ Lương': r.payrollMonth,
    'Mã Nhân Viên': r.employeeCode,
    'Số CCCD': r.idCardNumber,
    'Họ Tên Người Lao Động': r.fullName,
    'Phòng Ban': r.departmentName,
    'Lương Thực Lĩnh Kỳ': r.monthNetSalary,
    'Số Tiền Đã Thanh Toán': r.paidAmount,
    'Lương Còn Phải Thanh Toán': r.remainingAfterPayment,
    'Hình Thức': r.paymentMethodLabel,
    'Số Chứng Từ / UNC': r.referenceCode,
    'Ghi Chú': r.note
  }));
  const wsDetail = XLSX.utils.json_to_sheet(detailSheetData);
  setWorksheetTextColumns(wsDetail, ['Số CCCD', 'Mã Nhân Viên', 'Ngày Chi Lương', 'Kỳ Lương']);
  XLSX.utils.book_append_sheet(wb, wsDetail, 'Chi_Tiet_Chi_Luong');

  const summarySheetData = summaryRows.map((r, i) => ({
    'STT': i + 1,
    'Mã Nhân Viên': r.employeeCode,
    'Số CCCD': r.idCardNumber,
    'Họ Tên Người Lao Động': r.fullName,
    'Phòng Ban': r.departmentName,
    'Lương Thực Lĩnh Các Tháng': r.monthsBreakdown,
    'Tổng Lương Thực Lĩnh': r.totalNetSalary,
    'Tổng Đã Thanh Toán': r.totalPaidAmount,
    'Số Tiền Còn Phải Thanh Toán': r.remainingAmount,
    'Ngày Chi Gần Nhất': r.lastPaymentDate,
    'Trạng Thái Công Nợ': r.statusLabel
  }));
  const wsSummary = XLSX.utils.json_to_sheet(summarySheetData);
  setWorksheetTextColumns(wsSummary, ['Số CCCD', 'Mã Nhân Viên', 'Ngày Chi Gần Nhất']);
  XLSX.utils.book_append_sheet(wb, wsSummary, 'Cong_No_Luong_NV');

  XLSX.writeFile(wb, `Bang_Chi_Luong_Cong_No_${periodLabel}.xlsx`);
};


