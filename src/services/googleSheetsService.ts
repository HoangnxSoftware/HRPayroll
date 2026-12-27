import { getAccessToken, invalidateGoogleToken, notifyGoogleNetworkError } from './authService';
import { EMPTY_SETTINGS } from '../data/initialData';
import {
  SystemSettings,
  Employee,
  Dependent,
  InsuranceRecord,
  MealRegistration,
  SpecialAllowance,
  AllowanceCatalogItem,
  AllowanceType,
  TimekeepingRecord,
  PayrollRecord,
  Department,
  Position,
  Holiday,
  TaxBracket,
  FixedDaysOffPolicy,
  SalaryCalculationBasis,
  WorkHistoryItem,
  InsuranceSalaryHistory,
  DependentDeductionPeriod,
  AppUser,
  UserRole,
  RolePermissions,
  InsuranceRatePeriod,
  OvertimeRatePeriod,
  FamilyDeductionPeriod,
  TaxBracketPeriod,
  TaxWithholdingPeriod,
  TaxExemptionPeriod,
  TaxCalculationMethod,
  PaymentStatus,
  ActivityLogEntry,
  SalaryDisbursement
} from '../types';
import {
  normalizeToMonthKey,
  calculateStandardDaysFromPolicy
} from '../utils/payrollCalculator';
import { buildDepartmentHierarchy, normalizeDepartmentLevels } from '../utils/departmentHelper';
import { hashPasswordForStorage } from '../utils/passwordUtils';

export interface FullPayrollData {
  settings: SystemSettings;
  employees: Employee[];
  dependents: Dependent[];
  insurances: InsuranceRecord[];
  mealRegistrations: MealRegistration[];
  specialAllowances: SpecialAllowance[];
  timekeepings: TimekeepingRecord[];
  payrolls: PayrollRecord[];
  salaryDisbursements?: SalaryDisbursement[];
  users?: AppUser[];
  activityLogs?: ActivityLogEntry[];
}

export interface DriveSpreadsheetItem {
  id: string;
  name: string;
  webViewLink?: string;
  modifiedTime?: string;
  ownerEmail?: string;
  companyName?: string;
  taxCode?: string;
}

export interface NewCompanyInput {
  companyName: string;
  taxCode?: string;
  directorName?: string;
  chiefAccountantName?: string;
  address?: string;
  phoneNumber?: string;
  currentYear?: number;
  currentMonth?: number;
}

// Track which Google Spreadsheet has completed full download/hydration in the active runtime session
export interface HydratedSnapshotMeta {
  spreadsheetId: string;
  hydratedAt: number;
  complete: boolean;
  employeeCount: number;
  dependentCount: number;
  timekeepingCount: number;
  hasCompanyName: boolean;
}

let hydratedSpreadsheetId: string | null = null;
let hydratedAtTimestamp: number | null = null;
let hydratedSnapshot: HydratedSnapshotMeta | null = null;

export const markSpreadsheetHydrated = (
  spreadsheetId: string | null,
  hydrated: boolean,
  snapshot?: Partial<Omit<HydratedSnapshotMeta, 'spreadsheetId' | 'hydratedAt' | 'complete'>>
): void => {
  if (!hydrated || !spreadsheetId) {
    hydratedSpreadsheetId = null;
    hydratedAtTimestamp = null;
    hydratedSnapshot = null;
    return;
  }
  const cleanId = extractSpreadsheetId(spreadsheetId);
  hydratedSpreadsheetId = cleanId;
  hydratedAtTimestamp = Date.now();
  const prevSame = hydratedSnapshot && hydratedSnapshot.spreadsheetId === cleanId ? hydratedSnapshot : null;
  hydratedSnapshot = {
    spreadsheetId: cleanId,
    hydratedAt: hydratedAtTimestamp,
    complete: true,
    employeeCount: snapshot?.employeeCount ?? prevSame?.employeeCount ?? 0,
    dependentCount: snapshot?.dependentCount ?? prevSame?.dependentCount ?? 0,
    timekeepingCount: snapshot?.timekeepingCount ?? prevSame?.timekeepingCount ?? 0,
    hasCompanyName: snapshot?.hasCompanyName ?? prevSame?.hasCompanyName ?? false
  };
};

export const isSpreadsheetHydrated = (spreadsheetId?: string | null): boolean => {
  if (!hydratedSpreadsheetId || !hydratedAtTimestamp || !hydratedSnapshot?.complete) return false;
  if (!spreadsheetId) return true;
  return hydratedSpreadsheetId === extractSpreadsheetId(spreadsheetId);
};

export const getHydratedSpreadsheetId = (): string | null => hydratedSpreadsheetId;

export const getHydratedSnapshotMeta = (spreadsheetId?: string | null): HydratedSnapshotMeta | null => {
  if (!hydratedSnapshot || !hydratedSnapshot.complete) return null;
  if (spreadsheetId && hydratedSnapshot.spreadsheetId !== extractSpreadsheetId(spreadsheetId)) {
    return null;
  }
  return hydratedSnapshot;
};

export const SHEET_NAMES = [
  'HeThong_CaiDat',
  'DanhMuc_PhongBan',
  'DanhMuc_ChucVu',
  'NgayNghi_LeTet',
  'BieuThue_TNCN',
  'DanhSach_NhanVien',
  'QuaTrinh_LamViec',
  'QuaTrinh_BHXH',
  'NguoiPhuThuoc',
  'QuaTrinh_GiamTruNPT',
  'BaoHiemXaHoi',
  'DangKy_AnCa',
  'DanhMuc_PhuCap',
  'PhuCap_DacThu',
  'Bang_ChamCong',
  'Bang_ThanhToanLuong',
  'Bang_ChiLuong',
  'TaiKhoan_NguoiDung',
  'NgayCongChuan_Thang',
  'CauHinh_TyLeBHXH',
  'CauHinh_LuongThue_ThoiDiem',
  'TuyChon_ThueTNCN_Thang',
  'NhatKy_HoatDong'
];

/** Tên thư mục quản lý tập trung cơ sở dữ liệu trên Google Drive */
export const GOOGLE_DRIVE_FOLDER_NAME = 'HR-Salary';

export interface DriveFolderInfo {
  id: string;
  name: string;
  webViewLink?: string;
}

/**
 * Tìm hoặc tự động tạo mới thư mục HR-Salary trên Google Drive nếu chưa tồn tại.
 * Đảm bảo mọi cơ sở dữ liệu đều được quản lý tập trung tại thư mục này.
 */
export const getOrCreateHRSalaryFolder = async (authToken?: string): Promise<DriveFolderInfo> => {
  const token = authToken || await getAccessToken();
  if (!token) throw new Error('Chưa đăng nhập Google hoặc phiên làm việc đã hết hạn.');

  // 1. Tìm thư mục HR-Salary đã có trên Google Drive
  try {
    const query = encodeURIComponent(
      `name = '${GOOGLE_DRIVE_FOLDER_NAME}' and mimeType = 'application/vnd.google-apps.folder' and trashed = false`
    );
    const searchRes = await fetch(
      `https://www.googleapis.com/drive/v3/files?q=${query}&fields=files(id,name,webViewLink)&pageSize=5`,
      { headers: { Authorization: `Bearer ${token}` } }
    );

    if (searchRes.ok) {
      const searchData = await searchRes.json();
      if (searchData.files && searchData.files.length > 0) {
        const folder = searchData.files[0];
        return {
          id: folder.id,
          name: folder.name,
          webViewLink: folder.webViewLink || `https://drive.google.com/drive/folders/${folder.id}`
        };
      }
    }
  } catch (err) {
    console.warn('Lỗi kiểm tra thư mục HR-Salary trên Drive, sẽ tiến hành tạo mới:', err);
  }

  // 2. Chưa có thư mục HR-Salary -> Tự động khởi tạo thư mục này trên Drive
  const createFolderRes = await fetch('https://www.googleapis.com/drive/v3/files', {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({
      name: GOOGLE_DRIVE_FOLDER_NAME,
      mimeType: 'application/vnd.google-apps.folder',
      description: 'Thư mục quản lý tập trung cơ sở dữ liệu Bảng Lương & Nhân Sự HR-Salary'
    })
  });

  if (!createFolderRes.ok) {
    const errText = await createFolderRes.text();
    throw new Error(`Không thể khởi tạo thư mục '${GOOGLE_DRIVE_FOLDER_NAME}' trên Google Drive: ${errText}`);
  }

  const createdFolder = await createFolderRes.json();
  return {
    id: createdFolder.id,
    name: createdFolder.name || GOOGLE_DRIVE_FOLDER_NAME,
    webViewLink: createdFolder.webViewLink || `https://drive.google.com/drive/folders/${createdFolder.id}`
  };
};

/**
 * Di chuyển hoặc gắn bảng tính vào thư mục HR-Salary để đảm bảo tập trung dữ liệu
 */
export const moveSpreadsheetToFolder = async (
  fileId: string,
  targetFolderId: string,
  token: string
): Promise<boolean> => {
  try {
    const getRes = await fetch(`https://www.googleapis.com/drive/v3/files/${fileId}?fields=id,parents`, {
      headers: { Authorization: `Bearer ${token}` }
    });

    if (!getRes.ok) {
      console.warn('Không thể đọc thông tin thư mục cha của file:', await getRes.text());
      return false;
    }

    const data = await getRes.json();
    const currentParents: string[] = data.parents || [];

    // Nếu file đã nằm trong thư mục đích thì giữ nguyên
    if (currentParents.includes(targetFolderId)) {
      return true;
    }

    const removeParents = currentParents.join(',');
    const url = `https://www.googleapis.com/drive/v3/files/${fileId}?addParents=${targetFolderId}${
      removeParents ? `&removeParents=${encodeURIComponent(removeParents)}` : ''
    }&fields=id,parents`;

    const patchRes = await fetch(url, {
      method: 'PATCH',
      headers: {
        Authorization: `Bearer ${token}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({})
    });

    return patchRes.ok;
  } catch (error) {
    console.warn('Lỗi khi chuyển file vào thư mục HR-Salary:', error);
    return false;
  }
};

/**
 * Đảm bảo bảng tính được liên kết nằm trong thư mục HR-Salary
 */
export const ensureSpreadsheetInHRSalaryFolder = async (
  spreadsheetId: string
): Promise<{ folder: DriveFolderInfo; moved: boolean }> => {
  const token = await getAccessToken();
  if (!token) throw new Error('Chưa đăng nhập Google hoặc phiên làm việc đã hết hạn.');

  const cleanId = extractSpreadsheetId(spreadsheetId);
  const folder = await getOrCreateHRSalaryFolder(token);

  const fileRes = await fetch(`https://www.googleapis.com/drive/v3/files/${cleanId}?fields=id,parents`, {
    headers: { Authorization: `Bearer ${token}` }
  });

  if (fileRes.ok) {
    const data = await fileRes.json();
    const parents = data.parents || [];
    if (!parents.includes(folder.id)) {
      const moved = await moveSpreadsheetToFolder(cleanId, folder.id, token);
      return { folder, moved };
    }
  }

  return { folder, moved: false };
};

/**
 * Tìm hoặc tạo mới Spreadsheet trong thư mục HR-Salary trên Google Drive
 */
export const getOrCreateSpreadsheet = async (title: string): Promise<{ id: string; url: string; folderId: string }> => {
  const token = await getAccessToken();
  if (!token) throw new Error('Chưa đăng nhập Google hoặc phiên làm việc đã hết hạn.');

  // 1. Tự động kiểm tra hoặc khởi tạo thư mục HR-Salary nếu chưa có
  const folder = await getOrCreateHRSalaryFolder(token);

  // 2. Tìm file đã có trong chính thư mục HR-Salary
  try {
    const queryInFolder = encodeURIComponent(
      `'${folder.id}' in parents and name = '${title.replace(/'/g, "\\'")}' and mimeType = 'application/vnd.google-apps.spreadsheet' and trashed = false`
    );
    const searchRes = await fetch(`https://www.googleapis.com/drive/v3/files?q=${queryInFolder}&fields=files(id,name,webViewLink)`, {
      headers: { Authorization: `Bearer ${token}` }
    });

    if (searchRes.ok) {
      const searchData = await searchRes.json();
      if (searchData.files && searchData.files.length > 0) {
        const file = searchData.files[0];
        return {
          id: file.id,
          url: file.webViewLink || `https://docs.google.com/spreadsheets/d/${file.id}/edit`,
          folderId: folder.id
        };
      }
    }

    // 3. Nếu chưa có trong HR-Salary, kiểm tra file ở ngoài; nếu có thì chuyển vào HR-Salary để tập trung quản lý
    const queryGeneral = encodeURIComponent(
      `name = '${title.replace(/'/g, "\\'")}' and mimeType = 'application/vnd.google-apps.spreadsheet' and trashed = false`
    );
    const generalRes = await fetch(`https://www.googleapis.com/drive/v3/files?q=${queryGeneral}&fields=files(id,name,webViewLink,parents)`, {
      headers: { Authorization: `Bearer ${token}` }
    });
    if (generalRes.ok) {
      const generalData = await generalRes.json();
      if (generalData.files && generalData.files.length > 0) {
        const existingFile = generalData.files[0];
        await moveSpreadsheetToFolder(existingFile.id, folder.id, token);
        return {
          id: existingFile.id,
          url: existingFile.webViewLink || `https://docs.google.com/spreadsheets/d/${existingFile.id}/edit`,
          folderId: folder.id
        };
      }
    }
  } catch (err) {
    console.warn('Lỗi tìm kiếm file cũ, sẽ khởi tạo mới trong HR-Salary:', err);
  }

  // 4. Tạo mới Spreadsheet với đầy đủ tất cả các sheet tabs
  const createRes = await fetch('https://sheets.googleapis.com/v4/spreadsheets', {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({
      properties: {
        title
      },
      sheets: SHEET_NAMES.map(name => ({
        properties: { title: name }
      }))
    })
  });

  if (!createRes.ok) {
    const errorText = await createRes.text();
    throw new Error(`Tạo Google Spreadsheet thất bại: ${errorText}`);
  }

  const createdData = await createRes.json();
  const id = createdData.spreadsheetId;
  const url = createdData.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${id}/edit`;

  // 5. Chuyển bảng tính mới vào thư mục HR-Salary
  await moveSpreadsheetToFolder(id, folder.id, token);

  return { id, url, folderId: folder.id };
};

/**
 * Đảm bảo 100% dữ liệu đồng bộ lên Google Drive / Sheets được định dạng theo dạng TEXT thuần túy.
 * Mọi giá trị số, ngày tháng, mã số định danh, CCCD, MST, tỷ lệ % đều được ép kiểu string.
 */
export const sanitizeValues = (rows: any[][]): string[][] => {
  return rows.map(row =>
    row.map(val => {
      if (val === undefined || val === null) return '';
      return String(val);
    })
  );
};

/**
 * Đồng bộ toàn bộ dữ liệu ứng dụng lên Google Sheets
 * Toàn bộ dữ liệu được định dạng dạng TEXT (Plain Text) trên Google Sheets
 */
export const exportDataToGoogleSheets = async (
  spreadsheetId: string,
  data: FullPayrollData,
  options?: { allowInitialCreation?: boolean; allowEmptyEmployeeOverwrite?: boolean }
): Promise<{ totalUpdatedCells: number; modifiedTime: string | null }> => {
  // Ngăn chặn đồng bộ khi đang ở chế độ Dữ liệu mẫu nội bộ để bảo vệ Google Sheets
  const isDemo = localStorage.getItem('payroll_is_demo_mode') === 'true';
  if (isDemo) {
    throw new Error('Hệ thống đang hoạt động ở chế độ "Dữ liệu mẫu nội bộ". Tính năng đồng bộ lên Google Sheets đã bị khóa nhằm tránh ghi đè dữ liệu mẫu vào cơ sở dữ liệu đã kết nối.');
  }

  const cleanId = extractSpreadsheetId(spreadsheetId);
  if (!cleanId) {
    throw new Error('ID hoặc đường dẫn Google Spreadsheet không hợp lệ.');
  }

  // Chặn đẩy dữ liệu nếu chưa nạp xong dữ liệu từ Google Sheets cho cơ sở dữ liệu này
  if (!options?.allowInitialCreation && !isSpreadsheetHydrated(cleanId)) {
    throw new Error('CHẶN ĐỒNG BỘ: Dữ liệu từ Google Sheets chưa được nạp xong. Hệ thống không cho phép đẩy dữ liệu lên khi chưa hoàn tất tải dữ liệu về.');
  }

  // Chặn ghi đè dữ liệu trống lên bảng tính vốn đang có nhân sự nếu không phải thao tác xóa chủ động
  if (
    !options?.allowInitialCreation &&
    !options?.allowEmptyEmployeeOverwrite &&
    hydratedSnapshot &&
    hydratedSnapshot.spreadsheetId === cleanId &&
    hydratedSnapshot.employeeCount > 0 &&
    (data.employees?.length || 0) === 0
  ) {
    throw new Error(
      `CHẶN GHI ĐÈ MẤT DỮ LIỆU: Bảng tính đang có ${hydratedSnapshot.employeeCount} nhân viên nhưng dữ liệu trên trình duyệt hiện có 0 nhân viên. Hệ thống đã chặn đẩy lên để bảo vệ dữ liệu gốc.`
    );
  }

  const token = await getAccessToken();
  if (!token) {
    throw new Error('Chưa có phiên truy cập Google hoặc phiên làm việc đã hết hạn. Vui lòng bấm "Đăng nhập Google" để cấp quyền đồng bộ.');
  }

  // 1. Kiểm tra quyền truy cập và danh sách sheet tabs hiện có cùng Sheet IDs
  let existingSheetsMap = new Map<string, number>();
  try {
    const metaRes = await fetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${cleanId}?fields=sheets.properties(sheetId,title)`,
      {
        headers: { Authorization: `Bearer ${token}` }
      }
    );

    if (!metaRes.ok) {
      let errMsg = metaRes.statusText;
      try {
        const errJson = await metaRes.json();
        errMsg = errJson?.error?.message || errMsg;
      } catch (_) {}

      if (metaRes.status === 401) {
        invalidateGoogleToken('Phiên đăng nhập Google Drive đã hết hạn. Vui lòng kết nối lại để tiếp tục đồng bộ.');
        throw new Error('Phiên đăng nhập Google đã hết hạn. Vui lòng nhấn Đăng nhập Google để làm mới quyền.');
      }
      if (metaRes.status === 403) {
        invalidateGoogleToken('Kết nối Google Drive bị từ chối quyền truy cập (403). Vui lòng kết nối lại.');
        throw new Error(`Google Sheets từ chối quyền truy cập (403): ${errMsg}. Vui lòng kiểm tra quyền chỉnh sửa của tài khoản.`);
      }
      if (metaRes.status === 404) {
        throw new Error(`Không tìm thấy file Google Spreadsheet trên Drive với ID "${cleanId}". Hãy kiểm tra lại liên kết hoặc tạo file mới.`);
      }
      throw new Error(`Không thể truy cập Google Sheets (${metaRes.status}): ${errMsg}`);
    }

    const meta = await metaRes.json();
    if (meta.sheets && Array.isArray(meta.sheets)) {
      for (const s of meta.sheets) {
        if (s.properties?.title) {
          existingSheetsMap.set(s.properties.title, s.properties.sheetId);
        }
      }
    }
  } catch (err: any) {
    if (err.message && err.message.includes('Google')) {
      throw err;
    }
    notifyGoogleNetworkError('Kết nối tới Google Drive bị gián đoạn hoặc mất mạng.');
    throw new Error(`Lỗi kết nối tới Google Sheets: ${err.message || 'Mất kết nối mạng'}`);
  }

  // 2. Tự động bổ sung các sheet tab còn thiếu (đặc biệt các tab danh mục mới)
  const missingSheets = SHEET_NAMES.filter(name => !existingSheetsMap.has(name));
  if (missingSheets.length > 0) {
    try {
      const addSheetRes = await fetch(
        `https://sheets.googleapis.com/v4/spreadsheets/${cleanId}:batchUpdate`,
        {
          method: 'POST',
          headers: {
            Authorization: `Bearer ${token}`,
            'Content-Type': 'application/json'
          },
          body: JSON.stringify({
            requests: missingSheets.map(title => ({
              addSheet: { properties: { title } }
            }))
          })
        }
      );
      if (addSheetRes.ok) {
        const addSheetData = await addSheetRes.json();
        if (addSheetData.replies) {
          for (let i = 0; i < missingSheets.length; i++) {
            const addedId = addSheetData.replies[i]?.addSheet?.properties?.sheetId;
            if (addedId !== undefined) {
              existingSheetsMap.set(missingSheets[i], addedId);
            }
          }
        }
      }
    } catch (e) {
      console.warn('Không thể tự động thêm sheet tab mới:', e);
    }
  }

  // 3. Chuẩn bị dữ liệu tất cả các phân hệ dưới dạng TEXT

  // 3.1 Sheet HeThong_CaiDat (Cài đặt hệ thống, cơ sở tính lương, BHXH và Thuế)
  const exRules = data.settings.taxExemptionRules || EMPTY_SETTINGS.taxExemptionRules!;
  const settingsRows = [
    ['CẤU HÌNH HỆ THỐNG & CƠ SỞ TÍNH LƯƠNG, BẢO HIỂM XÃ HỘI, THUẾ TNCN'],
    ['Nhóm Thiết Lập', 'Chỉ Số / Nội Dung Cài Đặt', 'Giá Trị Áp Dụng', 'Căn Cứ / Ghi Chú'],
    
    // I. Thông tin pháp nhân & Cán bộ ký biểu
    ['I. THÔNG TIN ĐƠN VỊ & CÁN BỘ PHỤ TRÁCH', 'Tên đơn vị / Doanh nghiệp', data.settings.companyName || '', 'Đơn vị chi trả thu nhập'],
    ['I. THÔNG TIN ĐƠN VỊ & CÁN BỘ PHỤ TRÁCH', 'Mã số thuế (MST)', data.settings.taxCode || '', 'Mã định danh thuế'],
    ['I. THÔNG TIN ĐƠN VỊ & CÁN BỘ PHỤ TRÁCH', 'Địa chỉ trụ sở', data.settings.address || '', 'Địa chỉ trụ sở chính'],
    ['I. THÔNG TIN ĐƠN VỊ & CÁN BỘ PHỤ TRÁCH', 'Số điện thoại liên hệ', data.settings.phoneNumber || '', 'Hotline / Số điện thoại liên hệ'],
    ['I. THÔNG TIN ĐƠN VỊ & CÁN BỘ PHỤ TRÁCH', 'Năm làm việc', String(data.settings.currentYear || new Date().getFullYear()), 'Năm tính lương'],
    ['I. THÔNG TIN ĐƠN VỊ & CÁN BỘ PHỤ TRÁCH', 'Tháng làm việc', String(data.settings.currentMonth || (new Date().getMonth() + 1)), 'Tháng tính lương'],
    ['I. THÔNG TIN ĐƠN VỊ & CÁN BỘ PHỤ TRÁCH', 'Giám đốc', data.settings.directorName || '', 'Ký duyệt bảng lương & chi trả'],
    ['I. THÔNG TIN ĐƠN VỊ & CÁN BỘ PHỤ TRÁCH', 'Kế toán trưởng', data.settings.chiefAccountantName || '', 'Kiểm soát tài chính'],
    ['I. THÔNG TIN ĐƠN VỊ & CÁN BỘ PHỤ TRÁCH', 'Người lập biểu', data.settings.reportPreparerName || '', 'Chuyên viên tiền lương'],

    // II. Cơ sở tính lương & Thời gian làm việc
    ['II. CƠ SỞ TÍNH LƯƠNG & CHẾ ĐỘ THỜI GIAN', 'Chính sách ngày nghỉ cố định', data.settings.fixedDaysOffPolicy || 'sundays_and_half_saturdays', 'Chính sách nghỉ hàng tuần'],
    ['II. CƠ SỞ TÍNH LƯƠNG & CHẾ ĐỘ THỜI GIAN', 'Số ngày công chuẩn trong tháng', String(data.settings.standardWorkDays ?? 0), 'Số ngày làm việc hưởng đủ lương'],
    ['II. CƠ SỞ TÍNH LƯƠNG & CHẾ ĐỘ THỜI GIAN', 'Giờ làm việc tiêu chuẩn / ngày', String(data.settings.standardWorkHoursPerDay ?? 8), 'Giờ'],
    ['II. CƠ SỞ TÍNH LƯƠNG & CHẾ ĐỘ THỜI GIAN', 'Hình thức tính lương mặc định', data.settings.defaultSalaryBasis || 'monthly', 'monthly: Lương tháng | daily: Ngày | hourly: Giờ | percent: KPI'],

    // III. Tỷ lệ làm thêm giờ (Overtime)
    ['III. TỶ LỆ LÀM THÊM GIỜ (OVERTIME)', 'Tỷ lệ làm thêm ngày thường', `${((data.settings.otWeekdayRate ?? 0) * 100).toFixed(0)}%`, 'Tối thiểu 150% lương giờ ngày bình thường'],
    ['III. TỶ LỆ LÀM THÊM GIỜ (OVERTIME)', 'Tỷ lệ làm thêm ngày nghỉ tuần (CN)', `${((data.settings.otWeekendRate ?? 0) * 100).toFixed(0)}%`, 'Tối thiểu 200% lương giờ ngày bình thường'],
    ['III. TỶ LỆ LÀM THÊM GIỜ (OVERTIME)', 'Tỷ lệ làm thêm ngày lễ, tết, nghỉ có lương', `${((data.settings.otHolidayRate ?? 0) * 100).toFixed(0)}%`, 'Tối thiểu 300% chưa kể tiền lương ngày lễ'],
    ['III. TỶ LỆ LÀM THÊM GIỜ (OVERTIME)', 'Phụ cấp làm thêm ban đêm', `${((data.settings.otNightBonusRate ?? 0) * 100).toFixed(0)}%`, 'Cộng thêm ít nhất 30% lương'],

    // IV. Cơ sở tính BHXH, BHYT, BHTN & Kinh phí Công đoàn
    ['IV. CƠ SỞ TÍNH BHXH & KINH PHÍ CÔNG ĐOÀN', 'Tỷ lệ BHXH NLĐ', `${data.settings.socialInsRateEmployee ?? 0}%`, 'Khấu trừ thu nhập NLĐ'],
    ['IV. CƠ SỞ TÍNH BHXH & KINH PHÍ CÔNG ĐOÀN', 'Tỷ lệ BHYT NLĐ', `${data.settings.healthInsRateEmployee ?? 0}%`, 'Khấu trừ thu nhập NLĐ'],
    ['IV. CƠ SỞ TÍNH BHXH & KINH PHÍ CÔNG ĐOÀN', 'Tỷ lệ BHTN NLĐ', `${data.settings.unemploymentInsRateEmployee ?? 0}%`, 'Khấu trừ thu nhập NLĐ'],
    ['IV. CƠ SỞ TÍNH BHXH & KINH PHÍ CÔNG ĐOÀN', 'TỔNG TỶ LỆ TRÍCH ĐÓNG NLĐ', `${((data.settings.socialInsRateEmployee || 0) + (data.settings.healthInsRateEmployee || 0) + (data.settings.unemploymentInsRateEmployee || 0)).toFixed(1)}%`, 'Tổng trích NLĐ'],
    ['IV. CƠ SỞ TÍNH BHXH & KINH PHÍ CÔNG ĐOÀN', 'Tỷ lệ BHXH Doanh nghiệp (NSDLĐ)', `${data.settings.socialInsRateEmployer ?? 0}%`, 'Chi phí của DN'],
    ['IV. CƠ SỞ TÍNH BHXH & KINH PHÍ CÔNG ĐOÀN', 'Tỷ lệ BHYT Doanh nghiệp (NSDLĐ)', `${data.settings.healthInsRateEmployer ?? 0}%`, 'Chi phí của DN'],
    ['IV. CƠ SỞ TÍNH BHXH & KINH PHÍ CÔNG ĐOÀN', 'Tỷ lệ BHTN Doanh nghiệp (NSDLĐ)', `${data.settings.unemploymentInsRateEmployer ?? 0}%`, 'Chi phí của DN'],
    ['IV. CƠ SỞ TÍNH BHXH & KINH PHÍ CÔNG ĐOÀN', 'Kinh phí Công đoàn Doanh nghiệp (KPCĐ)', `${data.settings.tradeUnionRateEmployer ?? 0}%`, 'Chi phí DN trích nộp công đoàn'],
    ['IV. CƠ SỞ TÍNH BHXH & KINH PHÍ CÔNG ĐOÀN', 'TỔNG TỶ LỆ TRÍCH ĐÓNG DOANH NGHIỆP', `${((data.settings.socialInsRateEmployer || 0) + (data.settings.healthInsRateEmployer || 0) + (data.settings.unemploymentInsRateEmployer || 0) + (data.settings.tradeUnionRateEmployer || 0)).toFixed(1)}%`, 'Tổng chi phí DN'],
    ['IV. CƠ SỞ TÍNH BHXH & KINH PHÍ CÔNG ĐOÀN', 'TỔNG TỶ LỆ NỘP CẢ ĐƠN VỊ (NLĐ + DN)', `${((data.settings.socialInsRateEmployee || 0) + (data.settings.healthInsRateEmployee || 0) + (data.settings.unemploymentInsRateEmployee || 0) + (data.settings.socialInsRateEmployer || 0) + (data.settings.healthInsRateEmployer || 0) + (data.settings.unemploymentInsRateEmployer || 0) + (data.settings.tradeUnionRateEmployer || 0)).toFixed(1)}%`, 'Tổng quỹ lương đóng bảo hiểm'],

    // V. Thuế TNCN & Giảm trừ gia cảnh
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Giảm trừ gia cảnh bản thân (VNĐ/tháng)', String(data.settings.personalDeduction ?? 0), 'Mức giảm trừ bản thân'],
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Giảm trừ 1 người phụ thuộc (VNĐ/tháng)', String(data.settings.dependentDeduction ?? 0), 'Mức giảm trừ NPT'],
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Định mức ăn ca / ngày (VNĐ/bữa)', String(data.settings.standardMealPerDay ?? 0), 'Đơn vị tính suất ăn thực tế'],
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Mức tiền ăn trưa khoán tối đa miễn thuế (VNĐ/tháng)', String(data.settings.monthlyMealFlatRate ?? 0), 'Định mức ăn ca miễn thuế'],
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Quy định miễn thuế làm thêm giờ (OT)', exRules.otExemptMode || 'differential_only', 'differential_only: Miễn phần vượt mức | fully_exempt: Miễn 100% | fully_taxable: Tính thuế'],
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Trần giờ làm thêm / tháng miễn thuế (Giờ)', String(exRules.otMonthlyHoursCap ?? 0), 'Trần giờ OT tháng'],
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Trần giờ làm thêm / năm miễn thuế (Giờ)', String(exRules.otYearlyHoursCap ?? 0), 'Trần giờ OT năm'],
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Vượt trần giờ làm thêm tính thuế 100%', String(exRules.otCapExceededTaxable ?? true), 'Tự động tính thuế toàn bộ phần vượt trần'],
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Quy định miễn thuế ăn ca tiền mặt', exRules.mealExemptMode || 'capped', 'capped: Khống chế trần | fully_exempt: Miễn toàn bộ | fully_taxable: Tính thuế'],
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Trần miễn thuế ăn ca tiền mặt (VNĐ/tháng)', String(exRules.mealExemptMonthlyCap ?? 0), 'Trần ăn ca tiền mặt'],
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Quy định miễn thuế trang phục', exRules.uniformExemptMode || 'capped', 'capped: Giới hạn năm | fully_exempt: Miễn 100%'],
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Trần miễn thuế trang phục (VNĐ/tháng)', String(exRules.uniformExemptMonthlyCap ?? 0), 'Trần trang phục/tháng'],
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Quy định miễn thuế điện thoại & liên lạc', exRules.phoneExemptMode || 'company_policy', 'Theo quy chế khoán chi nội bộ'],
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Quy định miễn thuế xăng xe & công tác', exRules.travelExemptMode || 'company_policy', 'Theo quy chế khoán chi nội bộ'],
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Phương thức tính thuế mặc định', data.settings.defaultTaxMethod || 'progressive', 'progressive: Lũy tiến | withholding_resident: Khấu trừ %'],
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Tỷ lệ khấu trừ tại nguồn cư trú (%)', `${data.settings.taxWithholdingRateResident ?? 0}%`, 'Khấu trừ tại nguồn cư trú'],
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Ngưỡng chi trả khấu trừ tại nguồn (VNĐ/lần)', String(data.settings.taxWithholdingThreshold ?? 0), 'Mức chi trả từ ngưỡng trở lên khấu trừ tại nguồn'],
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Thuế suất cá nhân không cư trú (%)', `${data.settings.taxWithholdingRateNonResident ?? 0}%`, 'Thuế suất cá nhân không cư trú'],
    ['V. THUẾ TNCN & GIẢM TRỪ GIA CẢNH', 'Căn cứ pháp lý / Ghi chú quy định', exRules.legalNote || '', ''],

    // VI. Thống kê danh mục hệ thống
    ['VI. TỔNG QUAN DANH MỤC HỆ THỐNG', 'Số lượng phòng ban trong danh mục', String(data.settings.departments.length), 'Xem chi tiết tab DanhMuc_PhongBan'],
    ['VI. TỔNG QUAN DANH MỤC HỆ THỐNG', 'Số lượng chức vụ trong danh mục', String(data.settings.positions.length), 'Xem chi tiết tab DanhMuc_ChucVu'],
    ['VI. TỔNG QUAN DANH MỤC HỆ THỐNG', 'Số lượng ngày nghỉ lễ tết trong năm', String(data.settings.holidays.length), 'Xem chi tiết tab NgayNghi_LeTet'],
    ['VI. TỔNG QUAN DANH MỤC HỆ THỐNG', 'Số bậc thuế lũy tiến từng phần', String((data.settings.taxBrackets || []).length), 'Xem chi tiết tab BieuThue_TNCN']
  ];

  // 3.2 Sheet DanhMuc_PhongBan (Đồng bộ toàn bộ danh mục phòng ban phân cấp có thể chỉnh sửa)
  const departmentTree = buildDepartmentHierarchy(data.settings.departments || []);
  const depCodeMapById = new Map((data.settings.departments || []).map(d => [d.id, d.code]));
  const departmentHeader = [
    'Mã Phòng Ban',
    'Tên Phòng Ban',
    'Trưởng Phòng',
    'Mô Tả Chức Năng',
    'ID Hệ Thống',
    'Cấp',
    'Mã Đơn Vị Cấp Trên',
    'ID Đơn Vị Cấp Trên',
    'Đường Dẫn Phân Cấp'
  ];
  const departmentRows = [
    departmentHeader,
    ...departmentTree.map(item => {
      const d = item.department;
      return [
        d.code,
        d.name,
        d.managerName || '',
        d.description || '',
        d.id,
        `Cấp ${item.level}`,
        d.parentId ? (depCodeMapById.get(d.parentId) || '') : '',
        d.parentId || '',
        item.fullPathLabel
      ];
    })
  ];

  // 3.3 Sheet DanhMuc_ChucVu (Đồng bộ danh mục chức vụ có thể chỉnh sửa)
  const positionHeader = [
    'Mã Chức Vụ',
    'Tên Chức Vụ',
    'Phụ Cấp Trách Nhiệm Định Mức (VNĐ)',
    'ID Hệ Thống'
  ];
  const positionRows = [
    positionHeader,
    ...data.settings.positions.map(p => [
      p.code,
      p.name,
      String(p.responsibilityAllowance || 0),
      p.id
    ])
  ];

  // 3.4 Sheet NgayNghi_LeTet (Đồng bộ danh mục ngày nghỉ lễ tết trong năm)
  const holidayHeader = [
    'Ngày Nghỉ (YYYY-MM-DD)',
    'Tên Ngày Nghỉ Lễ / Tết',
    'Hưởng Nguyên Lương',
    'ID Hệ Thống'
  ];
  const holidayRows = [
    holidayHeader,
    ...data.settings.holidays.map(h => [
      h.date,
      h.name,
      h.isPaid ? 'Có (100% lương)' : 'Không',
      h.id
    ])
  ];

  // 3.5 Sheet BieuThue_TNCN (Đồng bộ biểu thuế lũy tiến từng phần)
  const taxBrackets = data.settings.taxBrackets || [];
  const taxBracketHeader = [
    'Bậc Thuế',
    'Tên Bậc',
    'Thu Nhập Tính Thuế Từ (VNĐ)',
    'Đến (VNĐ)',
    'Thuế Suất (%)',
    'Diễn Giải',
    'ID Bậc'
  ];
  const taxBracketRows = [
    taxBracketHeader,
    ...taxBrackets.map(b => [
      String(b.bracket),
      b.name,
      String(b.min),
      b.max !== null && b.max !== undefined ? String(b.max) : 'Không giới hạn',
      `${b.rate > 1 ? b.rate : Math.round(b.rate * 100)}%`,
      b.description || '',
      String(b.bracket)
    ])
  ];

  // 3.6 Sheet DanhSach_NhanVien
  const employeeHeader = [
    'Mã Nhân Viên',
    'Họ và Tên',
    'Giới Tính',
    'Quốc Tịch',
    'Số Căn Cước (CCCD)',
    'Ngày Sinh',
    'Ngày Cấp',
    'Nơi Cấp',
    'Địa Chỉ',
    'Số Điện Thoại',
    'Email',
    'Phòng Ban',
    'Chức Vụ',
    'Trạng Thái Công Việc',
    'Ngày Vào Làm',
    'Thử Việc Từ Ngày',
    'Thử Việc Đến Ngày',
    'Ngày Chính Thức Nghỉ Việc',
    'Điều Chuyển Từ Ngày',
    'Điều Chuyển Đến Ngày',
    'Đơn Vị/Chi Nhánh Điều Chuyển',
    'Nghỉ Thai Sản Từ Ngày',
    'Nghỉ Thai Sản Đến Ngày',
    'Hình Thức Lương',
    'Mức Lương Cơ Bản / Thỏa Thuận (VNĐ)',
    '% Lương (nếu có)',
    'Số Tài Khoản',
    'Ngân Hàng',
    'Mã Số Thuế Cá Nhân',
    'ID Hệ Thống'
  ];

  const depMap = new Map(data.settings.departments.map(d => [d.id, d.name]));
  const posMap = new Map(data.settings.positions.map(p => [p.id, p.name]));

  const employeeRows = [
    employeeHeader,
    ...data.employees.map(emp => [
      emp.employeeCode,
      emp.fullName,
      emp.gender || 'Nam',
      emp.nationality || 'Việt Nam',
      emp.idCardNumber,
      emp.birthDate,
      emp.issueDate,
      emp.issuePlace || '',
      emp.address,
      emp.phoneNumber || '',
      emp.email || '',
      depMap.get(emp.departmentId) || emp.departmentId,
      posMap.get(emp.positionId) || emp.positionId,
      emp.workStatus === 'active' ? 'Đang làm việc' :
        emp.workStatus === 'probation' ? 'Thử việc' :
        emp.workStatus === 'resigned' ? 'Đã nghỉ việc' :
        emp.workStatus === 'transferred' ? 'Điều chuyển' : 'Nghỉ thai sản',
      emp.startDate,
      emp.probationStartDate || '',
      emp.probationEndDate || '',
      emp.resignationDate || '',
      emp.transferStartDate || '',
      emp.transferEndDate || '',
      emp.transferLocation || '',
      emp.maternityStartDate || '',
      emp.maternityEndDate || '',
      emp.salaryBasis === 'monthly' ? 'Lương tháng' :
        emp.salaryBasis === 'daily' ? 'Theo ngày công' :
        emp.salaryBasis === 'hourly' ? 'Theo giờ' :
        emp.salaryBasis === 'percent' ? `Theo KPI (${emp.salaryPercent || 100}%)` : 'Theo bộ phận',
      String(emp.baseSalary),
      String(emp.salaryPercent || 100),
      emp.bankAccount || '',
      emp.bankName || '',
      emp.taxId || '',
      emp.id
    ])
  ];

  // 3.6b Sheet QuaTrinh_LamViec (Quá trình làm việc / lịch sử công tác)
  const workHistoryHeader = [
    'Mã Nhân Viên',
    'Họ và Tên',
    'Số Căn Cước (CCCD)',
    'Từ Tháng (Bắt đầu)',
    'Đến Tháng (Kết thúc)',
    'Phòng Ban',
    'Chức Vụ',
    'Trạng Thái Công Việc',
    'Hình Thức Tính Lương',
    'Mức Lương Cơ Bản (VNĐ)',
    '% Lương',
    'Đơn Giá Giờ (VNĐ)',
    'Đơn Vị / Chi Nhánh Đến',
    'Lý Do / Quyết Định / Căn Cứ',
    'ID Giai Đoạn',
    'ID Nhân Viên'
  ];

  const workHistoryDataRows: string[][] = [];
  data.employees.forEach(emp => {
    const list = emp.workHistory || [];
    list.forEach(item => {
      const statusLabel = item.workStatus === 'active' ? 'Chính thức' :
        item.workStatus === 'probation' ? 'Thử việc' :
        item.workStatus === 'transferred' ? 'Điều chuyển công tác' :
        item.workStatus === 'maternity' ? 'Nghỉ thai sản' : 'Đã nghỉ việc';
      const basisLabel = item.salaryBasis === 'monthly' ? 'Lương tháng' :
        item.salaryBasis === 'daily' ? 'Lương ngày công' :
        item.salaryBasis === 'hourly' ? 'Lương theo giờ' :
        item.salaryBasis === 'percent' ? 'Lương theo KPI %' : 'Theo bộ phận';
      workHistoryDataRows.push([
        emp.employeeCode,
        emp.fullName,
        emp.idCardNumber,
        item.fromMonth,
        item.toMonth || 'Đang áp dụng đến nay',
        depMap.get(item.departmentId) || item.departmentId,
        posMap.get(item.positionId) || item.positionId,
        statusLabel,
        basisLabel,
        String(item.baseSalary),
        String(item.salaryPercent ?? 100),
        String(item.hourlyRate || 0),
        item.transferLocation || '',
        item.note || '',
        item.id,
        emp.id
      ]);
    });
  });

  const workHistoryRows = [
    workHistoryHeader,
    ...workHistoryDataRows
  ];

  // 3.6c Sheet QuaTrinh_BHXH (Quá trình tham gia / đóng BHXH qua các thời kỳ)
  const insuranceHistoryHeader = [
    'Mã Nhân Viên',
    'Họ và Tên',
    'Số Căn Cước (CCCD)',
    'Từ Tháng (Bắt đầu)',
    'Đến Tháng (Kết thúc)',
    'Mức Lương Đóng BHXH (VNĐ)',
    'Lý Do / Căn Cứ Điều Chỉnh',
    'Đang Áp Dụng',
    'ID Giai Đoạn',
    'ID Nhân Viên'
  ];

  const insuranceHistoryDataRows: string[][] = [];
  data.insurances.forEach(ins => {
    const emp = data.employees.find(e => e.id === ins.employeeId);
    if (!emp) return;
    const historyList = ins.history || [];
    historyList.forEach(h => {
      insuranceHistoryDataRows.push([
        emp.employeeCode,
        emp.fullName,
        emp.idCardNumber,
        h.fromMonth,
        h.toMonth || 'Đang áp dụng đến nay',
        String(h.salary),
        h.note || '',
        !h.toMonth ? 'Hiện hành' : 'Lịch sử',
        h.id,
        emp.id
      ]);
    });
  });

  const insuranceHistoryRows = [
    insuranceHistoryHeader,
    ...insuranceHistoryDataRows
  ];

  // 3.7 Sheet NguoiPhuThuoc
  const empMap = new Map(data.employees.map(e => [e.id, `${e.employeeCode} - ${e.fullName}`]));
  const dependentHeader = [
    'Mã Nhân Viên & Họ Tên',
    'Họ Tên Người Phụ Thuộc',
    'CCCD / Mã Định Danh / MST',
    'Mối Quan Hệ',
    'Ngày Sinh',
    'Bắt Đầu Giảm Trừ',
    'Kết Thúc Giảm Trừ',
    'Mức Giảm Trừ (VNĐ)',
    'Ghi Chú',
    'ID Hệ Thống'
  ];
  const dependentRows = [
    dependentHeader,
    ...data.dependents.map(dep => [
      empMap.get(dep.employeeId) || dep.employeeId,
      dep.fullName,
      dep.taxCodeOrId,
      dep.relationship,
      dep.birthDate,
      dep.startDate,
      dep.endDate || 'Hiện tại',
      String(dep.deductionAmount),
      dep.note || '',
      dep.id
    ])
  ];

  // 3.7b Sheet QuaTrinh_GiamTruNPT (Quá trình tính giảm trừ người phụ thuộc qua các giai đoạn)
  const dependentHistoryHeader = [
    'Mã Nhân Viên',
    'Họ Tên Nhân Viên',
    'Họ Tên Người Phụ Thuộc',
    'CCCD / MST NPT',
    'Từ Tháng (Bắt đầu)',
    'Đến Tháng (Kết thúc)',
    'Trạng Thái Giảm Trừ',
    'Mức Giảm Trừ (VNĐ/Tháng)',
    'Căn Cứ / Lý Do / Ghi Chú',
    'ID Giai Đoạn',
    'ID Người Phụ Thuộc',
    'ID Nhân Viên'
  ];

  const empInfoById = new Map(data.employees.map(e => [e.id, e]));
  const dependentHistoryDataRows: string[][] = [];
  data.dependents.forEach(dep => {
    const emp = empInfoById.get(dep.employeeId);
    const historyList = dep.deductionHistory || [];
    historyList.forEach(item => {
      const status = item.status || ((Number(item.deductionAmount) || 0) > 0 ? 'active' : 'paused');
      const statusLabel =
        status === 'paused' ? 'Tạm ngừng' : status === 'ended' ? 'Đã kết thúc' : 'Đang tính giảm trừ';
      dependentHistoryDataRows.push([
        emp?.employeeCode || '',
        emp?.fullName || '',
        dep.fullName,
        dep.taxCodeOrId || '',
        item.fromMonth,
        item.toMonth || 'Đang áp dụng đến nay',
        statusLabel,
        String(item.deductionAmount ?? 0),
        item.note || '',
        item.id,
        dep.id,
        dep.employeeId
      ]);
    });
  });

  const dependentHistoryRows = [
    dependentHistoryHeader,
    ...dependentHistoryDataRows
  ];

  // 3.8 Sheet BaoHiemXaHoi
  const insMap = new Map(data.insurances.map(i => [i.employeeId, i]));
  const insuranceHeader = [
    'Mã NV',
    'Họ và Tên',
    'Phòng Ban',
    'Chức Vụ',
    'Tham Gia BHXH',
    'Mức Lương Đóng BHXH (VNĐ)',
    'BHXH NLĐ (8%)',
    'BHYT NLĐ (1.5%)',
    'BHTN NLĐ (1%)',
    'Tổng Trích NLĐ (10.5%)',
    'BHXH NSDLĐ (17.5%)',
    'BHYT NSDLĐ (3%)',
    'BHTN NSDLĐ (1%)',
    'KPCĐ NSDLĐ (2%)',
    'Tổng Trích NSDLĐ (23.5%)',
    'Tổng Trích Nộp Quỹ BHXH (34%)',
    'Ghi Chú',
    'Thời Gian Bắt Đầu Đóng',
    'Tỷ Lệ Riêng NLĐ (JSON)',
    'ID Hệ Thống'
  ];
  const insuranceRows = [
    insuranceHeader,
    ...data.employees.map(emp => {
      const ins = insMap.get(emp.id);
      const isPart = ins?.isParticipating ?? true;
      const insSalary = isPart ? (ins?.insuranceSalary || emp.baseSalary) : 0;
      const socEmp = Math.round(insSalary * ((data.settings.socialInsRateEmployee || 8) / 100));
      const heaEmp = Math.round(insSalary * ((data.settings.healthInsRateEmployee || 1.5) / 100));
      const uneEmp = Math.round(insSalary * ((data.settings.unemploymentInsRateEmployee || 1) / 100));
      const totEmp = socEmp + heaEmp + uneEmp;

      const socEr = Math.round(insSalary * ((data.settings.socialInsRateEmployer || 17.5) / 100));
      const heaEr = Math.round(insSalary * ((data.settings.healthInsRateEmployer || 3) / 100));
      const uneEr = Math.round(insSalary * ((data.settings.unemploymentInsRateEmployer || 1) / 100));
      const unionEr = Math.round(insSalary * ((data.settings.tradeUnionRateEmployer || 2) / 100));
      const totEr = socEr + heaEr + uneEr + unionEr;

      const hasCustomRates =
        ins &&
        (ins.customSocialRate !== undefined ||
          ins.customHealthRate !== undefined ||
          ins.customUnempRate !== undefined);
      const customRatesJson = hasCustomRates
        ? JSON.stringify({
            s: ins?.customSocialRate,
            h: ins?.customHealthRate,
            u: ins?.customUnempRate
          })
        : '';

      return [
        emp.employeeCode,
        emp.fullName,
        depMap.get(emp.departmentId) || '',
        posMap.get(emp.positionId) || '',
        isPart ? 'Có tham gia' : 'Không',
        String(insSalary),
        String(socEmp),
        String(heaEmp),
        String(uneEmp),
        String(totEmp),
        String(socEr),
        String(heaEr),
        String(uneEr),
        String(unionEr),
        String(totEr),
        String(totEmp + totEr),
        ins?.note || '',
        ins?.startDate || '',
        customRatesJson,
        ins?.id || `ins-${emp.id}`
      ];
    })
  ];

  // 3.9 Sheet DangKy_AnCa
  const mealHeader = [
    'Mã NV',
    'Họ và Tên',
    'Tháng Áp Dụng',
    'Hình Thức Ăn Ca',
    'ĐK Ăn Trưa',
    'ĐK Ăn Chiều',
    'ĐK Ăn Tối',
    'Số Bữa Ăn Thực Tế (Bếp)',
    'Thực Tế Trưa',
    'Thực Tế Chiều',
    'Thực Tế Tối',
    'Đơn Giá / Bữa (VNĐ)',
    'Mức Tiền Khoán (VNĐ/Tháng)',
    'Ghi Chú',
    'ID Hệ Thống'
  ];

  const normalizeSheetMonthKey = (monthVal?: string | number, yearVal?: number): string => {
    const str = String(monthVal || '').trim();
    if (str.includes('-')) {
      const parts = str.split('-');
      if (parts.length === 2) {
        return `${parts[0]}-${parts[1].padStart(2, '0')}`;
      }
      return str;
    }
    const mNum = Number(monthVal) || data.settings.currentMonth;
    const yNum = yearVal || data.settings.currentYear;
    return `${yNum}-${String(mNum).padStart(2, '0')}`;
  };

  const currentMonthKey = `${data.settings.currentYear}-${String(data.settings.currentMonth).padStart(2, '0')}`;
  const empCodeMap = new Map(data.employees.map(e => [e.id, e]));
  const mealRowsData: string[][] = [];
  const processedKeys = new Set<string>();

  data.mealRegistrations.forEach(reg => {
    const emp = empCodeMap.get(reg.employeeId);
    if (!emp) return;
    const mMonth = reg.month ? normalizeSheetMonthKey(reg.month) : currentMonthKey;
    const key = `${reg.employeeId}_${mMonth}`;
    processedKeys.add(key);

    const tk = data.timekeepings.find(
      t => t.employeeId === reg.employeeId && normalizeSheetMonthKey(t.month, t.year) === mMonth
    );
    const rawPlan = reg.mealType || reg.planType || 'registered';
    const plan = (rawPlan === 'canteen' || rawPlan === 'registered')
      ? 'registered'
      : rawPlan === 'cash'
        ? 'cash'
        : 'none';
    const planLabel = plan === 'registered'
      ? 'Ăn ca tại bếp'
      : plan === 'cash'
        ? (reg.cashMethod === 'by_attendance' ? 'Nhận tiền mặt (Theo chấm công)' : 'Nhận tiền mặt (Tự điền)')
        : 'Không đăng ký';

    const effectiveRate = reg.ratePerMeal ?? reg.customRatePerMeal ?? data.settings.standardMealPerDay ?? 35000;
    const rawFlat = reg.monthlyAllowance ?? reg.monthlyFlatAmount ?? data.settings.monthlyMealFlatRate ?? 1200000;
    const cashVal = reg.cashMethod === 'by_attendance' ? ((tk?.totalMeals || 0) * effectiveRate) : rawFlat;

    mealRowsData.push([
      emp.employeeCode,
      emp.fullName,
      mMonth,
      planLabel,
      reg.registerLunch !== false ? 'Có' : 'Không',
      reg.registerAfternoon ? 'Có' : 'Không',
      reg.registerDinner ? 'Có' : 'Không',
      String(plan === 'registered' || (plan === 'cash' && reg.cashMethod === 'by_attendance') ? (tk?.totalMeals || 0) : 0),
      String(tk?.totalMealsLunch || 0),
      String(tk?.totalMealsAfternoon || 0),
      String(tk?.totalMealsDinner || 0),
      String(effectiveRate),
      String(plan === 'cash' ? cashVal : 0),
      reg.note || '',
      reg.id
    ]);
  });

  data.employees.forEach(emp => {
    const key = `${emp.id}_${currentMonthKey}`;
    if (!processedKeys.has(key)) {
      const tk = data.timekeepings.find(
        t => t.employeeId === emp.id && normalizeSheetMonthKey(t.month, t.year) === currentMonthKey
      );
      mealRowsData.push([
        emp.employeeCode,
        emp.fullName,
        currentMonthKey,
        'Ăn ca tại bếp',
        'Có',
        'Không',
        'Không',
        String(tk?.totalMeals || 0),
        String(tk?.totalMealsLunch || 0),
        String(tk?.totalMealsAfternoon || 0),
        String(tk?.totalMealsDinner || 0),
        String(data.settings.standardMealPerDay || 35000),
        '0',
        '',
        `meal-${emp.id}-${currentMonthKey}`
      ]);
    }
  });

  const mealRows = [
    mealHeader,
    ...mealRowsData
  ];

  // 3.9b Sheet DanhMuc_PhuCap (Danh sách các khoản phụ cấp đặc thù)
  const allowanceCatalogHeader = [
    'Mã Phụ Cấp',
    'Tên Khoản Phụ Cấp',
    'Loại Phụ Cấp',
    'Mức Mặc Định (VNĐ)',
    'Tính Thuế TNCN?',
    'Đối Tượng Áp Dụng Dự Kiến',
    'Trạng Thái',
    'Ghi Chú',
    'ID Hệ Thống'
  ];
  const allowanceCatalogRows = [
    allowanceCatalogHeader,
    ...(data.settings.allowanceCatalog || []).map(cat => [
      cat.code || '',
      cat.name || '',
      cat.allowanceType || 'other',
      String(cat.defaultAmount || 0),
      cat.isTaxable ? 'Có chịu thuế TNCN' : 'MIỄN THUẾ TNCN',
      cat.targetSummary || '',
      cat.isActive === false ? 'Tạm ngưng' : 'Đang sử dụng',
      cat.note || '',
      cat.id
    ])
  ];

  // 3.10 Sheet PhuCap_DacThu
  const allowanceHeader = [
    'Mã NV',
    'Họ và Tên',
    'Tháng',
    'Loại Phụ Cấp',
    'Tên Phụ Cấp',
    'Số Tiền (VNĐ)',
    'Tính Thuế TNCN?',
    'Ghi Chú',
    'ID Hệ Thống'
  ];
  const allowanceRows = [
    allowanceHeader,
    ...data.specialAllowances.map(sa => {
      const emp = data.employees.find(e => e.id === sa.employeeId);
      return [
        emp?.employeeCode || sa.employeeId,
        emp?.fullName || '',
        sa.month,
        sa.allowanceType || 'other',
        sa.name,
        String(sa.amount),
        sa.isTaxable ? 'Có chịu thuế TNCN' : 'MIỄN THUẾ TNCN',
        sa.note || '',
        sa.id
      ];
    })
  ];

  // 3.11 Sheet Bang_ChamCong
  const daysHeader: string[] = [];
  for (let d = 1; d <= 31; d++) {
    daysHeader.push(`N${d}`);
  }
  const timekeepingHeader = [
    'Mã NV',
    'Họ và Tên',
    'Phòng Ban',
    'Chức Vụ',
    'Tháng',
    ...daysHeader,
    'Công Thực Tế',
    'Nghỉ Phép (P)',
    'Nghỉ Lễ (L)',
    'Nghỉ Ốm/BHXH (O/TS)',
    'Nghỉ Không Lương (Ro)',
    'Tăng Ca Thường (h)',
    'Tăng Ca CN (h)',
    'Tăng Ca Lễ (h)',
    'Số Bữa Ăn Ca',
    'Chi Tiết Dữ Liệu (JSON)'
  ];

  // Xuất toàn bộ bản ghi chấm công của các tháng đã lưu
  const tkRecordsToExport = data.timekeepings.length > 0 
    ? data.timekeepings 
    : data.employees.map(emp => ({
        id: `tk-${emp.id}-${currentMonthKey}`,
        employeeId: emp.id,
        year: data.settings.currentYear,
        month: currentMonthKey,
        days: {} as any,
        actualWorkDays: 0,
        paidLeaveDays: 0,
        holidayDays: 0,
        insuranceLeaveDays: 0,
        unpaidLeaveDays: 0,
        totalPaidDays: 0,
        totalOtNormalHours: 0,
        totalOtWeekendHours: 0,
        totalOtHolidayHours: 0,
        totalMeals: 0,
        totalMealsLunch: 0,
        totalMealsAfternoon: 0,
        totalMealsDinner: 0,
        totalActualWorkHours: 0
      }));

  const timekeepingRows = [
    timekeepingHeader,
    ...tkRecordsToExport.map(tk => {
      const emp = empCodeMap.get(tk.employeeId);
      if (!emp) return null;
      const dayValues = [];
      for (let d = 1; d <= 31; d++) {
        const item = tk?.days?.[d];
        dayValues.push(item?.symbol || '');
      }
      const normalizedMonth = normalizeSheetMonthKey(tk?.month, tk?.year);
      const detailPayload = JSON.stringify({
        id: tk.id,
        year: tk.year,
        totalPaidDays: tk.totalPaidDays,
        totalMealsLunch: tk.totalMealsLunch || 0,
        totalMealsAfternoon: tk.totalMealsAfternoon || 0,
        totalMealsDinner: tk.totalMealsDinner || 0,
        totalActualWorkHours: tk.totalActualWorkHours || 0,
        days: tk.days || {}
      });
      return [
        emp.employeeCode,
        emp.fullName,
        depMap.get(emp.departmentId) || '',
        posMap.get(emp.positionId) || '',
        normalizedMonth,
        ...dayValues,
        String(tk?.actualWorkDays ?? 0),
        String(tk?.paidLeaveDays ?? 0),
        String(tk?.holidayDays ?? 0),
        String(tk?.insuranceLeaveDays ?? 0),
        String(tk?.unpaidLeaveDays ?? 0),
        String(tk?.totalOtNormalHours ?? 0),
        String(tk?.totalOtWeekendHours ?? 0),
        String(tk?.totalOtHolidayHours ?? 0),
        String(tk?.totalMeals ?? 0),
        detailPayload
      ];
    }).filter(Boolean) as (string | number)[][]
  ];

  // 3.12 Sheet Bang_ThanhToanLuong
  const prMap = new Map(data.payrolls.map(p => [p.employeeId, p]));
  const payrollHeader = [
    'Mã NV',
    'Họ và Tên',
    'Phòng Ban',
    'Chức Vụ',
    'Hình Thức Lương',
    'Lương Cơ Bản (HĐ)',
    'Ngày Chuẩn',
    'Ngày Hưởng Lương / Giờ / KPI',
    'Lương Chính',
    'OT Chịu Thuế',
    'OT Miễn Thuế',
    'Phụ Cấp Chịu Thuế',
    'Phụ Cấp Miễn Thuế',
    'Tiền Ăn Ca',
    'TỔNG THU NHẬP (GROSS)',
    'Lương Đóng BHXH',
    'BHXH NLĐ',
    'BHYT NLĐ',
    'BHTN NLĐ',
    'Tổng Trích BHXH (NLĐ)',
    'Giảm Trừ Bản Thân',
    'Số NPT',
    'Giảm Trừ NPT',
    'Tổng Giảm Trừ Thuế',
    'Thu Nhập Chịu Thuế',
    'Thu Nhập Tính Thuế',
    'THUẾ TNCN PHẢI NỘP',
    'Tạm Ứng',
    'Khấu Trừ Khác',
    'THỰC LĨNH (NET)',
    'Trạng Thái',
    'BHXH NSDLĐ',
    'TỔNG CHI PHÍ LƯƠNG DN'
  ];

  const payrollRows = [
    payrollHeader,
    ...data.employees.map(emp => {
      const p = prMap.get(emp.id);
      if (!p) {
        return [emp.employeeCode, emp.fullName, '', '', emp.salaryBasis || 'monthly', String(emp.baseSalary)];
      }
      const salaryBasisLabel = emp.salaryBasis === 'monthly' ? 'Lương tháng' :
        emp.salaryBasis === 'daily' ? 'Theo ngày công' :
        emp.salaryBasis === 'hourly' ? 'Theo giờ' :
        emp.salaryBasis === 'percent' ? `Theo KPI (${emp.salaryPercent || 100}%)` : 'Theo bộ phận';

      const workUnitDisplay = emp.salaryBasis === 'hourly'
        ? `${p.actualWorkHours ?? (p.actualPaidDays * 8)} giờ`
        : emp.salaryBasis === 'daily'
        ? `${p.actualPaidDays} ngày công`
        : emp.salaryBasis === 'percent'
        ? `${p.actualPaidDays} công (${emp.salaryPercent || 100}% KPI)`
        : `${p.actualPaidDays} ngày công`;

      return [
        emp.employeeCode,
        emp.fullName,
        depMap.get(emp.departmentId) || '',
        posMap.get(emp.positionId) || '',
        salaryBasisLabel,
        String(p.baseSalary),
        String(p.standardDays),
        workUnitDisplay,
        String(p.mainSalary),
        String(p.otPayTaxable),
        String(p.otPayTaxExempt),
        String(p.taxableAllowances),
        String(p.taxExemptAllowances),
        String(p.mealAllowance),
        String(p.grossIncome),
        String(p.insuranceSalary),
        String(p.socialInsuranceEmp),
        String(p.healthInsuranceEmp),
        String(p.unempInsuranceEmp),
        String(p.totalInsuranceEmp),
        String(p.personalDeduction),
        String(p.dependentCount),
        String(p.dependentDeduction),
        String(p.totalDeductionsForTax),
        String(p.taxableIncome),
        String(p.assessableIncome),
        String(p.personalIncomeTax),
        String(p.advancePayment),
        String((p.otherDeductions || 0) + (p.mealDeduction || 0)),
        String(p.netSalary),
        p.paymentStatus === 'paid' ? 'Đã thanh toán' : p.paymentStatus === 'approved' ? 'Đã duyệt' : 'Dự thảo',
        String(p.totalInsuranceEmployer),
        String(p.grossIncome + p.totalInsuranceEmployer)
      ];
    })
  ];

  // 4. Chuẩn bị các bảng dữ liệu tiếp theo (lưu ý: chỉ xóa phần dòng thừa SAU KHI batchUpdate ghi thành công)

  // 3.13 Sheet TaiKhoan_NguoiDung (Đồng bộ tài khoản phần mềm & phân quyền, mật khẩu băm SHA-256)
  const userHeader = [
    'Tên Đăng Nhập',
    'Họ và Tên',
    'Email',
    'Vai Trò',
    'Trạng Thái',
    'Mã NV Liên Kết',
    'Mật Khẩu (SHA-256)',
    'Quyền Tùy Chỉnh (JSON)',
    'ID Hệ Thống'
  ];
  const userRows = [
    userHeader,
    ...(data.users || []).map(u => [
      u.username || '',
      u.name || '',
      u.email || '',
      u.role || 'employee',
      u.status === 'locked' ? 'Tạm khóa' : 'Đang hoạt động',
      u.employeeId || '',
      u.password ? hashPasswordForStorage(u.password) : '',
      u.customPermissions ? JSON.stringify(u.customPermissions) : '',
      u.id || ''
    ])
  ];

  // 3.14 Sheet NgayCongChuan_Thang (Bảng thiết lập ngày công chuẩn & chính sách ngày nghỉ từng tháng)
  const policyLabels: Record<string, string> = {
    sundays_and_half_saturdays: 'Nghỉ tất cả CN + 2 T7',
    all_sundays: 'CN: Nghỉ tất cả Chủ nhật',
    half_sundays: '1/2 CN: Nghỉ 2 Chủ nhật',
    all_weekends: 'T7 + CN: Nghỉ cả T7 & CN',
    custom: 'Tự thiết lập số ngày công'
  };
  const activeYear = data.settings.currentYear || new Date().getFullYear();
  const monthKeySet = new Set<string>();
  Object.keys(data.settings.monthlyStandardConfigs || {}).forEach(k => {
    const norm = normalizeToMonthKey(k);
    if (norm) monthKeySet.add(norm);
  });
  Object.keys(data.settings.monthlyPolicyConfigs || {}).forEach(k => {
    const norm = normalizeToMonthKey(k);
    if (norm) monthKeySet.add(norm);
  });
  if (monthKeySet.size > 0 || (data.settings.standardWorkDays || 0) > 0 || (data.settings.holidays || []).length > 0) {
    for (let m = 1; m <= 12; m++) {
      monthKeySet.add(`${activeYear}-${String(m).padStart(2, '0')}`);
    }
  }
  const sortedMonthKeys = Array.from(monthKeySet).sort((a, b) => a.localeCompare(b));
  const monthlyStandardHeader = [
    'Mã Tháng (YYYY-MM)',
    'Năm',
    'Tháng',
    'Chính Sách Ngày Nghỉ Cố Định',
    'Tên Chính Sách',
    'Ngày Công Chuẩn',
    'Số Ngày Lễ Trong Tháng'
  ];
  const monthlyStandardRows = [
    monthlyStandardHeader,
    ...sortedMonthKeys.map(key => {
      const [yStr, mStr] = key.split('-');
      const yr = parseInt(yStr, 10) || activeYear;
      const mo = parseInt(mStr, 10) || 1;
      const pol = (data.settings.monthlyPolicyConfigs?.[key] || data.settings.fixedDaysOffPolicy || 'sundays_and_half_saturdays') as FixedDaysOffPolicy;
      const days = data.settings.monthlyStandardConfigs?.[key] ?? (
        pol !== 'custom'
          ? calculateStandardDaysFromPolicy(yr, mo, pol, data.settings.holidays || [])
          : (data.settings.standardWorkDays || 24)
      );
      const holCount = (data.settings.holidays || []).filter(h => (h.date || '').startsWith(`${key}-`)).length;
      return [
        key,
        String(yr),
        String(mo),
        pol,
        policyLabels[pol] || pol,
        String(days),
        String(holCount)
      ];
    })
  ];

  // 3.15 Sheet CauHinh_TyLeBHXH (Cấu hình tỷ lệ đóng BHXH theo từng thời điểm)
  const insuranceRatePeriodHeader = [
    'Tên Giai Đoạn / Căn Cứ',
    'Từ Tháng (YYYY-MM)',
    'Đến Tháng (YYYY-MM)',
    'BHXH NLĐ (%)',
    'BHYT NLĐ (%)',
    'BHTN NLĐ (%)',
    'BHXH DN (%)',
    'BHYT DN (%)',
    'BHTN DN (%)',
    'KPCĐ DN (%)',
    'Ghi Chú',
    'ID'
  ];
  const insuranceRatePeriodRows = [
    insuranceRatePeriodHeader,
    ...(data.settings.insuranceRatePeriods || []).map(p => [
      p.name || '',
      normalizeToMonthKey(p.fromMonth) || p.fromMonth || '',
      p.toMonth ? (normalizeToMonthKey(p.toMonth) || p.toMonth) : '',
      String(p.socialInsRateEmployee ?? 0),
      String(p.healthInsRateEmployee ?? 0),
      String(p.unemploymentInsRateEmployee ?? 0),
      String(p.socialInsRateEmployer ?? 0),
      String(p.healthInsRateEmployer ?? 0),
      String(p.unemploymentInsRateEmployer ?? 0),
      String(p.tradeUnionRateEmployer ?? 0),
      p.note || '',
      p.id
    ])
  ];

  // 3.16 Sheet CauHinh_LuongThue_ThoiDiem (Cấu hình OT, Gia cảnh, Biểu thuế, Khấu trừ, Miễn thuế theo thời điểm)
  const payrollTaxPeriodHeader = [
    'Loại Cấu Hình',
    'Tên Giai Đoạn',
    'Từ Tháng (YYYY-MM)',
    'Đến Tháng (YYYY-MM)',
    'Tóm Tắt Áp Dụng',
    'Dữ Liệu Chi Tiết (JSON)',
    'Ghi Chú',
    'ID'
  ];
  const payrollTaxPeriodRows: string[][] = [
    payrollTaxPeriodHeader,
    ...(data.settings.otRatePeriods || []).map(p => [
      'ot_rate',
      p.name || '',
      normalizeToMonthKey(p.fromMonth) || p.fromMonth || '',
      p.toMonth ? (normalizeToMonthKey(p.toMonth) || p.toMonth) : '',
      `Thường ${Math.round((p.otWeekdayRate ?? 1.5) * 100)}% • CN ${Math.round((p.otWeekendRate ?? 2) * 100)}% • Lễ ${Math.round((p.otHolidayRate ?? 3) * 100)}% • Đêm +${Math.round((p.otNightBonusRate ?? 0.3) * 100)}%`,
      JSON.stringify({
        otWeekdayRate: p.otWeekdayRate,
        otWeekendRate: p.otWeekendRate,
        otHolidayRate: p.otHolidayRate,
        otNightBonusRate: p.otNightBonusRate
      }),
      p.note || '',
      p.id
    ]),
    ...(data.settings.familyDeductionPeriods || []).map(p => [
      'family_deduction',
      p.name || '',
      normalizeToMonthKey(p.fromMonth) || p.fromMonth || '',
      p.toMonth ? (normalizeToMonthKey(p.toMonth) || p.toMonth) : '',
      `Bản thân ${(p.personalDeduction || 0).toLocaleString('vi-VN')}đ • NPT ${(p.dependentDeduction || 0).toLocaleString('vi-VN')}đ • Ăn ca ${(p.monthlyMealFlatRate || 0).toLocaleString('vi-VN')}đ`,
      JSON.stringify({
        personalDeduction: p.personalDeduction,
        dependentDeduction: p.dependentDeduction,
        monthlyMealFlatRate: p.monthlyMealFlatRate
      }),
      p.note || '',
      p.id
    ]),
    ...(data.settings.taxBracketPeriods || []).map(p => [
      'tax_bracket',
      p.name || '',
      normalizeToMonthKey(p.fromMonth) || p.fromMonth || '',
      p.toMonth ? (normalizeToMonthKey(p.toMonth) || p.toMonth) : '',
      `${(p.brackets || []).length} bậc thuế lũy tiến`,
      JSON.stringify({ brackets: p.brackets || [] }),
      p.note || '',
      p.id
    ]),
    ...(data.settings.taxWithholdingPeriods || []).map(p => [
      'tax_withholding',
      p.name || '',
      normalizeToMonthKey(p.fromMonth) || p.fromMonth || '',
      p.toMonth ? (normalizeToMonthKey(p.toMonth) || p.toMonth) : '',
      `Cư trú ${p.taxWithholdingRateResident ?? 10}% (từ ${(p.taxWithholdingThreshold || 0).toLocaleString('vi-VN')}đ) • Không cư trú ${p.taxWithholdingRateNonResident ?? 20}%`,
      JSON.stringify({
        taxWithholdingRateResident: p.taxWithholdingRateResident,
        taxWithholdingThreshold: p.taxWithholdingThreshold,
        taxWithholdingRateNonResident: p.taxWithholdingRateNonResident
      }),
      p.note || '',
      p.id
    ]),
    ...(data.settings.taxExemptionPeriods || []).map(p => [
      'tax_exemption',
      p.name || '',
      normalizeToMonthKey(p.fromMonth) || p.fromMonth || '',
      p.toMonth ? (normalizeToMonthKey(p.toMonth) || p.toMonth) : '',
      `OT trần ${p.rules?.otMonthlyHoursCap ?? 0}h/tháng & ${p.rules?.otYearlyHoursCap ?? 0}h/năm • Ăn ca ${(p.rules?.mealExemptMonthlyCap ?? 0).toLocaleString('vi-VN')}đ`,
      JSON.stringify({ rules: p.rules }),
      p.note || '',
      p.id
    ])
  ];

  // 3.17 Sheet TuyChon_ThueTNCN_Thang (Đồng bộ Phương thức tính thuế TNCN, Giảm trừ khác & Trạng thái lương từng tháng)
  const monthlyTaxOptionHeader = [
    'Tháng (YYYY-MM)',
    'Mã NV',
    'Họ và Tên',
    'Phương Thức Tính Thuế TNCN',
    'Giảm Trừ Khác (VNĐ)',
    'Ghi Chú Giảm Trừ Khác',
    'Trạng Thái Thanh Toán',
    'Key',
    'ID Nhân Viên'
  ];
  const monthlyOptionKeys = new Set<string>([
    ...Object.keys(data.settings.monthlyEmployeeTaxMethods || {}),
    ...Object.keys(data.settings.monthlyOtherTaxDeductions || {}),
    ...Object.keys(data.settings.monthlyPayrollStatuses || {})
  ]);
  const monthlyTaxOptionRows: string[][] = [
    monthlyTaxOptionHeader,
    ...Array.from(monthlyOptionKeys)
      .sort()
      .map(key => {
        const underscoreIdx = key.indexOf('_');
        const mKey = underscoreIdx > 0 ? key.slice(0, underscoreIdx) : '';
        const empId = underscoreIdx > 0 ? key.slice(underscoreIdx + 1) : '';
        const emp = empCodeMap.get(empId);
        const method = data.settings.monthlyEmployeeTaxMethods?.[key] || '';
        const otherDed = data.settings.monthlyOtherTaxDeductions?.[key];
        const payStatus = data.settings.monthlyPayrollStatuses?.[key] || '';
        return [
          mKey,
          emp?.employeeCode || empId,
          emp?.fullName || '',
          method,
          otherDed ? String(otherDed.amount || 0) : '',
          otherDed?.note || '',
          payStatus,
          key,
          empId
        ];
      })
  ];

  // 3.18 Sheet NhatKy_HoatDong (Nhật ký theo dõi quá trình thực hiện của tất cả tài khoản)
  const activityLogHeader = [
    'Thời Gian (ISO)',
    'Thời Gian Thực Hiện',
    'Tài Khoản',
    'Tên Người Thực Hiện',
    'Vai Trò',
    'Email Google',
    'Phân Hệ',
    'Hành Động',
    'Nội Dung Thực Hiện',
    'Chi Tiết',
    'ID'
  ];
  const activityLogRows: string[][] = [
    activityLogHeader,
    ...(data.activityLogs || [])
      .slice()
      .sort((a, b) => (b.timestamp || '').localeCompare(a.timestamp || ''))
      .slice(0, 2000)
      .map(log => {
        let displayTime = log.timestamp;
        try {
          displayTime = new Date(log.timestamp).toLocaleString('vi-VN');
        } catch (_) {}
        return [
          log.timestamp,
          displayTime,
          log.username,
          log.userDisplayName,
          log.userRole,
          log.googleEmail || '',
          log.module,
          log.action,
          log.summary,
          log.details || '',
          log.id
        ];
      })
  ];

  // 3.19 Sheet Bang_ChiLuong (Theo dõi chi lương & công nợ lương)
  const empByIdMap = new Map((data.employees || []).map(e => [e.id, e]));
  const disbursementHeader = [
    'ID',
    'Ngày Chi Lương',
    'Kỳ Lương (YYYY-MM)',
    'Mã Nhân Viên',
    'Số CCCD',
    'Họ Tên Người Lao Động',
    'Phòng Ban',
    'Số Tiền Đã Thanh Toán',
    'Hình Thức Chi Trả',
    'Số Chứng Từ / UNC',
    'Ghi Chú',
    'ID Nhân Viên',
    'Người Tạo',
    'Thời Gian Tạo'
  ];
  const disbursementRows: string[][] = [
    disbursementHeader,
    ...(data.salaryDisbursements || [])
      .slice()
      .sort((a, b) => (b.paymentDate || '').localeCompare(a.paymentDate || '') || (b.createdAt || '').localeCompare(a.createdAt || ''))
      .map(item => {
        const emp = empByIdMap.get(item.employeeId);
        const depId = item.departmentId || emp?.departmentId || '';
        return [
          item.id,
          item.paymentDate || '',
          item.payrollMonth || '',
          item.employeeCode || emp?.employeeCode || '',
          item.idCardNumber || emp?.idCardNumber || '',
          item.fullName || emp?.fullName || '',
          depMap.get(depId) || depId || '',
          String(item.paidAmount || 0),
          item.paymentMethod === 'cash' ? 'Tiền mặt' : 'Chuyển khoản',
          item.referenceCode || '',
          item.note || '',
          item.employeeId || '',
          item.createdBy || '',
          item.createdAt || ''
        ];
      })
  ];

  // 6. Gửi toàn bộ các bảng dữ liệu bằng API values:batchUpdate duy nhất với valueInputOption: 'RAW'
  // RAW đảm bảo Google Sheets lưu trữ nguyên bản toàn bộ dưới dạng TEXT, không tự động parse số hay ngày tháng!
  const updates = [
    { range: 'HeThong_CaiDat!A1', values: settingsRows },
    { range: 'DanhMuc_PhongBan!A1', values: departmentRows },
    { range: 'DanhMuc_ChucVu!A1', values: positionRows },
    { range: 'NgayNghi_LeTet!A1', values: holidayRows },
    { range: 'BieuThue_TNCN!A1', values: taxBracketRows },
    { range: 'DanhSach_NhanVien!A1', values: employeeRows },
    { range: 'QuaTrinh_LamViec!A1', values: workHistoryRows },
    { range: 'QuaTrinh_BHXH!A1', values: insuranceHistoryRows },
    { range: 'NguoiPhuThuoc!A1', values: dependentRows },
    { range: 'QuaTrinh_GiamTruNPT!A1', values: dependentHistoryRows },
    { range: 'BaoHiemXaHoi!A1', values: insuranceRows },
    { range: 'DangKy_AnCa!A1', values: mealRows },
    { range: 'DanhMuc_PhuCap!A1', values: allowanceCatalogRows },
    { range: 'PhuCap_DacThu!A1', values: allowanceRows },
    { range: 'Bang_ChamCong!A1', values: timekeepingRows },
    { range: 'Bang_ThanhToanLuong!A1', values: payrollRows },
    { range: 'Bang_ChiLuong!A1', values: disbursementRows },
    { range: 'NgayCongChuan_Thang!A1', values: monthlyStandardRows },
    { range: 'CauHinh_TyLeBHXH!A1', values: insuranceRatePeriodRows },
    { range: 'CauHinh_LuongThue_ThoiDiem!A1', values: payrollTaxPeriodRows },
    { range: 'TuyChon_ThueTNCN_Thang!A1', values: monthlyTaxOptionRows },
    { range: 'NhatKy_HoatDong!A1', values: activityLogRows },
    ...(data.users && data.users.length > 0 ? [{ range: 'TaiKhoan_NguoiDung!A1', values: userRows }] : [])
  ];

  const batchRes = await fetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${cleanId}/values:batchUpdate`,
    {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${token}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({
        valueInputOption: 'RAW', // Lưu dưới dạng TEXT thô, giữ nguyên 100% định dạng chuỗi
        data: updates.map(u => ({
          range: u.range,
          majorDimension: 'ROWS',
          values: sanitizeValues(u.values)
        }))
      })
    }
  );

  if (!batchRes.ok) {
    let errMsg = batchRes.statusText;
    try {
      const errJson = await batchRes.json();
      errMsg = errJson?.error?.message || errMsg;
    } catch (_) {}
    if (batchRes.status === 401 || batchRes.status === 403) {
      invalidateGoogleToken('Phiên đăng nhập Google Drive đã hết hạn hoặc mất quyền ghi.');
    }
    throw new Error(`Đẩy dữ liệu lên Google Sheets thất bại (${batchRes.status}): ${errMsg}`);
  }

  const batchResult = await batchRes.json();

  // 7. Chỉ dọn phần dòng thừa bên dưới dữ liệu mới SAU KHI batchUpdate đã ghi thành công
  // (Không bao giờ xóa trắng sheet trước khi ghi, và không xóa TaiKhoan_NguoiDung nếu không ghi)
  const trailingClearRanges = updates
    .map(u => {
      const sheetName = u.range.split('!')[0];
      const nextRow = Math.max(2, u.values.length + 1);
      return `${sheetName}!A${nextRow}:ZZ5000`;
    });

  if (trailingClearRanges.length > 0) {
    try {
      await fetch(
        `https://sheets.googleapis.com/v4/spreadsheets/${cleanId}/values:batchClear`,
        {
          method: 'POST',
          headers: {
            Authorization: `Bearer ${token}`,
            'Content-Type': 'application/json'
          },
          body: JSON.stringify({ ranges: trailingClearRanges })
        }
      );
    } catch (clearErr) {
      console.warn('Lưu ý dọn dòng thừa sau khi ghi:', clearErr);
    }
  }

  // 8. Thiết lập định dạng TEXT thuần túy cho toàn bộ các sheet
  try {
    const formatRequests: any[] = [];
    for (const sheetName of SHEET_NAMES) {
      const sheetId = existingSheetsMap.get(sheetName);
      if (sheetId !== undefined) {
        formatRequests.push({
          repeatCell: {
            range: {
              sheetId: sheetId,
              startRowIndex: 0,
              startColumnIndex: 0
            },
            cell: {
              userEnteredFormat: {
                numberFormat: {
                  type: 'TEXT'
                }
              }
            },
            fields: 'userEnteredFormat.numberFormat'
          }
        });
      }
    }
    if (formatRequests.length > 0) {
      await fetch(
        `https://sheets.googleapis.com/v4/spreadsheets/${cleanId}:batchUpdate`,
        {
          method: 'POST',
          headers: {
            Authorization: `Bearer ${token}`,
            'Content-Type': 'application/json'
          },
          body: JSON.stringify({ requests: formatRequests })
        }
      );
    }
  } catch (fmtErr) {
    console.warn('Lưu ý thiết lập định dạng TEXT cho sheet:', fmtErr);
  }

  let modifiedTime: string | null = null;
  try {
    const meta = await fetchDriveFileMeta(cleanId);
    modifiedTime = meta?.modifiedTime || new Date().toISOString();
  } catch (_) {
    modifiedTime = new Date().toISOString();
  }

  markSpreadsheetHydrated(cleanId, true, {
    employeeCount: data.employees?.length || 0,
    dependentCount: data.dependents?.length || 0,
    timekeepingCount: data.timekeepings?.length || 0,
    hasCompanyName: Boolean(data.settings?.companyName?.trim())
  });

  return {
    totalUpdatedCells: batchResult.totalUpdatedCells || 0,
    modifiedTime
  };
};

/**
 * Đồng bộ riêng bảng Nhật Ký Hoạt Động (NhatKy_HoatDong) lên Google Sheets.
 * Dùng cho sự kiện ghi nhận đăng nhập mà không ghi đè toàn bộ 22 tab dữ liệu nghiệp vụ.
 */
export const syncActivityLogsOnlyToSheet = async (
  spreadsheetId: string,
  activityLogs: ActivityLogEntry[]
): Promise<{ totalUpdatedCells: number; modifiedTime: string | null }> => {
  const isDemo = localStorage.getItem('payroll_is_demo_mode') === 'true';
  if (isDemo) {
    throw new Error('Chế độ Dữ liệu mẫu nội bộ đã khóa đồng bộ Google Sheets.');
  }

  const cleanId = extractSpreadsheetId(spreadsheetId);
  if (!cleanId || !isSpreadsheetHydrated(cleanId)) {
    throw new Error('CHẶN ĐỒNG BỘ: Chưa nạp xong dữ liệu từ Google Sheets.');
  }

  const token = await getAccessToken();
  if (!token) {
    throw new Error('Phiên đăng nhập Google đã hết hạn.');
  }

  const metaRes = await fetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${cleanId}?fields=sheets.properties.title`,
    { headers: { Authorization: `Bearer ${token}` } }
  );
  if (!metaRes.ok) {
    if (metaRes.status === 401 || metaRes.status === 403) {
      invalidateGoogleToken('Phiên đăng nhập Google Drive đã hết hạn hoặc mất quyền truy cập.');
    }
    throw new Error(`Không thể kiểm tra tab NhatKy_HoatDong (${metaRes.status}).`);
  }
  const metaJson = await metaRes.json();
  const hasLogTab = (metaJson.sheets || []).some(
    (s: any) => s.properties?.title === 'NhatKy_HoatDong'
  );
  if (!hasLogTab) {
    const addRes = await fetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${cleanId}:batchUpdate`,
      {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json'
        },
        body: JSON.stringify({
          requests: [{ addSheet: { properties: { title: 'NhatKy_HoatDong' } } }]
        })
      }
    );
    if (!addRes.ok) {
      throw new Error('Không thể tạo tab NhatKy_HoatDong trên Google Sheets.');
    }
  }

  const activityLogHeader = [
    'Thời Gian (ISO)',
    'Thời Gian Thực Hiện',
    'Tài Khoản',
    'Tên Người Thực Hiện',
    'Vai Trò',
    'Email Google',
    'Phân Hệ',
    'Hành Động',
    'Nội Dung Thực Hiện',
    'Chi Tiết',
    'ID'
  ];
  const activityLogRows: string[][] = [
    activityLogHeader,
    ...(activityLogs || [])
      .slice()
      .sort((a, b) => (b.timestamp || '').localeCompare(a.timestamp || ''))
      .slice(0, 2000)
      .map(log => {
        let displayTime = log.timestamp;
        try {
          displayTime = new Date(log.timestamp).toLocaleString('vi-VN');
        } catch (_) {}
        return [
          log.timestamp,
          displayTime,
          log.username,
          log.userDisplayName,
          log.userRole,
          log.googleEmail || '',
          log.module,
          log.action,
          log.summary,
          log.details || '',
          log.id
        ];
      })
  ];

  const updateRes = await fetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${cleanId}/values/${encodeURIComponent('NhatKy_HoatDong!A1')}?valueInputOption=RAW`,
    {
      method: 'PUT',
      headers: {
        Authorization: `Bearer ${token}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({
        range: 'NhatKy_HoatDong!A1',
        majorDimension: 'ROWS',
        values: sanitizeValues(activityLogRows)
      })
    }
  );

  if (!updateRes.ok) {
    if (updateRes.status === 401 || updateRes.status === 403) {
      invalidateGoogleToken('Phiên đăng nhập Google Drive đã hết hạn hoặc mất quyền ghi.');
    }
    throw new Error(`Ghi nhật ký hoạt động thất bại (${updateRes.status}).`);
  }

  const updJson = await updateRes.json();
  try {
    await fetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${cleanId}/values:batchClear`,
      {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json'
        },
        body: JSON.stringify({
          ranges: [`NhatKy_HoatDong!A${Math.max(2, activityLogRows.length + 1)}:ZZ5000`]
        })
      }
    );
  } catch (_) {}

  let modifiedTime: string | null = null;
  try {
    const meta = await fetchDriveFileMeta(cleanId);
    modifiedTime = meta?.modifiedTime || new Date().toISOString();
  } catch (_) {
    modifiedTime = new Date().toISOString();
  }

  return {
    totalUpdatedCells: updJson.updatedCells || 0,
    modifiedTime
  };
};

/**
 * Khởi tạo cấu trúc dữ liệu rỗng cho một công ty mới
 */
export const createEmptyCompanyData = (newCompany: NewCompanyInput): FullPayrollData => {
  const currentYear = newCompany.currentYear || new Date().getFullYear();
  const currentMonth = newCompany.currentMonth || (new Date().getMonth() + 1);

  const cleanSettings: SystemSettings = {
    ...EMPTY_SETTINGS,
    companyName: newCompany.companyName,
    taxCode: newCompany.taxCode || '',
    directorName: newCompany.directorName || '',
    chiefAccountantName: newCompany.chiefAccountantName || '',
    reportPreparerName: '',
    address: newCompany.address || '',
    phoneNumber: newCompany.phoneNumber || '',
    currentYear,
    currentMonth,
    departments: [],
    positions: [],
    holidays: [],
    allowanceCatalog: [],
    monthlyStandardConfigs: {},
    monthlyPolicyConfigs: {},
    monthlyEmployeeTaxMethods: {},
    monthlyOtherTaxDeductions: {},
    monthlyPayrollStatuses: {},
    insuranceRatePeriods: [],
    otRatePeriods: [],
    familyDeductionPeriods: [],
    taxBracketPeriods: [],
    taxWithholdingPeriods: [],
    taxExemptionPeriods: [],
    taxBrackets: [],
    taxExemptionRules: { ...EMPTY_SETTINGS.taxExemptionRules! }
  };

  return {
    settings: cleanSettings,
    employees: [],
    dependents: [],
    insurances: [],
    mealRegistrations: [],
    specialAllowances: [],
    timekeepings: [],
    payrolls: [],
    salaryDisbursements: [],
    activityLogs: []
  };
};

/**
 * Lấy danh sách các bảng tính Google Sheets tập trung trong thư mục HR-Salary trên Google Drive.
 */
export const listDriveSpreadsheets = async (): Promise<{
  folder: DriveFolderInfo;
  files: DriveSpreadsheetItem[];
}> => {
  const token = await getAccessToken();
  if (!token) throw new Error('Chưa đăng nhập Google hoặc phiên làm việc đã hết hạn.');

  const folder = await getOrCreateHRSalaryFolder(token);

  try {
    const query = encodeURIComponent(
      `'${folder.id}' in parents and mimeType = 'application/vnd.google-apps.spreadsheet' and trashed = false`
    );
    const res = await fetch(
      `https://www.googleapis.com/drive/v3/files?q=${query}&orderBy=modifiedTime desc&fields=files(id,name,webViewLink,modifiedTime,owners(emailAddress))&pageSize=100`,
      {
        headers: { Authorization: `Bearer ${token}` }
      }
    );

    if (!res.ok) {
      if (res.status === 401 || res.status === 403) {
        invalidateGoogleToken('Phiên đăng nhập Google Drive đã hết hạn hoặc mất quyền đọc.');
      }
      const err = await res.text();
      console.warn('Lỗi gọi Drive files.list trong thư mục HR-Salary:', err);
      return { folder, files: [] };
    }

    const data = await res.json();
    const files: DriveSpreadsheetItem[] = (data.files || []).map((f: any) => ({
      id: f.id,
      name: f.name,
      webViewLink: f.webViewLink,
      modifiedTime: f.modifiedTime,
      ownerEmail: f.owners?.[0]?.emailAddress
    }));
    return { folder, files };
  } catch (error) {
    console.error('Lỗi khi tải danh sách spreadsheet từ thư mục HR-Salary:', error);
    return { folder, files: [] };
  }
};

/**
 * Trích xuất Spreadsheet ID từ URL hoặc chuỗi ID
 */
export const extractSpreadsheetId = (input: string): string => {
  const trimmed = input.trim();
  const match = trimmed.match(/\/d\/([a-zA-Z0-9-_]+)/);
  if (match && match[1]) {
    return match[1];
  }
  return trimmed;
};

/**
 * Lấy thông tin chi tiết một Spreadsheet từ ID
 */
export const fetchSpreadsheetDetails = async (
  spreadsheetId: string
): Promise<{ id: string; title: string; url: string }> => {
  const token = await getAccessToken();
  if (!token) throw new Error('Chưa đăng nhập Google hoặc phiên làm việc đã hết hạn.');

  const cleanId = extractSpreadsheetId(spreadsheetId);
  const res = await fetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${cleanId}?fields=spreadsheetId,properties.title,spreadsheetUrl`,
    {
      headers: { Authorization: `Bearer ${token}` }
    }
  );

  if (!res.ok) {
    throw new Error('Không thể tìm thấy hoặc không có quyền truy cập bảng tính này.');
  }

  const data = await res.json();
  return {
    id: data.spreadsheetId,
    title: data.properties?.title || 'Bảng tính Google Sheets',
    url: data.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${data.spreadsheetId}/edit`
  };
};

/**
 * Tạo mới cơ sở dữ liệu trên Google Sheets cho một công ty mới hoàn toàn
 */
export const createNewCompanySpreadsheet = async (
  companyInfo: NewCompanyInput,
  initialUsers?: AppUser[]
): Promise<{
  id: string;
  url: string;
  title: string;
  cleanData: FullPayrollData;
  folder: DriveFolderInfo;
  modifiedTime: string | null;
}> => {
  const token = await getAccessToken();
  if (!token) throw new Error('Chưa đăng nhập Google hoặc phiên làm việc đã hết hạn.');

  const folder = await getOrCreateHRSalaryFolder(token);
  const cleanData = createEmptyCompanyData(companyInfo);
  if (initialUsers && initialUsers.length > 0) {
    cleanData.users = initialUsers;
  }
  const title = `Bảng Lương & Nhân Sự - ${companyInfo.companyName.trim()}`;

  const createRes = await fetch('https://sheets.googleapis.com/v4/spreadsheets', {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({
      properties: { title },
      sheets: SHEET_NAMES.map(name => ({
        properties: { title: name }
      }))
    })
  });

  if (!createRes.ok) {
    const errorText = await createRes.text();
    throw new Error(`Tạo Google Spreadsheet thất bại: ${errorText}`);
  }

  const createdData = await createRes.json();
  const id = createdData.spreadsheetId;
  const url = createdData.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${id}/edit`;

  await moveSpreadsheetToFolder(id, folder.id, token);
  const exportRes = await exportDataToGoogleSheets(id, cleanData, { allowInitialCreation: true });
  markSpreadsheetHydrated(id, true);

  return {
    id,
    url,
    title,
    cleanData,
    folder,
    modifiedTime: exportRes.modifiedTime
  };
};

/**
 * Đọc metadata tệp (modifiedTime, tên, link) từ Google Drive API
 */
export const fetchDriveFileMeta = async (
  spreadsheetId: string
): Promise<{ id: string; name: string; modifiedTime: string | null; webViewLink?: string; ownerEmail?: string } | null> => {
  const token = await getAccessToken();
  if (!token) return null;
  const cleanId = extractSpreadsheetId(spreadsheetId);
  if (!cleanId) return null;

  try {
    const res = await fetch(
      `https://www.googleapis.com/drive/v3/files/${cleanId}?fields=id,name,modifiedTime,webViewLink,owners(emailAddress)`,
      { headers: { Authorization: `Bearer ${token}` } }
    );
    if (!res.ok) return null;
    const json = await res.json();
    return {
      id: json.id || cleanId,
      name: json.name || '',
      modifiedTime: json.modifiedTime || null,
      webViewLink: json.webViewLink,
      ownerEmail: json.owners?.[0]?.emailAddress
    };
  } catch (_) {
    return null;
  }
};

/**
 * Đọc toàn bộ dữ liệu cấu hình công ty, danh mục phòng ban, chức vụ, ngày nghỉ lễ tết,
 * cơ sở tính lương, BHXH, thuế, tài khoản và toàn bộ nhân sự từ Google Sheets về ứng dụng.
 */
export const importFullDataFromGoogleSheets = async (
  spreadsheetId: string
): Promise<Partial<FullPayrollData> & { remoteModifiedTime?: string | null }> => {
  const token = await getAccessToken();
  if (!token) throw new Error('Chưa đăng nhập Google hoặc phiên làm việc đã hết hạn.');

  const cleanId = extractSpreadsheetId(spreadsheetId);
  const result: Partial<FullPayrollData> & { remoteModifiedTime?: string | null } = {};

  // 0. Kiểm tra metadata spreadsheet & danh sách sheet tabs hiện có (1 request)
  let metaRes: Response;
  try {
    metaRes = await fetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${cleanId}?fields=spreadsheetId,properties.title,sheets.properties.title`,
      { headers: { Authorization: `Bearer ${token}` } }
    );
  } catch (networkErr: any) {
    markSpreadsheetHydrated(null, false);
    notifyGoogleNetworkError('Mất kết nối mạng khi đọc thông tin bảng tính từ Google Drive.');
    throw new Error(`Mất kết nối tới Google Drive: ${networkErr?.message || 'Lỗi mạng'}`);
  }

  if (metaRes.status === 401 || metaRes.status === 403) {
    markSpreadsheetHydrated(null, false);
    invalidateGoogleToken('Phiên đăng nhập Google Drive đã hết hạn hoặc mất quyền truy cập.');
    throw new Error('Phiên đăng nhập Google đã hết hạn hoặc không có quyền truy cập bảng tính.');
  }
  if (metaRes.status === 404) {
    markSpreadsheetHydrated(null, false);
    throw new Error('Không tìm thấy file Google Spreadsheet này hoặc bạn chưa được cấp quyền truy cập.');
  }
  if (!metaRes.ok) {
    markSpreadsheetHydrated(null, false);
    throw new Error(`Không thể đọc cấu trúc Google Sheets (HTTP ${metaRes.status}).`);
  }

  const metaJson = await metaRes.json();
  const existingTabs = new Set<string>(
    (metaJson.sheets || [])
      .map((s: any) => String(s.properties?.title || '').trim())
      .filter(Boolean)
  );

  // 0b. Đọc đồng thời toàn bộ các tab hiện có bằng 1 request values:batchGet (tránh lỗi 429 & không bao giờ nuốt lỗi)
  const candidateRanges: Array<{ tab: string; range: string }> = [
    { tab: 'HeThong_CaiDat', range: 'HeThong_CaiDat!A1:D100' },
    { tab: 'CaiDat_HeThong', range: 'CaiDat_HeThong!A1:D100' },
    { tab: 'DanhMuc_PhongBan', range: 'DanhMuc_PhongBan!A1:I500' },
    { tab: 'DanhMuc_ChucVu', range: 'DanhMuc_ChucVu!A1:D500' },
    { tab: 'NgayNghi_LeTet', range: 'NgayNghi_LeTet!A1:D500' },
    { tab: 'BieuThue_TNCN', range: 'BieuThue_TNCN!A1:G50' },
    { tab: 'NgayCongChuan_Thang', range: 'NgayCongChuan_Thang!A1:G1000' },
    { tab: 'CauHinh_TyLeBHXH', range: 'CauHinh_TyLeBHXH!A1:L500' },
    { tab: 'CauHinh_LuongThue_ThoiDiem', range: 'CauHinh_LuongThue_ThoiDiem!A1:H1000' },
    { tab: 'TuyChon_ThueTNCN_Thang', range: 'TuyChon_ThueTNCN_Thang!A1:I5000' },
    { tab: 'DanhMuc_PhuCap', range: 'DanhMuc_PhuCap!A1:I500' },
    { tab: 'DanhSach_NhanVien', range: 'DanhSach_NhanVien!A1:AH5000' },
    { tab: 'QuaTrinh_LamViec', range: 'QuaTrinh_LamViec!A1:P5000' },
    { tab: 'NguoiPhuThuoc', range: 'NguoiPhuThuoc!A1:J5000' },
    { tab: 'QuaTrinh_GiamTruNPT', range: 'QuaTrinh_GiamTruNPT!A1:L5000' },
    { tab: 'BaoHiemXaHoi', range: 'BaoHiemXaHoi!A1:Z5000' },
    { tab: 'QuaTrinh_BHXH', range: 'QuaTrinh_BHXH!A1:J5000' },
    { tab: 'DangKy_AnCa', range: 'DangKy_AnCa!A1:O5000' },
    { tab: 'PhuCap_DacThu', range: 'PhuCap_DacThu!A1:I5000' },
    { tab: 'Bang_ChamCong', range: 'Bang_ChamCong!A1:AT5000' },
    { tab: 'Bang_ThanhToanLuong', range: 'Bang_ThanhToanLuong!A1:AG5000' },
    { tab: 'Bang_ChiLuong', range: 'Bang_ChiLuong!A1:N10000' },
    { tab: 'TaiKhoan_NguoiDung', range: 'TaiKhoan_NguoiDung!A1:I1000' },
    { tab: 'NhatKy_HoatDong', range: 'NhatKy_HoatDong!A1:K5000' }
  ];

  const tabsToFetch = candidateRanges.filter(item => {
    if (item.tab === 'CaiDat_HeThong' && existingTabs.has('HeThong_CaiDat')) {
      return false;
    }
    return existingTabs.has(item.tab);
  });

  const tabValuesMap = new Map<string, string[][]>();
  if (tabsToFetch.length > 0) {
    const queryParams = tabsToFetch.map(t => `ranges=${encodeURIComponent(t.range)}`).join('&');
    let batchRes: Response;
    try {
      batchRes = await fetch(
        `https://sheets.googleapis.com/v4/spreadsheets/${cleanId}/values:batchGet?${queryParams}`,
        { headers: { Authorization: `Bearer ${token}` } }
      );
    } catch (networkErr: any) {
      markSpreadsheetHydrated(null, false);
      notifyGoogleNetworkError('Mất kết nối mạng khi đọc dữ liệu từ Google Drive.');
      throw new Error(`Mất kết nối tới Google Drive: ${networkErr?.message || 'Lỗi mạng'}`);
    }

    if (batchRes.status === 401 || batchRes.status === 403) {
      markSpreadsheetHydrated(null, false);
      invalidateGoogleToken('Phiên đăng nhập Google Drive đã hết hạn hoặc mất quyền truy cập.');
      throw new Error('Phiên đăng nhập Google đã hết hạn hoặc không có quyền truy cập bảng tính.');
    }

    if (!batchRes.ok) {
      markSpreadsheetHydrated(null, false);
      let errDetail = '';
      try {
        const errJson = await batchRes.json();
        errDetail = errJson?.error?.message ? `: ${errJson.error.message}` : '';
      } catch (_) {}
      throw new Error(`Không thể nạp đầy đủ dữ liệu từ Google Sheets (HTTP ${batchRes.status})${errDetail}.`);
    }

    const batchJson = await batchRes.json();
    const valueRanges: Array<{ values?: string[][] }> = batchJson.valueRanges || [];
    if (valueRanges.length !== tabsToFetch.length) {
      markSpreadsheetHydrated(null, false);
      throw new Error('Dữ liệu nhận về từ Google Sheets chưa đầy đủ số bảng. Vui lòng nạp lại.');
    }

    tabsToFetch.forEach((t, idx) => {
      tabValuesMap.set(t.tab, valueRanges[idx]?.values || []);
    });
  }

  const getTabRows = (tabName: string, sliceStart = 0): string[][] => {
    const rows = tabValuesMap.get(tabName);
    if (!rows || rows.length === 0) return [];
    return sliceStart > 0 ? rows.slice(sliceStart) : rows;
  };

  // 1. Đọc sheet cài đặt hệ thống (HeThong_CaiDat hoặc CaiDat_HeThong)
  {
    let sRows = getTabRows('HeThong_CaiDat');
    if (!sRows || sRows.length <= 1) {
      sRows = getTabRows('CaiDat_HeThong');
    }

    const cleanKey = (str: string): string => {
      return (str || '')
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/[đĐ]/g, 'd')
        .toLowerCase()
        .replace(/[:\-–—_\/\\,\.]/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();
    };

    // Khởi tạo baseSettings hoàn toàn trống (tuyệt đối không lấy dữ liệu mẫu hay cache của DB khác)
    const baseSettings: SystemSettings = {
      ...EMPTY_SETTINGS,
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
      monthlyStandardConfigs: {},
      monthlyPolicyConfigs: {},
      monthlyEmployeeTaxMethods: {},
      monthlyOtherTaxDeductions: {},
      monthlyPayrollStatuses: {},
      taxExemptionRules: { ...EMPTY_SETTINGS.taxExemptionRules! }
    };

    if (sRows && sRows.length > 1) {
      const settingsMap = new Map<string, string>();
      let foundAddressFromRow: string | null = null;
      let foundPhoneFromRow: string | null = null;

      for (const row of sRows) {
        if (!row || row.length < 2) continue;
        const col0 = String(row[0] || '').trim();
        const col1 = String(row[1] || '').trim();
        const col2 = row[2] !== undefined ? String(row[2]).trim() : '';

        // Bỏ qua dòng tiêu đề bảng hoặc header nhóm nếu không có giá trị
        if (col0.startsWith('CẤU HÌNH') || col0.startsWith('Nhóm Thiết Lập') || col0.startsWith('CAU HINH')) continue;

        const cleanCol1 = cleanKey(col1);
        const cleanCol0 = cleanKey(col0);

        // Bắt trực tiếp Địa chỉ trụ sở từ hàng thông tin đơn vị
        if (cleanCol1 === 'dia chi tru so' || cleanCol1 === 'dia chi cong ty' || (cleanCol1 === 'dia chi' && col0.includes('I.'))) {
          if (col2) foundAddressFromRow = col2;
        } else if (cleanCol0 === 'dia chi tru so' || cleanCol0 === 'dia chi cong ty') {
          if (col1) foundAddressFromRow = col1;
        }

        // Bắt trực tiếp Số điện thoại liên hệ từ hàng thông tin đơn vị
        if (cleanCol1 === 'so dien thoai lien he' || cleanCol1 === 'so dien thoai' || (cleanCol1 === 'dien thoai' && col0.includes('I.'))) {
          if (col2 && col2 !== 'capped' && col2 !== 'fully_exempt' && !col2.includes('quy che')) {
            foundPhoneFromRow = col2;
          }
        } else if (cleanCol0 === 'so dien thoai lien he' || cleanCol0 === 'so dien thoai') {
          if (col1 && col1 !== 'capped' && col1 !== 'fully_exempt' && !col1.includes('quy che')) {
            foundPhoneFromRow = col1;
          }
        }

        // Nếu dòng có ít nhất 3 phần tử (định dạng 4 cột: [Nhóm, Chỉ số, Giá trị, Ghi chú] hoặc 3 cột [Nhóm, Chỉ số, Giá trị])
        if (row.length >= 3 && col1) {
          settingsMap.set(col1.toLowerCase(), col2);
          settingsMap.set(cleanKey(col1), col2);
        }
        if (col0 && col1 !== undefined && !col0.startsWith('I.') && !col0.startsWith('II.') && !col0.startsWith('III.') && !col0.startsWith('IV.') && !col0.startsWith('V.') && !col0.startsWith('VI.')) {
          settingsMap.set(col0.toLowerCase(), col1);
          settingsMap.set(cleanKey(col0), col1);
        }
      }

      const parseNumber = (key: string, defaultVal: number): number => {
        const raw = settingsMap.get(cleanKey(key)) ?? settingsMap.get(key.toLowerCase());
        if (!raw) return defaultVal;
        const cleaned = raw.replace(/[^\d.-]/g, '');
        const num = parseFloat(cleaned);
        return isNaN(num) ? defaultVal : num;
      };

      const parsePercent = (key: string, defaultVal: number): number => {
        const raw = settingsMap.get(cleanKey(key)) ?? settingsMap.get(key.toLowerCase());
        if (!raw) return defaultVal;
        const cleaned = raw.replace(/[^\d.-]/g, '');
        const num = parseFloat(cleaned);
        return isNaN(num) ? defaultVal : num;
      };

      const getStringVal = (keys: string[], defaultVal: string, isPhoneOrAddress = false): string => {
        for (const k of keys) {
          const ck = cleanKey(k);
          const direct = settingsMap.get(ck) ?? settingsMap.get(k.toLowerCase().trim());
          if (direct !== undefined && direct !== '') {
            if (isPhoneOrAddress && (direct === 'capped' || direct === 'fully_exempt' || direct === 'fully_taxable')) {
              continue; // Bỏ qua giá trị enum của quy tắc miễn thuế
            }
            return direct;
          }
        }
        for (const k of keys) {
          const ck = cleanKey(k);
          for (const [mk, mv] of settingsMap.entries()) {
            if (isPhoneOrAddress && (mk.includes('mien thue') || mk.includes('quy dinh') || mk.includes('tran'))) {
              continue; // Tránh nhầm với quy định miễn thuế điện thoại/xăng xe
            }
            if (mk.includes(ck) && mv && mv !== '') {
              if (isPhoneOrAddress && (mv === 'capped' || mv === 'fully_exempt' || mv === 'fully_taxable')) {
                continue;
              }
              return mv;
            }
          }
        }
        return defaultVal;
      };

      const resolvedAddress = foundAddressFromRow || getStringVal(
        ['địa chỉ trụ sở', 'địa chỉ công ty', 'địa chỉ', 'tru so', 'address', 'dia chi'],
        baseSettings.address,
        true
      );

      const resolvedPhone = foundPhoneFromRow || getStringVal(
        ['số điện thoại liên hệ', 'số điện thoại', 'điện thoại liên hệ', 'hotline', 'sđt', 'phone', 'so dien thoai'],
        baseSettings.phoneNumber,
        true
      );

      const importedSettings: SystemSettings = {
        ...baseSettings,
        companyName: getStringVal(['tên đơn vị / doanh nghiệp', 'tên đơn vị', 'tên công ty', 'doanh nghiệp', 'company', 'company name'], baseSettings.companyName),
        taxCode: getStringVal(['mã số thuế (mst)', 'mã số thuế', 'mst', 'tax code', 'tax id'], baseSettings.taxCode),
        address: resolvedAddress,
        phoneNumber: resolvedPhone,
        directorName: getStringVal(['giám đốc', 'director'], baseSettings.directorName),
        chiefAccountantName: getStringVal(['kế toán trưởng', 'chief accountant'], baseSettings.chiefAccountantName),
        reportPreparerName: getStringVal(['người lập biểu', 'preparer'], baseSettings.reportPreparerName),
        currentYear: parseNumber('năm làm việc', baseSettings.currentYear),
        currentMonth: parseNumber('tháng làm việc', baseSettings.currentMonth),
        
        // Cơ sở tính lương
        standardWorkDays: parseNumber('số ngày công chuẩn trong tháng', baseSettings.standardWorkDays),
        standardWorkHoursPerDay: parseNumber('giờ làm việc tiêu chuẩn / ngày', baseSettings.standardWorkHoursPerDay),
        fixedDaysOffPolicy: (settingsMap.get(cleanKey('chính sách ngày nghỉ cố định')) as FixedDaysOffPolicy) || baseSettings.fixedDaysOffPolicy,
        defaultSalaryBasis: (settingsMap.get(cleanKey('hình thức tính lương mặc định')) as SalaryCalculationBasis) || baseSettings.defaultSalaryBasis,

        // Tỷ lệ OT
        otWeekdayRate: parsePercent('tỷ lệ làm thêm ngày thường', (baseSettings.otWeekdayRate ?? 0) * 100) / 100,
        otWeekendRate: parsePercent('tỷ lệ làm thêm ngày nghỉ tuần (cn)', (baseSettings.otWeekendRate ?? 0) * 100) / 100,
        otHolidayRate: parsePercent('tỷ lệ làm thêm ngày lễ, tết, nghỉ có lương', (baseSettings.otHolidayRate ?? 0) * 100) / 100,
        otNightBonusRate: parsePercent('phụ cấp làm thêm ban đêm', (baseSettings.otNightBonusRate ?? 0) * 100) / 100,

        // Tỷ lệ BHXH NLĐ
        socialInsRateEmployee: parsePercent('tỷ lệ bhxh nlđ', baseSettings.socialInsRateEmployee),
        healthInsRateEmployee: parsePercent('tỷ lệ bhyt nlđ', baseSettings.healthInsRateEmployee),
        unemploymentInsRateEmployee: parsePercent('tỷ lệ bhtn nlđ', baseSettings.unemploymentInsRateEmployee),

        // Tỷ lệ BHXH DN
        socialInsRateEmployer: parsePercent('tỷ lệ bhxh doanh nghiệp (nsdlđ)', baseSettings.socialInsRateEmployer),
        healthInsRateEmployer: parsePercent('tỷ lệ bhyt doanh nghiệp (nsdlđ)', baseSettings.healthInsRateEmployer),
        unemploymentInsRateEmployer: parsePercent('tỷ lệ bhtn doanh nghiệp (nsdlđ)', baseSettings.unemploymentInsRateEmployer),
        tradeUnionRateEmployer: parsePercent('kinh phí công đoàn doanh nghiệp (kpcđ)', baseSettings.tradeUnionRateEmployer),

        // Thuế & Giảm trừ
        personalDeduction: parseNumber('giảm trừ gia cảnh bản thân (vnđ/tháng)', parseNumber('giảm trừ gia cảnh bản thân (vnđ)', baseSettings.personalDeduction)),
        dependentDeduction: parseNumber('giảm trừ 1 người phụ thuộc (vnđ/tháng)', parseNumber('giảm trừ người phụ thuộc (vnđ/người)', baseSettings.dependentDeduction)),
        standardMealPerDay: parseNumber('định mức ăn ca / ngày (vnđ/bữa)', parseNumber('định mức ăn ca / ngày (vnđ)', baseSettings.standardMealPerDay)),
        monthlyMealFlatRate: parseNumber('mức tiền ăn trưa khoán tối đa miễn thuế (vnđ/tháng)', parseNumber('mức tiền ăn trưa khoán tối đa miễn thuế (vnđ)', baseSettings.monthlyMealFlatRate)),
        defaultTaxMethod: (settingsMap.get(cleanKey('phương thức tính thuế mặc định')) as TaxCalculationMethod) || baseSettings.defaultTaxMethod || 'progressive',
        taxWithholdingRateResident: parsePercent('tỷ lệ khấu trừ tại nguồn cư trú (%)', baseSettings.taxWithholdingRateResident ?? 0),
        taxWithholdingThreshold: parseNumber('ngưỡng chi trả khấu trừ tại nguồn (vnđ/lần)', baseSettings.taxWithholdingThreshold ?? 0),
        taxWithholdingRateNonResident: parsePercent('thuế suất cá nhân không cư trú (%)', baseSettings.taxWithholdingRateNonResident ?? 0),

        // Tax exemption rules
        taxExemptionRules: {
          ...(baseSettings.taxExemptionRules || EMPTY_SETTINGS.taxExemptionRules!),
          otExemptMode: (settingsMap.get(cleanKey('quy định miễn thuế làm thêm giờ (ot)')) as any) || 'differential_only',
          otMonthlyHoursCap: parseNumber('trần giờ làm thêm / tháng miễn thuế (giờ)', baseSettings.taxExemptionRules?.otMonthlyHoursCap ?? 0),
          otYearlyHoursCap: parseNumber('trần giờ làm thêm / năm miễn thuế (giờ)', baseSettings.taxExemptionRules?.otYearlyHoursCap ?? 0),
          mealExemptMode: (settingsMap.get(cleanKey('quy định miễn thuế ăn ca tiền mặt')) as any) || 'capped',
          mealExemptMonthlyCap: parseNumber('trần miễn thuế ăn ca tiền mặt (vnđ/tháng)', baseSettings.taxExemptionRules?.mealExemptMonthlyCap ?? 0),
          uniformExemptMode: (settingsMap.get(cleanKey('quy định miễn thuế trang phục')) as any) || 'capped',
          uniformExemptMonthlyCap: parseNumber('trần miễn thuế trang phục (vnđ/tháng)', baseSettings.taxExemptionRules?.uniformExemptMonthlyCap ?? 0),
          legalNote: settingsMap.get(cleanKey('căn cứ pháp lý / ghi chú quy định')) || ''
        }
      };

      result.settings = importedSettings;
    }
  }

  // Khởi tạo settings trống nếu chưa có (tuyệt đối không điền dữ liệu mẫu)
  if (!result.settings) {
    result.settings = {
      ...EMPTY_SETTINGS,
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
      monthlyStandardConfigs: {},
      monthlyPolicyConfigs: {},
      monthlyEmployeeTaxMethods: {},
      monthlyOtherTaxDeductions: {},
      monthlyPayrollStatuses: {},
      taxExemptionRules: { ...EMPTY_SETTINGS.taxExemptionRules! }
    };
  }

  // 2. Đọc Danh Mục Phòng Ban Phân Cấp (DanhMuc_PhongBan)
  {
    const depRows = getTabRows('DanhMuc_PhongBan', 1);
    if (depRows.length > 0) {
      const rawDeps = depRows
        .filter(r => r && (r[0] || r[1]))
        .map((r, idx) => ({
          id: r[4] ? String(r[4]).trim() : `dep-imported-${idx + 1}`,
          code: String(r[0] || `PB-${idx + 1}`).trim().toUpperCase(),
          name: String(r[1] || `Phòng Ban ${idx + 1}`).trim(),
          managerName: r[2] ? String(r[2]).trim() : '',
          description: r[3] ? String(r[3]).trim() : '',
          rawLevel: r[5] ? String(r[5]).trim() : '',
          rawParentCode: r[6] ? String(r[6]).trim().toUpperCase() : '',
          rawParentId: r[7] ? String(r[7]).trim() : ''
        }));

      const idSet = new Set(rawDeps.map(d => d.id));
      const codeToIdMap = new Map(rawDeps.map(d => [d.code, d.id]));

      const resolvedDeps: Department[] = rawDeps.map(d => {
        let resolvedParentId: string | undefined;
        if (d.rawParentId && d.rawParentId !== d.id && idSet.has(d.rawParentId)) {
          resolvedParentId = d.rawParentId;
        } else if (d.rawParentCode && codeToIdMap.has(d.rawParentCode)) {
          const candidateId = codeToIdMap.get(d.rawParentCode)!;
          if (candidateId !== d.id) {
            resolvedParentId = candidateId;
          }
        }
        return {
          id: d.id,
          code: d.code,
          name: d.name,
          parentId: resolvedParentId,
          managerName: d.managerName,
          description: d.description
        };
      });

      if (resolvedDeps.length > 0) {
        result.settings.departments = normalizeDepartmentLevels(resolvedDeps);
      }
    }
  }

  // 3. Đọc Danh Mục Chức Vụ (DanhMuc_ChucVu)
  {
    const posRows = getTabRows('DanhMuc_ChucVu', 1);
    if (posRows.length > 0) {
      const positions: Position[] = posRows
        .filter(r => r && (r[0] || r[1]))
        .map((r, idx) => ({
          id: r[3] ? String(r[3]).trim() : `pos-imported-${idx + 1}`,
          code: String(r[0] || `CV-${idx + 1}`).trim().toUpperCase(),
          name: String(r[1] || `Chức Vụ ${idx + 1}`).trim(),
          responsibilityAllowance: Number(String(r[2] || '0').replace(/[^\d.-]/g, '')) || 0
        }));
      if (positions.length > 0) {
        result.settings.positions = positions;
      }
    }
  }

  // 4. Đọc Ngày Nghỉ Lễ Tết Trong Năm (NgayNghi_LeTet)
  {
    const rawHolRows = getTabRows('NgayNghi_LeTet');
    if (rawHolRows.length >= 1) {
      const holFirst = rawHolRows[0].map(c => String(c || '').trim().toLowerCase());
      const holHasHeader = holFirst.some(c => c.includes('ngày nghỉ') || c.includes('tên ngày nghỉ') || c.includes('hưởng nguyên lương'));
      const holRows = holHasHeader ? rawHolRows.slice(1) : rawHolRows;
      const holidays: Holiday[] = holRows
        .filter(r => r && String(r[0] || '').trim() && String(r[1] || '').trim())
        .map((r, idx) => ({
          id: r[3] ? String(r[3]).trim() : `hol-imported-${idx + 1}`,
          date: String(r[0]).trim(),
          name: String(r[1]).trim(),
          isPaid: !String(r[2] || '').toLowerCase().includes('không')
        }));
      result.settings.holidays = holidays;
    }
  }

  // 5. Đọc Biểu Thuế TNCN (BieuThue_TNCN)
  {
    const taxRows = getTabRows('BieuThue_TNCN', 1);
    if (taxRows.length > 0) {
      const taxBrackets: TaxBracket[] = taxRows
        .filter(r => r && r[0] && r[1])
        .map((r, idx) => {
          const bracketNum = Number(r[0]) || (idx + 1);
          const minVal = Number(String(r[2] || '0').replace(/[^\d.-]/g, '')) || 0;
          const maxStr = String(r[3] || '');
          const maxVal = maxStr.includes('Không giới hạn') || !maxStr ? null : (Number(maxStr.replace(/[^\d.-]/g, '')) || null);
          const rateRaw = String(r[4] || '5').replace('%', '').trim();
          const rateNum = Number(rateRaw) > 1 ? Number(rateRaw) / 100 : (Number(rateRaw) || 0.05);

          return {
            bracket: bracketNum,
            name: String(r[1]).trim(),
            min: minVal,
            max: maxVal,
            rate: rateNum,
            description: r[5] ? String(r[5]).trim() : ''
          };
        });
      if (taxBrackets.length > 0) {
        result.settings.taxBrackets = taxBrackets;
      }
    }
  }

  // 5a-1. Đọc Bảng Thiết Lập Ngày Công Chuẩn Từng Tháng (NgayCongChuan_Thang)
  {
    const stdMonthRows = getTabRows('NgayCongChuan_Thang');
    if (stdMonthRows.length > 1) {
      const parsedStandardConfigs: Record<string, number> = {};
      const parsedPolicyConfigs: Record<string, FixedDaysOffPolicy> = {};
      const validPolicies = new Set<string>([
        'sundays_and_half_saturdays',
        'all_sundays',
        'half_sundays',
        'all_weekends',
        'custom'
      ]);

      for (const r of stdMonthRows.slice(1)) {
        if (!r || !r[0]) continue;
        const mKey = normalizeToMonthKey(String(r[0]).trim());
        if (!mKey) continue;
        const polRaw = String(r[3] || '').trim();
        if (validPolicies.has(polRaw)) {
          parsedPolicyConfigs[mKey] = polRaw as FixedDaysOffPolicy;
        }
        const daysNum = Number(String(r[5] || '').replace(/[^\d.-]/g, ''));
        if (!isNaN(daysNum) && daysNum > 0) {
          parsedStandardConfigs[mKey] = daysNum;
        }
      }

      if (Object.keys(parsedStandardConfigs).length > 0) {
        result.settings.monthlyStandardConfigs = parsedStandardConfigs;
        const curKey = `${result.settings.currentYear}-${String(result.settings.currentMonth).padStart(2, '0')}`;
        if (parsedStandardConfigs[curKey] > 0) {
          result.settings.standardWorkDays = parsedStandardConfigs[curKey];
        }
      }
      if (Object.keys(parsedPolicyConfigs).length > 0) {
        result.settings.monthlyPolicyConfigs = parsedPolicyConfigs;
      }
    }
  }

  // 5a-2. Đọc Cấu Hình Tỷ Lệ Đóng BHXH Theo Từng Thời Điểm (CauHinh_TyLeBHXH)
  {
    const insPeriodRows = getTabRows('CauHinh_TyLeBHXH');
    if (insPeriodRows.length >= 1) {
      const parseNumCell = (val: any, fallback: number): number => {
        if (val === undefined || val === null || val === '') return fallback;
        const cleaned = String(val).replace('%', '').replace(/[^\d.-]/g, '');
        const num = parseFloat(cleaned);
        return isNaN(num) ? fallback : num;
      };
      const periods: InsuranceRatePeriod[] = insPeriodRows
        .slice(1)
        .filter(r => r && (r[0] || r[1]))
        .map((r, idx) => {
          const fromMonth = normalizeToMonthKey(String(r[1] || '').trim()) || String(r[1] || '').trim();
          const toRaw = String(r[2] || '').trim();
          const toMonth = toRaw ? (normalizeToMonthKey(toRaw) || toRaw) : '';
          return {
            id: r[11] ? String(r[11]).trim() : `irp-imp-${idx + 1}`,
            name: String(r[0] || `Giai đoạn ${fromMonth}`).trim(),
            fromMonth,
            toMonth,
            socialInsRateEmployee: parseNumCell(r[3], 8.0),
            healthInsRateEmployee: parseNumCell(r[4], 1.5),
            unemploymentInsRateEmployee: parseNumCell(r[5], 1.0),
            socialInsRateEmployer: parseNumCell(r[6], 17.5),
            healthInsRateEmployer: parseNumCell(r[7], 3.0),
            unemploymentInsRateEmployer: parseNumCell(r[8], 1.0),
            tradeUnionRateEmployer: parseNumCell(r[9], 2.0),
            note: r[10] ? String(r[10]).trim() : ''
          };
        })
        .filter(p => Boolean(p.fromMonth))
        .sort((a, b) => (b.fromMonth || '').localeCompare(a.fromMonth || ''));
      result.settings.insuranceRatePeriods = periods;
    }
  }

  // 5a-3. Đọc Cấu Hình Lương & Thuế Theo Từng Thời Điểm (CauHinh_LuongThue_ThoiDiem)
  {
    const ptRows = getTabRows('CauHinh_LuongThue_ThoiDiem');
    if (ptRows.length >= 1) {
      const otPeriods: OvertimeRatePeriod[] = [];
      const famPeriods: FamilyDeductionPeriod[] = [];
      const tbPeriods: TaxBracketPeriod[] = [];
      const twPeriods: TaxWithholdingPeriod[] = [];
      const tePeriods: TaxExemptionPeriod[] = [];

      for (let i = 1; i < ptRows.length; i++) {
        const r = ptRows[i];
        if (!r || !r[0] || !r[2]) continue;
        const kind = String(r[0] || '').trim();
        const name = String(r[1] || '').trim();
        const fromMonth = normalizeToMonthKey(String(r[2] || '').trim()) || String(r[2] || '').trim();
        const toRaw = String(r[3] || '').trim();
        const toMonth = toRaw ? (normalizeToMonthKey(toRaw) || toRaw) : '';
        const note = r[6] ? String(r[6]).trim() : '';
        const id = r[7] ? String(r[7]).trim() : `ptp-imp-${i}`;
        let payload: any = {};
        try {
          if (r[5]) payload = JSON.parse(String(r[5]));
        } catch (_) {
          continue;
        }
        if (!fromMonth) continue;

        if (kind === 'ot_rate') {
          otPeriods.push({
            id,
            name,
            fromMonth,
            toMonth,
            otWeekdayRate: Number(payload.otWeekdayRate ?? 1.5),
            otWeekendRate: Number(payload.otWeekendRate ?? 2.0),
            otHolidayRate: Number(payload.otHolidayRate ?? 3.0),
            otNightBonusRate: Number(payload.otNightBonusRate ?? 0.3),
            note
          });
        } else if (kind === 'family_deduction') {
          famPeriods.push({
            id,
            name,
            fromMonth,
            toMonth,
            personalDeduction: Number(payload.personalDeduction ?? 15500000),
            dependentDeduction: Number(payload.dependentDeduction ?? 6200000),
            monthlyMealFlatRate: Number(payload.monthlyMealFlatRate ?? 1200000),
            note
          });
        } else if (kind === 'tax_bracket' && Array.isArray(payload.brackets)) {
          tbPeriods.push({
            id,
            name,
            fromMonth,
            toMonth,
            brackets: payload.brackets,
            note
          });
        } else if (kind === 'tax_withholding') {
          twPeriods.push({
            id,
            name,
            fromMonth,
            toMonth,
            taxWithholdingRateResident: Number(payload.taxWithholdingRateResident ?? 10),
            taxWithholdingThreshold: Number(payload.taxWithholdingThreshold ?? 5000000),
            taxWithholdingRateNonResident: Number(payload.taxWithholdingRateNonResident ?? 20),
            note
          });
        } else if (kind === 'tax_exemption' && payload.rules) {
          tePeriods.push({
            id,
            name,
            fromMonth,
            toMonth,
            rules: payload.rules,
            note
          });
        }
      }

      const sortDesc = <T extends { fromMonth: string }>(arr: T[]) =>
        arr.sort((a, b) => (b.fromMonth || '').localeCompare(a.fromMonth || ''));

      result.settings.otRatePeriods = sortDesc(otPeriods);
      result.settings.familyDeductionPeriods = sortDesc(famPeriods);
      result.settings.taxBracketPeriods = sortDesc(tbPeriods);
      result.settings.taxWithholdingPeriods = sortDesc(twPeriods);
      result.settings.taxExemptionPeriods = sortDesc(tePeriods);
    }
  }

  // 5a-4. Đọc Tùy Chọn Thuế TNCN & Trạng Thái Lương Theo Tháng (TuyChon_ThueTNCN_Thang)
  {
    const optRows = getTabRows('TuyChon_ThueTNCN_Thang');
    if (optRows.length > 1) {
      const taxMethods: Record<string, TaxCalculationMethod> = {};
      const otherDeductions: Record<string, { amount: number; note?: string }> = {};
      const payrollStatuses: Record<string, PaymentStatus> = {};

      for (const r of optRows.slice(1)) {
        if (!r || (!r[7] && !(r[0] && r[8]))) continue;
        const mKey = normalizeToMonthKey(String(r[0] || '').trim()) || String(r[0] || '').trim();
        const empId = String(r[8] || '').trim();
        const compositeKey = String(r[7] || (mKey && empId ? `${mKey}_${empId}` : '')).trim();
        if (!compositeKey) continue;

        const methodRaw = String(r[3] || '').trim() as TaxCalculationMethod;
        if (
          methodRaw === 'progressive' ||
          methodRaw === 'withholding_resident' ||
          methodRaw === 'withholding_request' ||
          methodRaw === 'withholding_non_resident'
        ) {
          taxMethods[compositeKey] = methodRaw;
        }

        const dedAmtStr = String(r[4] || '').trim();
        const dedNote = String(r[5] || '').trim();
        if (dedAmtStr !== '' || dedNote !== '') {
          const dedAmt = Number(dedAmtStr.replace(/[^\d.-]/g, '')) || 0;
          otherDeductions[compositeKey] = { amount: dedAmt, note: dedNote };
        }

        const payStatusRaw = String(r[6] || '').trim() as PaymentStatus;
        if (payStatusRaw === 'draft' || payStatusRaw === 'approved' || payStatusRaw === 'paid') {
          payrollStatuses[compositeKey] = payStatusRaw;
        }
      }

      result.settings.monthlyEmployeeTaxMethods = taxMethods;
      result.settings.monthlyOtherTaxDeductions = otherDeductions;
      result.settings.monthlyPayrollStatuses = payrollStatuses;
    }
  }

  // 5b. Đọc Danh Mục Các Khoản Phụ Cấp (DanhMuc_PhuCap)
  {
    const rawCatRows = getTabRows('DanhMuc_PhuCap');
    if (rawCatRows.length >= 1) {
      const catFirst = rawCatRows[0].map(c => String(c || '').trim().toLowerCase());
      const catHasHeader = catFirst.some(c => c.includes('mã phụ cấp') || c.includes('tên khoản phụ cấp') || c.includes('mức mặc định'));
      const catRows = catHasHeader ? rawCatRows.slice(1) : rawCatRows;
      const catalog: AllowanceCatalogItem[] = catRows
        .filter(r => r && (String(r[0] || '').trim() || String(r[1] || '').trim()))
        .map((r, idx) => ({
          id: r[8] ? String(r[8]).trim() : `alw-cat-imp-${idx + 1}`,
          code: String(r[0] || `PC-${idx + 1}`).trim().toUpperCase(),
          name: String(r[1] || '').trim(),
          allowanceType: (String(r[2] || 'other').trim() || 'other') as AllowanceType,
          defaultAmount: Number(String(r[3] || '0').replace(/[^\d.-]/g, '')) || 0,
          isTaxable: !String(r[4] || '').toUpperCase().includes('MIỄN THUẾ'),
          targetSummary: String(r[5] || '').trim(),
          isActive: !String(r[6] || '').toLowerCase().includes('ngưng'),
          note: String(r[7] || '').trim()
        }))
        .filter(item => Boolean(item.name));
      result.settings.allowanceCatalog = catalog;
    }
  }

  // Đảm bảo các danh mục luôn là mảng hợp lệ (giữ nguyên [] nếu cơ sở dữ liệu trống)
  if (!Array.isArray(result.settings.departments)) {
    result.settings.departments = [];
  }
  if (!Array.isArray(result.settings.positions)) {
    result.settings.positions = [];
  }
  if (!Array.isArray(result.settings.allowanceCatalog)) {
    result.settings.allowanceCatalog = [];
  }

  // Tạo map tra cứu phòng ban & chức vụ cho danh sách nhân viên
  const depNameToId = new Map((result.settings.departments || []).map(d => [d.name.toLowerCase(), d.id]));
  const depCodeToId = new Map((result.settings.departments || []).map(d => [d.code.toLowerCase(), d.id]));
  const posNameToId = new Map((result.settings.positions || []).map(p => [p.name.toLowerCase(), p.id]));
  const posCodeToId = new Map((result.settings.positions || []).map(p => [p.code.toLowerCase(), p.id]));
  const defaultDepId = result.settings.departments[0]?.id || '';
  const defaultPosId = result.settings.positions[0]?.id || '';

  // 6. Đọc danh sách nhân viên (DanhSach_NhanVien)
  result.employees = [];
  {
    const rawEmpRows = getTabRows('DanhSach_NhanVien');
    if (rawEmpRows.length > 0) {
      // Nhận diện dòng tiêu đề cột
      const firstRow = rawEmpRows[0].map(c => String(c || '').trim().toLowerCase());
      const hasHeader = firstRow.some(c => 
        c.includes('mã nv') || c.includes('mã nhân viên') || c.includes('họ và tên') || c.includes('họ tên')
      );
      const headerRow = hasHeader ? firstRow : [];
      const dataRows = hasHeader ? rawEmpRows.slice(1) : rawEmpRows;

      const findColIdx = (keywords: string[], fallbackIdx: number): number => {
        if (!hasHeader) return fallbackIdx;
        const idx = headerRow.findIndex(h => keywords.some(k => h.includes(k)));
        return idx !== -1 ? idx : fallbackIdx;
      };

      const genderIdx = findColIdx(['giới tính'], -1);
      const nationalityIdx = findColIdx(['quốc tịch'], -1);
      const hasNewCols = genderIdx !== -1 || nationalityIdx !== -1;

      const codeIdx = findColIdx(['mã nhân viên', 'mã nv'], 0);
      const nameIdx = findColIdx(['họ và tên', 'họ tên'], 1);
      const idCardIdx = findColIdx(['số căn cước', 'căn cước', 'cccd', 'số cccd', 'cmnd'], hasNewCols ? 4 : 2);
      const birthIdx = findColIdx(['ngày sinh'], hasNewCols ? 5 : 3);
      const issueDateIdx = findColIdx(['ngày cấp'], hasNewCols ? 6 : 4);
      const issuePlaceIdx = findColIdx(['nơi cấp'], hasNewCols ? 7 : 5);
      const addressIdx = findColIdx(['địa chỉ'], hasNewCols ? 8 : 6);
      const phoneIdx = findColIdx(['số điện thoại', 'điện thoại', 'sđt'], hasNewCols ? 9 : 7);
      const emailIdx = findColIdx(['email'], hasNewCols ? 10 : 8);
      const depIdx = findColIdx(['phòng ban', 'bộ phận'], hasNewCols ? 11 : 9);
      const posIdx = findColIdx(['chức vụ'], hasNewCols ? 12 : 10);
      const statusIdx = findColIdx(['trạng thái'], hasNewCols ? 13 : 11);
      const startIdx = findColIdx(['ngày vào làm', 'ngày vào'], hasNewCols ? 14 : 12);

      const probStartIdx = findColIdx(['thử việc từ', 'thử việc bắt đầu'], -1);
      const probEndIdx = findColIdx(['thử việc đến', 'thử việc kết thúc'], -1);
      const resDateIdx = findColIdx(['ngày chính thức nghỉ việc', 'ngày nghỉ việc', 'chính thức nghỉ việc', 'ngày nghỉ'], -1);
      const transStartIdx = findColIdx(['điều chuyển từ', 'điều chuyển bắt đầu'], -1);
      const transEndIdx = findColIdx(['điều chuyển đến ngày', 'điều chuyển đến', 'điều chuyển kết thúc'], -1);
      const transLocIdx = findColIdx(['đơn vị/chi nhánh điều chuyển', 'chi nhánh điều chuyển', 'nơi điều chuyển', 'đơn vị đến'], -1);
      const matStartIdx = findColIdx(['nghỉ thai sản từ', 'thai sản từ'], -1);
      const matEndIdx = findColIdx(['nghỉ thai sản đến', 'thai sản đến'], -1);

      const basisIdx = findColIdx(['hình thức lương', 'loại lương'], hasNewCols ? 15 : 13);
      const salaryIdx = findColIdx(['mức lương', 'lương cơ bản', 'lương thỏa thuận'], hasNewCols ? 16 : 14);
      const percentIdx = findColIdx(['% lương', 'tỷ lệ lương', 'phần trăm'], hasNewCols ? 17 : 15);
      const bankAccIdx = findColIdx(['số tài khoản', 'stk'], hasNewCols ? 18 : 16);
      const bankNameIdx = findColIdx(['ngân hàng'], hasNewCols ? 19 : 17);
      const taxIdIdx = findColIdx(['mã số thuế', 'mst cá nhân', 'mst'], hasNewCols ? 20 : 18);
      const idIdx = findColIdx(['id hệ thống', 'id'], hasNewCols ? 21 : 19);

      result.employees = dataRows
        .filter(row => row && row.length > 0 && (row[codeIdx] || row[nameIdx]))
        .map((row, idx) => {
          const rawGender = genderIdx !== -1 && row[genderIdx] ? String(row[genderIdx]).trim() : '';
          const gender = rawGender.toLowerCase().includes('nữ') ? 'Nữ' 
            : rawGender.toLowerCase().includes('khác') ? 'Khác' 
            : rawGender ? 'Nam' : 'Nam';
          const nationality = nationalityIdx !== -1 && row[nationalityIdx] ? String(row[nationalityIdx]).trim() : 'Việt Nam';

          const depInput = String(row[depIdx] || '').trim().toLowerCase();
          const posInput = String(row[posIdx] || '').trim().toLowerCase();
          const depId = depNameToId.get(depInput) || depCodeToId.get(depInput) || defaultDepId;
          const posId = posNameToId.get(posInput) || posCodeToId.get(posInput) || defaultPosId;

          const workStatusStr = String(row[statusIdx] || '').toLowerCase();
          const workStatus = workStatusStr.includes('thử') ? 'probation'
            : workStatusStr.includes('nghỉ việc') || workStatusStr.includes('đã nghỉ') ? 'resigned'
            : workStatusStr.includes('chuyển') ? 'transferred'
            : workStatusStr.includes('thai sản') ? 'maternity' : 'active';

          const basisStr = String(row[basisIdx] || '').toLowerCase();
          const salaryBasis = basisStr.includes('ngày') ? 'daily'
            : basisStr.includes('giờ') ? 'hourly'
            : basisStr.includes('kpi') || basisStr.includes('phần trăm') ? 'percent' : 'monthly';

          const probStart = probStartIdx !== -1 && row[probStartIdx] ? String(row[probStartIdx]).trim() : undefined;
          const probEnd = probEndIdx !== -1 && row[probEndIdx] ? String(row[probEndIdx]).trim() : undefined;
          const resDate = resDateIdx !== -1 && row[resDateIdx] ? String(row[resDateIdx]).trim() : undefined;
          const transStart = transStartIdx !== -1 && row[transStartIdx] ? String(row[transStartIdx]).trim() : undefined;
          const transEnd = transEndIdx !== -1 && row[transEndIdx] ? String(row[transEndIdx]).trim() : undefined;
          const transLoc = transLocIdx !== -1 && row[transLocIdx] ? String(row[transLocIdx]).trim() : undefined;
          const matStart = matStartIdx !== -1 && row[matStartIdx] ? String(row[matStartIdx]).trim() : undefined;
          const matEnd = matEndIdx !== -1 && row[matEndIdx] ? String(row[matEndIdx]).trim() : undefined;

          return {
            id: row[idIdx] ? String(row[idIdx]).trim() : `emp-g-${idx + 1}`,
            employeeCode: String(row[codeIdx] || `NV-${idx + 1}`).trim(),
            fullName: String(row[nameIdx] || 'Chưa đặt tên').trim(),
            gender,
            nationality: nationality || 'Việt Nam',
            idCardNumber: String(row[idCardIdx] || '').trim(),
            birthDate: String(row[birthIdx] || '1990-01-01').trim(),
            issueDate: String(row[issueDateIdx] || '').trim(),
            issuePlace: String(row[issuePlaceIdx] || '').trim(),
            address: String(row[addressIdx] || '').trim(),
            phoneNumber: String(row[phoneIdx] || '').trim(),
            email: String(row[emailIdx] || '').trim(),
            departmentId: depId,
            positionId: posId,
            workStatus,
            startDate: String(row[startIdx] || '2024-01-01').trim(),
            probationStartDate: probStart || undefined,
            probationEndDate: probEnd || undefined,
            resignationDate: resDate || undefined,
            transferStartDate: transStart || undefined,
            transferEndDate: transEnd || undefined,
            transferLocation: transLoc || undefined,
            maternityStartDate: matStart || undefined,
            maternityEndDate: matEnd || undefined,
            salaryBasis,
            baseSalary: Number(String(row[salaryIdx] || '0').replace(/[^\d.-]/g, '')) || 10000000,
            salaryPercent: Number(row[percentIdx]) || 100,
            bankAccount: String(row[bankAccIdx] || '').trim(),
            bankName: String(row[bankNameIdx] || '').trim(),
            taxId: String(row[taxIdIdx] || '').trim()
          };
        });
    }
  }

  // Tra cứu mã nhân viên sang ID nhân viên
  const empIdSet = new Set(result.employees?.map(e => e.id) || []);
  const codeToEmpId = new Map(result.employees?.map(e => [e.employeeCode.toLowerCase(), e.id]) || []);

  // 6b. Đọc Quá Trình Làm Việc (QuaTrinh_LamViec)
  {
    const workHistRows = getTabRows('QuaTrinh_LamViec', 1);
    if (workHistRows.length > 0 && result.employees) {
      const empHistMap = new Map<string, WorkHistoryItem[]>();
      workHistRows.forEach((r, idx) => {
        if (!r || (!r[0] && !r[15])) return;
        const empCodePart = String(r[0] || '').trim().toLowerCase();
        const empIdPart = String(r[15] || '').trim();
        const targetEmp = result.employees?.find(e => 
          (empIdPart && e.id === empIdPart) || 
          (empCodePart && e.employeeCode.toLowerCase() === empCodePart)
        );
        if (!targetEmp) return;

        const fromMonth = String(r[3] || '').trim();
        if (!fromMonth) return;
        const toMonthRaw = String(r[4] || '').trim();
        const toMonth = (toMonthRaw.includes('áp dụng') || toMonthRaw.includes('hiện tại') || toMonthRaw.includes('nay')) ? undefined : toMonthRaw;

        const depInput = String(r[5] || '').trim().toLowerCase();
        const posInput = String(r[6] || '').trim().toLowerCase();
        const depId = depNameToId.get(depInput) || depCodeToId.get(depInput) || targetEmp.departmentId;
        const posId = posNameToId.get(posInput) || posCodeToId.get(posInput) || targetEmp.positionId;

        const statusStr = String(r[7] || '').toLowerCase();
        const workStatus = statusStr.includes('thử') ? 'probation'
          : statusStr.includes('chuyển') ? 'transferred'
          : statusStr.includes('thai sản') ? 'maternity'
          : statusStr.includes('nghỉ việc') || statusStr.includes('đã nghỉ') ? 'resigned' : 'active';

        const basisStr = String(r[8] || '').toLowerCase();
        const salaryBasis = basisStr.includes('ngày') ? 'daily'
          : basisStr.includes('giờ') ? 'hourly'
          : basisStr.includes('kpi') || basisStr.includes('phần trăm') ? 'percent' : 'monthly';

        const baseSalary = Number(String(r[9] || '0').replace(/[^\d.-]/g, '')) || targetEmp.baseSalary;
        const salaryPercent = Number(r[10]) || 100;
        const hourlyRate = Number(String(r[11] || '0').replace(/[^\d.-]/g, '')) || 0;
        const transferLocation = String(r[12] || '').trim() || undefined;
        const note = String(r[13] || '').trim();
        const id = r[14] ? String(r[14]).trim() : `wh-${targetEmp.id}-${idx}`;

        const item: WorkHistoryItem = {
          id,
          fromMonth,
          toMonth,
          departmentId: depId,
          positionId: posId,
          workStatus,
          salaryBasis,
          baseSalary,
          salaryPercent,
          hourlyRate,
          transferLocation,
          note
        };

        if (!empHistMap.has(targetEmp.id)) {
          empHistMap.set(targetEmp.id, []);
        }
        empHistMap.get(targetEmp.id)!.push(item);
      });

      result.employees.forEach(emp => {
        if (empHistMap.has(emp.id)) {
          emp.workHistory = empHistMap.get(emp.id)!.sort((a, b) => (a.fromMonth || '').localeCompare(b.fromMonth || ''));
        }
      });
    }
  }

  // 7. Đọc Người Phụ Thuộc (NguoiPhuThuoc)
  // Khởi tạo mảng rỗng mặc định: nếu sheet gốc chưa có người phụ thuộc thì KHÔNG giữ lại dữ liệu mẫu hay cache cũ
  result.dependents = [];
  const resolveEmpIdForDependent = (rawCol0: string): string => {
    const raw = rawCol0.trim();
    if (!raw) return '';
    if (empIdSet.has(raw)) return raw;
    const lower = raw.toLowerCase();
    if (codeToEmpId.has(lower)) return codeToEmpId.get(lower)!;
    // Định dạng xuất từ phần mềm: "MÃ_NV - Họ và Tên" (lưu ý MÃ_NV có thể chứa dấu "-")
    const dashSpacedPart = raw.split(/\s+-\s+/)[0].trim().toLowerCase();
    if (dashSpacedPart && codeToEmpId.has(dashSpacedPart)) {
      return codeToEmpId.get(dashSpacedPart)!;
    }
    for (const [code, id] of codeToEmpId.entries()) {
      if (lower === code || lower.startsWith(`${code} -`) || lower.startsWith(`${code}-`)) {
        return id;
      }
    }
    const firstDash = raw.split('-')[0].trim().toLowerCase();
    if (firstDash && codeToEmpId.has(firstDash)) {
      return codeToEmpId.get(firstDash)!;
    }
    return '';
  };

  {
    const rawDepRows = getTabRows('NguoiPhuThuoc');
    if (rawDepRows.length > 0) {
      const firstDepNorm = rawDepRows[0].map(c => String(c || '').trim().toLowerCase());
      const depHasHeader = firstDepNorm.some(
        c =>
          c.includes('mã nhân viên') ||
          c.includes('họ tên người phụ thuộc') ||
          c.includes('mối quan hệ') ||
          c.includes('bắt đầu giảm trừ') ||
          c.includes('id hệ thống')
      );
      const depRows = depHasHeader ? rawDepRows.slice(1) : rawDepRows;
      result.dependents = depRows
        .filter(r => r && String(r[0] || '').trim() && String(r[1] || '').trim())
        .map((r, idx) => {
          const empId = resolveEmpIdForDependent(String(r[0] || ''));
          return {
            id: r[9] ? String(r[9]).trim() : `dep-imp-${idx + 1}`,
            employeeId: empId,
            fullName: String(r[1] || '').trim(),
            taxCodeOrId: String(r[2] || '').trim(),
            relationship: (r[3] || 'Con') as any,
            birthDate: String(r[4] || '2015-01-01').trim(),
            startDate: String(r[5] || '2024-01-01').trim(),
            endDate: String(r[6] || '').includes('Hiện tại') ? undefined : String(r[6] || '').trim(),
            deductionAmount: Number(String(r[7] || '6200000').replace(/[^\d.-]/g, '')) || 6200000,
            note: String(r[8] || '').trim()
          };
        });
    }
  }

  // 7b. Đọc Quá Trình Tính Giảm Trừ Người Phụ Thuộc (QuaTrinh_GiamTruNPT)
  {
    const depHistRows = getTabRows('QuaTrinh_GiamTruNPT', 1);
    if (depHistRows.length > 0 && result.dependents && result.dependents.length > 0) {
      const depHistMap = new Map<string, DependentDeductionPeriod[]>();
      depHistRows.forEach((r, idx) => {
        if (!r || (!r[2] && !r[10])) return;
        const depIdCol = String(r[10] || '').trim();
        const depNameCol = String(r[2] || '').trim().toLowerCase();
        const depCccdCol = String(r[3] || '').trim().toLowerCase();
        const empIdCol = String(r[11] || '').trim();
        const empCodeCol = String(r[0] || '').trim().toLowerCase();

        const targetDep = result.dependents!.find(d => {
          if (depIdCol && d.id === depIdCol) return true;
          const empMatched = (empIdCol && d.employeeId === empIdCol) || (empCodeCol && codeToEmpId.get(empCodeCol) === d.employeeId);
          if (!empMatched) return false;
          if (depCccdCol && (d.taxCodeOrId || '').trim().toLowerCase() === depCccdCol) return true;
          return depNameCol && d.fullName.trim().toLowerCase() === depNameCol;
        });
        if (!targetDep) return;

        const fromMonth = String(r[4] || '').trim();
        if (!fromMonth) return;
        const toMonthRaw = String(r[5] || '').trim();
        const toMonth = (!toMonthRaw || toMonthRaw.includes('áp dụng') || toMonthRaw.includes('hiện tại') || toMonthRaw.includes('nay'))
          ? undefined
          : toMonthRaw;
        const statusRaw = String(r[6] || '').toLowerCase();
        const amount = Number(String(r[7] || '0').replace(/[^\d.-]/g, '')) || 0;
        const status: DependentDeductionPeriod['status'] =
          statusRaw.includes('tạm ngừng') || statusRaw.includes('ngừng')
            ? 'paused'
            : statusRaw.includes('kết thúc')
              ? 'ended'
              : amount > 0
                ? 'active'
                : 'paused';
        const note = String(r[8] || '').trim();
        const periodId = r[9] ? String(r[9]).trim() : `deph-${targetDep.id}-${idx + 1}`;

        const item: DependentDeductionPeriod = {
          id: periodId,
          fromMonth,
          toMonth,
          deductionAmount: amount,
          status,
          note
        };
        if (!depHistMap.has(targetDep.id)) {
          depHistMap.set(targetDep.id, []);
        }
        depHistMap.get(targetDep.id)!.push(item);
      });

      result.dependents.forEach(dep => {
        if (depHistMap.has(dep.id)) {
          dep.deductionHistory = depHistMap.get(dep.id)!.sort((a, b) => (a.fromMonth || '').localeCompare(b.fromMonth || ''));
        }
      });
    }
  }

  // Helper chuẩn hóa tháng bắt đầu đóng BHXH về YYYY-MM
  const normalizeInsuranceStartMonth = (rawVal: unknown): string | undefined => {
    const str = String(rawVal ?? '').trim();
    if (!str) return undefined;
    // Số serial date từ Google Sheets / Excel (nếu có)
    if (/^\d{4,6}(\.\d+)?$/.test(str)) {
      const serial = Number(str);
      if (serial > 20000 && serial < 90000) {
        const utcDays = Math.floor(serial - 25569);
        const d = new Date(utcDays * 86400 * 1000);
        if (!isNaN(d.getTime())) {
          return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, '0')}`;
        }
      }
    }
    const ymMatch = str.match(/^(\d{4})[-/](\d{1,2})(?:[-/]\d{1,2})?$/);
    if (ymMatch) {
      return `${ymMatch[1]}-${ymMatch[2].padStart(2, '0')}`;
    }
    const myMatch = str.match(/^(\d{1,2})[-/](\d{4})$/);
    if (myMatch) {
      return `${myMatch[2]}-${myMatch[1].padStart(2, '0')}`;
    }
    const dmyMatch = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
    if (dmyMatch) {
      return `${dmyMatch[3]}-${dmyMatch[2].padStart(2, '0')}`;
    }
    return str;
  };

  // 8. Đọc Bảo Hiểm Xã Hội (BaoHiemXaHoi)
  result.insurances = [];
  {
    const rawInsRows = getTabRows('BaoHiemXaHoi');
    if (rawInsRows.length > 0) {
      const firstRowNorm = rawInsRows[0].map(c => String(c || '').trim().toLowerCase());
      const hasHeader = firstRowNorm.some(
        c => c.includes('mã nv') || c.includes('tham gia bhxh') || c.includes('bắt đầu')
      );
      const headerRow = hasHeader ? firstRowNorm : [];
      const insRows = hasHeader ? rawInsRows.slice(1) : rawInsRows;

      const findCol = (keywords: string[], fallbackIdx: number) => {
        if (headerRow.length === 0) return fallbackIdx;
        const idx = headerRow.findIndex(h => keywords.some(k => h.includes(k)));
        return idx >= 0 ? idx : fallbackIdx;
      };

      const noteColIdx = findCol(['ghi chú'], 16);
      const startDateColIdx = findCol(['bắt đầu đóng', 'thời gian bắt đầu'], 17);
      const customRateColIdx = findCol(['tỷ lệ riêng'], 18);
      const sysIdColIdx = findCol(['id hệ thống'], 19);

      result.insurances = insRows
        .filter(r => r && String(r[0] || '').trim())
        .map((r, idx): InsuranceRecord | null => {
          const rawCode = String(r[0]).trim();
          const empCode = rawCode.toLowerCase();
          const empId = codeToEmpId.get(empCode) || (empIdSet.has(rawCode) ? rawCode : '');
          if (!empId) return null;
          const isPart = !String(r[4] || '').toLowerCase().includes('không');
          const insSalary = Number(String(r[5] || '0').replace(/[^\d.-]/g, '')) || 0;
          const startDate = normalizeInsuranceStartMonth(r[startDateColIdx]);
          const customRateRaw = String(r[customRateColIdx] || '').trim();
          let customSocialRate: number | undefined;
          let customHealthRate: number | undefined;
          let customUnempRate: number | undefined;
          if (customRateRaw.startsWith('{')) {
            try {
              const parsed = JSON.parse(customRateRaw);
              if (typeof parsed.s === 'number') customSocialRate = parsed.s;
              if (typeof parsed.h === 'number') customHealthRate = parsed.h;
              if (typeof parsed.u === 'number') customUnempRate = parsed.u;
            } catch (_) {}
          }
          const sysId = String(r[sysIdColIdx] || '').trim();

          return {
            id: sysId || `ins-imp-${idx + 1}`,
            employeeId: empId,
            isParticipating: isPart,
            insuranceSalary: insSalary,
            startDate,
            customSocialRate,
            customHealthRate,
            customUnempRate,
            note: String(r[noteColIdx] || '').trim()
          };
        })
        .filter((item): item is InsuranceRecord => item !== null);
    }
  }

  // 8b. Đọc Quá Trình Tham Gia BHXH (QuaTrinh_BHXH)
  {
    const insHistRows = getTabRows('QuaTrinh_BHXH', 1);
    if (insHistRows.length > 0 && result.insurances) {
      const insHistMap = new Map<string, InsuranceSalaryHistory[]>();
      insHistRows.forEach((r, idx) => {
        if (!r || (!r[0] && !r[9])) return;
        const empCodePart = String(r[0] || '').trim().toLowerCase();
        const empIdPart = String(r[9] || '').trim();
        const targetEmp = result.employees?.find(e => 
          (empIdPart && e.id === empIdPart) || 
          (empCodePart && e.employeeCode.toLowerCase() === empCodePart)
        );
        if (!targetEmp) return;

        const fromMonth = normalizeInsuranceStartMonth(r[3]) || String(r[3] || '').trim();
        if (!fromMonth) return;
        const toMonthRaw = String(r[4] || '').trim();
        const toMonth = (toMonthRaw.includes('áp dụng') || toMonthRaw.includes('hiện tại') || toMonthRaw.includes('nay'))
          ? undefined
          : (normalizeInsuranceStartMonth(toMonthRaw) || toMonthRaw);
        const salary = Number(String(r[5] || '0').replace(/[^\d.-]/g, '')) || 0;
        const note = String(r[6] || '').trim();
        const id = r[8] ? String(r[8]).trim() : `insh-${targetEmp.id}-${idx}`;

        const item: InsuranceSalaryHistory = {
          id,
          fromMonth,
          toMonth,
          salary,
          note
        };

        if (!insHistMap.has(targetEmp.id)) {
          insHistMap.set(targetEmp.id, []);
        }
        insHistMap.get(targetEmp.id)!.push(item);
      });

      result.insurances.forEach(ins => {
        if (insHistMap.has(ins.employeeId)) {
          const sortedHist = insHistMap.get(ins.employeeId)!.sort((a, b) => (a.fromMonth || '').localeCompare(b.fromMonth || ''));
          ins.history = sortedHist;
          if (!ins.startDate && sortedHist.length > 0 && sortedHist[0].fromMonth) {
            ins.startDate = normalizeInsuranceStartMonth(sortedHist[0].fromMonth) || sortedHist[0].fromMonth;
          }
        }
      });
    }
  }

  // 9. Đọc Đăng Ký Ăn Ca (DangKy_AnCa)
  result.mealRegistrations = [];
  {
    const rawMealRows = getTabRows('DangKy_AnCa');
    if (rawMealRows.length > 0) {
      const mealFirst = rawMealRows[0].map(c => String(c || '').trim().toLowerCase());
      const mealHasHeader = mealFirst.some(c => c.includes('mã nv') || c.includes('họ và tên') || c.includes('hình thức ăn ca'));
      const mealRows = mealHasHeader ? rawMealRows.slice(1) : rawMealRows;
      result.mealRegistrations = mealRows
        .filter(r => r && r[0])
        .map((r, idx): MealRegistration | null => {
          const empCode = String(r[0]).trim().toLowerCase();
          const empId = codeToEmpId.get(empCode) || '';
          if (!empId) return null;

          const planLabel = String(r[3] || '').toLowerCase();
          const planType: MealRegistration['planType'] = planLabel.includes('bếp')
            ? 'registered'
            : planLabel.includes('tiền')
              ? 'cash'
              : 'none';
          const mealType: MealRegistration['mealType'] = planType === 'registered'
            ? 'canteen'
            : planType === 'cash'
              ? 'cash'
              : 'none';
          const cashMethod: 'fixed' | 'by_attendance' = (planLabel.includes('chấm công') || planLabel.includes('bữa thực tế'))
            ? 'by_attendance'
            : 'fixed';

          // r[4]: ĐK Ăn Trưa, r[5]: ĐK Ăn Chiều, r[6]: ĐK Ăn Tối
          const isLunch = r[4] !== undefined && String(r[4]).trim() !== ''
            ? !String(r[4]).toLowerCase().includes('không')
            : true;
          const isAfternoon = r[5] !== undefined ? String(r[5]).toLowerCase().includes('có') : false;
          const isDinner = r[6] !== undefined ? String(r[6]).toLowerCase().includes('có') : false;

          const parsedRate = r[11] !== undefined && String(r[11]).trim() !== ''
            ? Number(String(r[11]).replace(/[^\d.-]/g, ''))
            : NaN;
          const rateVal = !isNaN(parsedRate) && parsedRate > 0
            ? parsedRate
            : (result.settings?.standardMealPerDay || 35000);

          const parsedFlat = r[12] !== undefined && String(r[12]).trim() !== ''
            ? Number(String(r[12]).replace(/[^\d.-]/g, ''))
            : NaN;
          const flatVal = planType === 'cash'
            ? (!isNaN(parsedFlat) ? parsedFlat : (result.settings?.monthlyMealFlatRate || 1200000))
            : (!isNaN(parsedFlat) ? parsedFlat : 0);

          const noteVal = String(r[13] || '').trim();
          const idVal = r[14] ? String(r[14]).trim() : `meal-imp-${idx + 1}`;
          const monthVal = String(r[2] || `${result.settings?.currentYear}-${String(result.settings?.currentMonth).padStart(2, '0')}`).trim();

          return {
            id: idVal,
            employeeId: empId,
            month: monthVal,
            planType,
            mealType,
            cashMethod,
            registerLunch: isLunch,
            registerAfternoon: isAfternoon,
            registerDinner: isDinner,
            ratePerMeal: rateVal,
            customRatePerMeal: rateVal,
            monthlyAllowance: flatVal,
            monthlyFlatAmount: flatVal,
            note: noteVal
          };
        })
        .filter((item): item is MealRegistration => item !== null);
    }
  }

  // 10. Đọc Phụ Cấp Đặc Thù (PhuCap_DacThu)
  result.specialAllowances = [];
  {
    const allowRows = getTabRows('PhuCap_DacThu', 1);
    if (allowRows.length > 0) {
      result.specialAllowances = allowRows
        .filter(r => r && r[0] && r[4])
        .map((r, idx): SpecialAllowance | null => {
          const empCode = String(r[0]).trim().toLowerCase();
          const empId = codeToEmpId.get(empCode) || '';
          if (!empId) return null;
          return {
            id: r[8] ? String(r[8]).trim() : `allow-imp-${idx + 1}`,
            employeeId: empId,
            month: String(r[2] || `${result.settings?.currentYear}-${String(result.settings?.currentMonth).padStart(2, '0')}`).trim(),
            allowanceType: (r[3] || 'other') as any,
            name: String(r[4] || '').trim(),
            amount: Number(String(r[5] || '0').replace(/[^\d.-]/g, '')) || 0,
            isTaxable: !String(r[6] || '').toUpperCase().includes('MIỄN THUẾ'),
            note: String(r[7] || '').trim()
          };
        })
        .filter((item): item is SpecialAllowance => item !== null);
    }
  }

  // 11. Đọc Bảng Chấm Công (Bang_ChamCong)
  result.timekeepings = [];
  {
    const rawTkRows = getTabRows('Bang_ChamCong');
    if (rawTkRows.length > 0) {
      const tkFirst = rawTkRows[0].map(c => String(c || '').trim().toLowerCase());
      const tkHasHeader = tkFirst.some(c => c.includes('mã nv') || c.includes('họ và tên') || c.includes('công thực tế'));
      const tkRows = tkHasHeader ? rawTkRows.slice(1) : rawTkRows;
      result.timekeepings = tkRows
        .filter(r => r && r[0])
        .map((r, idx): TimekeepingRecord | null => {
          const empCode = String(r[0]).trim().toLowerCase();
          const empId = codeToEmpId.get(empCode) || '';
          if (!empId) return null;

          const month = String(r[4] || `${result.settings?.currentYear}-${String(result.settings?.currentMonth).padStart(2, '0')}`).trim();
          const yearFromMonth = month.includes('-') ? Number(month.split('-')[0]) : undefined;

          // Thử khôi phục đầy đủ từ cột JSON chi tiết (cột AT - index 45)
          let parsedDetail: any = null;
          if (r[45] && typeof r[45] === 'string' && r[45].trim().startsWith('{')) {
            try {
              parsedDetail = JSON.parse(r[45]);
            } catch (_) {
              parsedDetail = null;
            }
          }

          const days: Record<number, any> = {};
          if (parsedDetail && parsedDetail.days && typeof parsedDetail.days === 'object') {
            Object.entries(parsedDetail.days).forEach(([k, val]) => {
              const dayNum = Number(k);
              if (dayNum >= 1 && dayNum <= 31 && val && typeof val === 'object') {
                days[dayNum] = val;
              }
            });
          } else {
            for (let d = 1; d <= 31; d++) {
              const sym = String(r[4 + d] || '').trim();
              if (sym) {
                const isFullWork = sym === 'X' || sym === 'CT' || sym === '+';
                const isHalfWork = sym === 'X/2' || sym === '1/2';
                days[d] = {
                  symbol: (sym === '+' ? 'X' : sym === '1/2' ? 'X/2' : sym) as any,
                  hours: isFullWork ? (result.settings?.standardWorkHoursPerDay || 8) : isHalfWork ? 4 : 0,
                  otNormalHours: 0,
                  otWeekendHours: 0,
                  otHolidayHours: 0,
                  hadMeal: isFullWork,
                  mealLunch: isFullWork
                };
              }
            }
          }

          const actualWorkDays = Number(r[36]) || 0;
          const paidLeaveDays = Number(r[37]) || 0;
          const holidayDays = Number(r[38]) || 0;
          const insuranceLeaveDays = Number(r[39]) || 0;
          const unpaidLeaveDays = Number(r[40]) || 0;

          return {
            id: parsedDetail?.id ? String(parsedDetail.id) : `tk-${empId}-${month}-${idx + 1}`,
            employeeId: empId,
            year: parsedDetail?.year || yearFromMonth || result.settings?.currentYear,
            month,
            days,
            actualWorkDays,
            paidLeaveDays,
            holidayDays,
            insuranceLeaveDays,
            unpaidLeaveDays,
            totalPaidDays: parsedDetail?.totalPaidDays ?? (actualWorkDays + paidLeaveDays + holidayDays),
            totalOtNormalHours: Number(r[41]) || 0,
            totalOtWeekendHours: Number(r[42]) || 0,
            totalOtHolidayHours: Number(r[43]) || 0,
            totalMeals: Number(r[44]) || 0,
            totalMealsLunch: parsedDetail?.totalMealsLunch ?? 0,
            totalMealsAfternoon: parsedDetail?.totalMealsAfternoon ?? 0,
            totalMealsDinner: parsedDetail?.totalMealsDinner ?? 0,
            totalActualWorkHours: parsedDetail?.totalActualWorkHours ?? 0
          };
        })
        .filter((item): item is TimekeepingRecord => item !== null);
    }
  }

  // 12. Đọc Bảng Thanh Toán Lương (Bang_ThanhToanLuong)
  result.payrolls = [];
  {
    const prRows = getTabRows('Bang_ThanhToanLuong', 1);
    if (prRows.length > 0) {
      result.payrolls = prRows
        .filter(r => r && r[0])
        .map((r, idx) => {
          const empCode = String(r[0]).trim().toLowerCase();
          const empId = codeToEmpId.get(empCode) || result.employees?.[idx]?.id || '';
          const insSalary = Number(String(r[15] || '0').replace(/[^\d.-]/g, '')) || 0;
          const socErRate = (result.settings?.socialInsRateEmployer || 17.5) / 100;
          const heaErRate = (result.settings?.healthInsRateEmployer || 3) / 100;
          const uneErRate = (result.settings?.unemploymentInsRateEmployer || 1) / 100;
          const unionErRate = (result.settings?.tradeUnionRateEmployer || 2) / 100;
          return {
            id: `pr-imp-${idx + 1}`,
            employeeId: empId,
            month: `${result.settings?.currentYear}-${String(result.settings?.currentMonth).padStart(2, '0')}`,
            baseSalary: Number(String(r[5] || '0').replace(/[^\d.-]/g, '')) || 0,
            standardDays: Number(r[6]) || 24,
            actualPaidDays: Number(String(r[7] || '24').replace(/[^\d.-]/g, '')) || 24,
            mainSalary: Number(String(r[8] || '0').replace(/[^\d.-]/g, '')) || 0,
            otPayTaxable: Number(String(r[9] || '0').replace(/[^\d.-]/g, '')) || 0,
            otPayTaxExempt: Number(String(r[10] || '0').replace(/[^\d.-]/g, '')) || 0,
            taxableAllowances: Number(String(r[11] || '0').replace(/[^\d.-]/g, '')) || 0,
            taxExemptAllowances: Number(String(r[12] || '0').replace(/[^\d.-]/g, '')) || 0,
            mealAllowance: Number(String(r[13] || '0').replace(/[^\d.-]/g, '')) || 0,
            grossIncome: Number(String(r[14] || '0').replace(/[^\d.-]/g, '')) || 0,
            insuranceSalary: insSalary,
            socialInsuranceEmp: Number(String(r[16] || '0').replace(/[^\d.-]/g, '')) || 0,
            healthInsuranceEmp: Number(String(r[17] || '0').replace(/[^\d.-]/g, '')) || 0,
            unempInsuranceEmp: Number(String(r[18] || '0').replace(/[^\d.-]/g, '')) || 0,
            totalInsuranceEmp: Number(String(r[19] || '0').replace(/[^\d.-]/g, '')) || 0,
            socialInsuranceEmployer: Math.round(insSalary * socErRate),
            healthInsuranceEmployer: Math.round(insSalary * heaErRate),
            unempInsuranceEmployer: Math.round(insSalary * uneErRate),
            tradeUnionEmployer: Math.round(insSalary * unionErRate),
            tradeUnionEmp: 0,
            personalDeduction: Number(String(r[20] || '0').replace(/[^\d.-]/g, '')) || 15500000,
            dependentCount: Number(r[21]) || 0,
            dependentDeduction: Number(String(r[22] || '0').replace(/[^\d.-]/g, '')) || 0,
            totalDeductionsForTax: Number(String(r[23] || '0').replace(/[^\d.-]/g, '')) || 0,
            taxableIncome: Number(String(r[24] || '0').replace(/[^\d.-]/g, '')) || 0,
            assessableIncome: Number(String(r[25] || '0').replace(/[^\d.-]/g, '')) || 0,
            personalIncomeTax: Number(String(r[26] || '0').replace(/[^\d.-]/g, '')) || 0,
            advancePayment: Number(String(r[27] || '0').replace(/[^\d.-]/g, '')) || 0,
            mealDeduction: 0,
            otherDeductions: Number(String(r[28] || '0').replace(/[^\d.-]/g, '')) || 0,
            netSalary: Number(String(r[29] || '0').replace(/[^\d.-]/g, '')) || 0,
            paymentStatus: String(r[30] || '').includes('thanh toán') ? 'paid' : String(r[30] || '').includes('duyệt') ? 'approved' : 'draft',
            totalInsuranceEmployer: Number(String(r[31] || '0').replace(/[^\d.-]/g, '')) || 0
          };
        });
    }
  }

  // 13. Đọc Tài Khoản Người Dùng (TaiKhoan_NguoiDung)
  result.users = [];
  {
    const userRows = getTabRows('TaiKhoan_NguoiDung', 1);
    if (userRows.length > 0) {
      result.users = userRows
        .filter(r => r && r[0])
        .map((r, idx): AppUser => {
          const rawRole = String(r[3] || 'employee').trim().toLowerCase();
          const role: UserRole =
            rawRole === 'admin' || rawRole === 'accountant' || rawRole === 'payroll' || rawRole === 'employee'
              ? (rawRole as UserRole)
              : rawRole.includes('trưởng') ? 'accountant'
              : rawRole.includes('lương') ? 'payroll'
              : rawRole.includes('quản trị') ? 'admin' : 'employee';
          const statusStr = String(r[4] || '').toLowerCase();
          const status: 'active' | 'locked' = statusStr.includes('khóa') || statusStr === 'locked' ? 'locked' : 'active';
          let customPermissions: Partial<RolePermissions> | undefined = undefined;
          if (r[7] && String(r[7]).trim().startsWith('{')) {
            try {
              customPermissions = JSON.parse(String(r[7]));
            } catch (_) {}
          }
          return {
            id: r[8] ? String(r[8]).trim() : `user-imp-${idx + 1}`,
            username: String(r[0]).trim(),
            name: String(r[1] || r[0]).trim(),
            email: String(r[2] || '').trim(),
            role,
            status,
            employeeId: r[5] ? String(r[5]).trim() : undefined,
            password: r[6] ? String(r[6]).trim() : undefined,
            customPermissions
          };
        });
    }
  }

  // 14. Đọc Nhật Ký Hoạt Động (NhatKy_HoatDong)
  result.activityLogs = [];
  {
    const logRows = getTabRows('NhatKy_HoatDong', 1);
    if (logRows.length > 0) {
      result.activityLogs = logRows
        .filter(r => r && (r[0] || r[10]))
        .map((r, idx): ActivityLogEntry => {
          const rawRole = String(r[4] || 'employee').trim().toLowerCase();
          const userRole: UserRole =
            rawRole === 'admin' || rawRole === 'accountant' || rawRole === 'payroll' || rawRole === 'employee'
              ? (rawRole as UserRole)
              : 'employee';
          return {
            id: r[10] ? String(r[10]).trim() : `log-imp-${idx + 1}`,
            timestamp: String(r[0] || new Date().toISOString()).trim(),
            username: String(r[2] || '').trim(),
            userDisplayName: String(r[3] || r[2] || '').trim(),
            userRole,
            googleEmail: r[5] ? String(r[5]).trim() : undefined,
            module: String(r[6] || 'Hệ thống').trim(),
            action: String(r[7] || 'Thao tác').trim(),
            summary: String(r[8] || '').trim(),
            details: r[9] ? String(r[9]).trim() : undefined
          };
        })
        .sort((a, b) => (b.timestamp || '').localeCompare(a.timestamp || ''));
    }
  }

  // 15. Đọc Bảng Chi Lương / Công Nợ Lương (Bang_ChiLuong)
  result.salaryDisbursements = [];
  {
    const disbRows = getTabRows('Bang_ChiLuong', 1);
    if (disbRows.length > 0) {
      const cccdToEmpIdMap = new Map<string, string>();
      (result.employees || []).forEach(e => {
        const cccd = (e.idCardNumber || '').trim();
        if (cccd && !cccdToEmpIdMap.has(cccd)) {
          cccdToEmpIdMap.set(cccd, e.id);
        }
      });
      result.salaryDisbursements = disbRows
        .filter(r => r && (r[0] || r[1] || r[3] || r[4]))
        .map((r, idx): SalaryDisbursement => {
          const rawId = String(r[0] || '').trim();
          const paymentDate = String(r[1] || '').trim();
          const payrollMonth = String(r[2] || '').trim();
          const empCode = String(r[3] || '').trim();
          const idCardNumber = String(r[4] || '').trim();
          const fullName = String(r[5] || '').trim();
          const deptRaw = String(r[6] || '').trim().toLowerCase();
          const paidAmount = Math.max(0, Number(String(r[7] || '0').replace(/[^\d.-]/g, '')) || 0);
          const methodStr = String(r[8] || '').trim().toLowerCase();
          const paymentMethod = methodStr.includes('mặt') || methodStr === 'cash' ? 'cash' : 'transfer';
          const referenceCode = String(r[9] || '').trim();
          const note = String(r[10] || '').trim();
          const rawEmpId = String(r[11] || '').trim();
          const createdBy = String(r[12] || '').trim();
          const createdAt = String(r[13] || '').trim();

          const resolvedEmpId =
            (rawEmpId && empIdSet.has(rawEmpId) ? rawEmpId : '') ||
            (idCardNumber && cccdToEmpIdMap.get(idCardNumber)) ||
            (empCode && codeToEmpId.get(empCode.toLowerCase())) ||
            rawEmpId ||
            '';

          const resolvedDepId =
            depNameToId.get(deptRaw) ||
            depCodeToId.get(deptRaw) ||
            (result.employees?.find(e => e.id === resolvedEmpId)?.departmentId || '');

          return {
            id: rawId || `disb-imp-${idx + 1}`,
            paymentDate,
            payrollMonth,
            employeeId: resolvedEmpId,
            employeeCode: empCode,
            idCardNumber,
            fullName,
            departmentId: resolvedDepId,
            paidAmount,
            paymentMethod,
            referenceCode: referenceCode || undefined,
            note: note || undefined,
            createdBy: createdBy || undefined,
            createdAt: createdAt || undefined
          };
        });
    }
  }

  // Đọc thời điểm cập nhật gần nhất từ Drive metadata & đánh dấu đã nạp xong hoàn toàn
  try {
    const meta = await fetchDriveFileMeta(cleanId);
    result.remoteModifiedTime = meta?.modifiedTime || new Date().toISOString();
  } catch (_) {
    result.remoteModifiedTime = new Date().toISOString();
  }

  markSpreadsheetHydrated(cleanId, true, {
    employeeCount: result.employees?.length || 0,
    dependentCount: result.dependents?.length || 0,
    timekeepingCount: result.timekeepings?.length || 0,
    hasCompanyName: Boolean(result.settings?.companyName?.trim())
  });
  return result;
};

/**
 * Đọc dữ liệu từ Google Sheets về ứng dụng (tương thích ngược)
 */
export const importDataFromGoogleSheets = async (
  spreadsheetId: string
): Promise<Partial<FullPayrollData> & { remoteModifiedTime?: string | null }> => {
  return importFullDataFromGoogleSheets(spreadsheetId);
};

export interface TwoWayMergeSummary {
  mergedData: FullPayrollData;
  addedFromRemote: {
    employees: number;
    dependents: number;
    allowances: number;
    timekeepings: number;
    meals: number;
    users: number;
  };
  remoteModifiedTime: string | null;
}

/**
 * Gộp dữ liệu 2 chiều giữa bản cục bộ hiện tại và bản mới nhất từ Google Sheets:
 * - Bảo toàn thay đổi mới nhất của người dùng trên máy hiện tại (local overrides)
 * - Tự động bổ sung các bản ghi mới được tạo trên Google Sheets từ thiết bị khác
 */
export const mergeTwoWayPayrollData = (
  localData: FullPayrollData,
  remoteData: Partial<FullPayrollData> & { remoteModifiedTime?: string | null },
  deletedIds?: Set<string>
): TwoWayMergeSummary => {
  const isDeleted = (id?: string) => Boolean(id && deletedIds && deletedIds.has(id));

  const mergeByKey = <T>(
    localList: T[],
    remoteList: T[] | undefined,
    getKey: (item: T) => string,
    getId?: (item: T) => string
  ): { merged: T[]; addedCount: number } => {
    const localMap = new Map<string, T>();
    localList.forEach(item => {
      localMap.set(getKey(item), item);
    });
    let addedCount = 0;
    const merged = [...localList];
    (remoteList || []).forEach(rem => {
      const remId = getId ? getId(rem) : getKey(rem);
      if (isDeleted(remId)) return;
      const key = getKey(rem);
      if (!localMap.has(key)) {
        merged.push(rem);
        localMap.set(key, rem);
        addedCount += 1;
      }
    });
    return { merged, addedCount };
  };

  // Merge settings catalogs (local base + remote newly-added departments/positions/holidays/catalog)
  const mergedSettings: SystemSettings = { ...localData.settings };
  if (remoteData.settings) {
    mergedSettings.departments = normalizeDepartmentLevels(mergeByKey(
      localData.settings.departments || [],
      remoteData.settings.departments,
      d => d.id || d.code.toLowerCase(),
      d => d.id
    ).merged);
    mergedSettings.positions = mergeByKey(
      localData.settings.positions || [],
      remoteData.settings.positions,
      p => p.id || p.code.toLowerCase(),
      p => p.id
    ).merged;
    mergedSettings.holidays = mergeByKey(
      localData.settings.holidays || [],
      remoteData.settings.holidays,
      h => `${h.date}_${h.name.toLowerCase()}`,
      h => h.id
    ).merged;
    mergedSettings.allowanceCatalog = mergeByKey(
      localData.settings.allowanceCatalog || [],
      remoteData.settings.allowanceCatalog,
      c => c.id || c.code.toLowerCase(),
      c => c.id
    ).merged;
    mergedSettings.monthlyStandardConfigs = {
      ...(remoteData.settings.monthlyStandardConfigs || {}),
      ...(localData.settings.monthlyStandardConfigs || {})
    };
    mergedSettings.monthlyPolicyConfigs = {
      ...(remoteData.settings.monthlyPolicyConfigs || {}),
      ...(localData.settings.monthlyPolicyConfigs || {})
    };
    mergedSettings.monthlyEmployeeTaxMethods = {
      ...(remoteData.settings.monthlyEmployeeTaxMethods || {}),
      ...(localData.settings.monthlyEmployeeTaxMethods || {})
    };
    mergedSettings.monthlyOtherTaxDeductions = {
      ...(remoteData.settings.monthlyOtherTaxDeductions || {}),
      ...(localData.settings.monthlyOtherTaxDeductions || {})
    };
    mergedSettings.monthlyPayrollStatuses = {
      ...(remoteData.settings.monthlyPayrollStatuses || {}),
      ...(localData.settings.monthlyPayrollStatuses || {})
    };
    mergedSettings.insuranceRatePeriods = mergeByKey(
      localData.settings.insuranceRatePeriods || [],
      remoteData.settings.insuranceRatePeriods,
      p => p.id,
      p => p.id
    ).merged;
    mergedSettings.otRatePeriods = mergeByKey(
      localData.settings.otRatePeriods || [],
      remoteData.settings.otRatePeriods,
      p => p.id,
      p => p.id
    ).merged;
    mergedSettings.familyDeductionPeriods = mergeByKey(
      localData.settings.familyDeductionPeriods || [],
      remoteData.settings.familyDeductionPeriods,
      p => p.id,
      p => p.id
    ).merged;
    mergedSettings.taxBracketPeriods = mergeByKey(
      localData.settings.taxBracketPeriods || [],
      remoteData.settings.taxBracketPeriods,
      p => p.id,
      p => p.id
    ).merged;
    mergedSettings.taxWithholdingPeriods = mergeByKey(
      localData.settings.taxWithholdingPeriods || [],
      remoteData.settings.taxWithholdingPeriods,
      p => p.id,
      p => p.id
    ).merged;
    mergedSettings.taxExemptionPeriods = mergeByKey(
      localData.settings.taxExemptionPeriods || [],
      remoteData.settings.taxExemptionPeriods,
      p => p.id,
      p => p.id
    ).merged;
  }

  const empMerge = mergeByKey(
    localData.employees,
    remoteData.employees,
    e => e.id || e.employeeCode.toLowerCase(),
    e => e.id
  );
  const depMerge = mergeByKey(
    localData.dependents,
    remoteData.dependents,
    d => d.id,
    d => d.id
  );
  const insMerge = mergeByKey(
    localData.insurances,
    remoteData.insurances,
    i => i.employeeId || i.id,
    i => i.id
  );
  const mealMerge = mergeByKey(
    localData.mealRegistrations,
    remoteData.mealRegistrations,
    m => `${m.employeeId}_${m.month || ''}`,
    m => m.id
  );
  const allowMerge = mergeByKey(
    localData.specialAllowances,
    remoteData.specialAllowances,
    a => a.id,
    a => a.id
  );
  const tkMerge = mergeByKey(
    localData.timekeepings,
    remoteData.timekeepings,
    t => `${t.employeeId}_${String(t.month || '')}`,
    t => t.id
  );
  const userMerge = mergeByKey(
    localData.users || [],
    remoteData.users,
    u => u.username.toLowerCase(),
    u => u.id
  );
  const logMerge = mergeByKey(
    localData.activityLogs || [],
    remoteData.activityLogs,
    l => l.id,
    l => l.id
  );
  const disbMerge = mergeByKey(
    localData.salaryDisbursements || [],
    remoteData.salaryDisbursements,
    d => d.id,
    d => d.id
  );

  return {
    mergedData: {
      settings: mergedSettings,
      employees: empMerge.merged,
      dependents: depMerge.merged,
      insurances: insMerge.merged,
      mealRegistrations: mealMerge.merged,
      specialAllowances: allowMerge.merged,
      timekeepings: tkMerge.merged,
      payrolls: localData.payrolls,
      salaryDisbursements: disbMerge.merged,
      users: userMerge.merged,
      activityLogs: logMerge.merged.sort((a, b) => (b.timestamp || '').localeCompare(a.timestamp || ''))
    },
    addedFromRemote: {
      employees: empMerge.addedCount,
      dependents: depMerge.addedCount,
      allowances: allowMerge.addedCount,
      timekeepings: tkMerge.addedCount,
      meals: mealMerge.addedCount,
      users: userMerge.addedCount
    },
    remoteModifiedTime: remoteData.remoteModifiedTime || null
  };
};

/**
 * Bổ sung thông tin Tên đơn vị & MST cho danh sách file bảng tính trong thư mục HR-Salary
 */
export const enrichDriveSpreadsheets = async (
  files: DriveSpreadsheetItem[]
): Promise<DriveSpreadsheetItem[]> => {
  if (!files || files.length === 0) return [];
  const enriched = [...files];
  const limit = Math.min(files.length, 15);
  const batchSize = 3;
  for (let i = 0; i < limit; i += batchSize) {
    const slice = files.slice(i, i + batchSize);
    const results = await Promise.all(
      slice.map(async file => {
        try {
          const legal = await fetchSpreadsheetLegalInfo(file.id);
          return {
            ...file,
            companyName: legal?.companyName || undefined,
            taxCode: legal?.taxCode || undefined
          };
        } catch (_) {
          return file;
        }
      })
    );
    results.forEach((res, idx) => {
      enriched[i + idx] = res;
    });
  }
  return enriched;
};

export interface SpreadsheetLegalInfo {
  id: string;
  title: string;
  companyName: string;
  taxCode: string;
}

export interface LegalInfoMismatch {
  isMismatch: boolean;
  systemName: string;
  systemTaxCode: string;
  sheetName: string;
  sheetTaxCode: string;
  nameMismatch: boolean;
  taxMismatch: boolean;
}

/**
 * Kiểm tra sự sai lệch giữa thông tin pháp nhân cài đặt hệ thống và trên Google Sheets
 */
export const checkLegalInfoMismatch = (
  systemSettings: { companyName?: string; taxCode?: string },
  sheetInfo: { companyName?: string; taxCode?: string } | null | undefined
): LegalInfoMismatch => {
  if (!sheetInfo) {
    return {
      isMismatch: false,
      systemName: systemSettings.companyName || '',
      systemTaxCode: systemSettings.taxCode || '',
      sheetName: '',
      sheetTaxCode: '',
      nameMismatch: false,
      taxMismatch: false
    };
  }

  const clean = (s: string | undefined | null) => 
    (s || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toLowerCase()
      .replace(/[^a-z0-9]/g, '');

  const sysNameClean = clean(systemSettings.companyName);
  const sheetNameClean = clean(sheetInfo.companyName);
  const sysTaxClean = clean(systemSettings.taxCode);
  const sheetTaxClean = clean(sheetInfo.taxCode);

  const hasSheetName = !!sheetNameClean;
  const hasSheetTax = !!sheetTaxClean;

  const nameMismatch = hasSheetName && sysNameClean !== '' && sysNameClean !== sheetNameClean;
  const taxMismatch = hasSheetTax && sysTaxClean !== '' && sysTaxClean !== sheetTaxClean;

  return {
    isMismatch: nameMismatch || taxMismatch,
    systemName: systemSettings.companyName || '',
    systemTaxCode: systemSettings.taxCode || '',
    sheetName: sheetInfo.companyName || '',
    sheetTaxCode: sheetInfo.taxCode || '',
    nameMismatch,
    taxMismatch
  };
};

/**
 * Đọc nhanh thông tin pháp nhân (Tên đơn vị, MST) từ file Google Sheets đang kết nối
 */
export const fetchSpreadsheetLegalInfo = async (
  spreadsheetId: string
): Promise<SpreadsheetLegalInfo | null> => {
  const token = await getAccessToken();
  if (!token) return null;

  const cleanId = extractSpreadsheetId(spreadsheetId);
  if (!cleanId) return null;

  try {
    const metaRes = await fetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${cleanId}?fields=spreadsheetId,properties.title,sheets.properties.title`,
      { headers: { Authorization: `Bearer ${token}` } }
    );
    if (!metaRes.ok) return null;
    const metaData = await metaRes.json();
    const title = metaData.properties?.title || 'Bảng tính Google Sheets';
    
    const sheetTitles: string[] = (metaData.sheets || []).map((s: any) => s.properties?.title || '');
    let targetTab: string | undefined = sheetTitles.find((t: string) => t === 'HeThong_CaiDat' || t === 'CaiDat_HeThong');
    if (!targetTab) {
      targetTab = sheetTitles.find((t: string) => t.toLowerCase().includes('caidat') || t.toLowerCase().includes('hethong'));
    }

    if (!targetTab) {
      return { id: cleanId, title, companyName: '', taxCode: '' };
    }

    const valRes = await fetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${cleanId}/values/${encodeURIComponent(targetTab)}!A1:D30`,
      { headers: { Authorization: `Bearer ${token}` } }
    );
    if (!valRes.ok) {
      return { id: cleanId, title, companyName: '', taxCode: '' };
    }
    const valData = await valRes.json();
    const rows: string[][] = valData.values || [];

    let companyName = '';
    let taxCode = '';

    for (const row of rows) {
      if (!row || row.length < 2) continue;
      const col0 = String(row[0] || '').trim().toLowerCase();
      const col1 = String(row[1] || '').trim().toLowerCase();
      const val = row[2] !== undefined ? String(row[2]).trim() : String(row[1] || '').trim();

      const isNameKey = col1.includes('tên đơn vị') || col1.includes('tên công ty') || col1.includes('doanh nghiệp') || col0.includes('tên đơn vị') || col0.includes('tên công ty');
      const isTaxKey = col1.includes('mã số thuế') || col1.includes('mst') || col1.includes('tax code') || col0.includes('mã số thuế') || col0.includes('mst');

      if (isNameKey && val && !companyName) {
        companyName = val;
      }
      if (isTaxKey && val && !taxCode) {
        taxCode = val;
      }
    }

    return { id: cleanId, title, companyName, taxCode };
  } catch (e) {
    console.warn('Lỗi đọc thông tin pháp nhân từ Google Sheet:', e);
    return null;
  }
};

