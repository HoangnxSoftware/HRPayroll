import React, { useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  History,
  Search,
  Filter,
  Download,
  UserCheck,
  Clock,
  Activity,
  Shield,
  Calendar,
  Mail,
  RotateCcw
} from 'lucide-react';
import { ActivityLogEntry } from '../types';

interface ActivityLogViewProps {
  logs: ActivityLogEntry[];
  spreadsheetName?: string | null;
}

const getRoleBadgeStyle = (role: string) => {
  switch (role) {
    case 'admin':
      return 'bg-emerald-50 text-emerald-800 border-emerald-200';
    case 'accountant':
      return 'bg-blue-50 text-blue-800 border-blue-200';
    case 'payroll':
      return 'bg-purple-50 text-purple-800 border-purple-200';
    case 'employee':
      return 'bg-teal-50 text-teal-800 border-teal-200';
    default:
      return 'bg-slate-100 text-slate-700 border-slate-200';
  }
};

const getRoleLabel = (role: string) => {
  switch (role) {
    case 'admin':
      return 'Admin';
    case 'accountant':
      return 'Kế toán trưởng';
    case 'payroll':
      return 'Kế toán lương';
    case 'employee':
      return 'Nhân viên';
    default:
      return role || 'Hệ thống';
  }
};

const getActionBadgeStyle = (action: string) => {
  const normalized = (action || '').toLowerCase();
  if (normalized.includes('xóa')) {
    return 'bg-rose-50 text-rose-700 border-rose-200';
  }
  if (normalized.includes('thêm') || normalized.includes('khởi tạo') || normalized.includes('nhập')) {
    return 'bg-emerald-50 text-emerald-700 border-emerald-200';
  }
  if (normalized.includes('đồng bộ') || normalized.includes('nạp')) {
    return 'bg-sky-50 text-sky-700 border-sky-200';
  }
  if (normalized.includes('đăng nhập') || normalized.includes('đăng xuất') || normalized.includes('chuyển')) {
    return 'bg-violet-50 text-violet-700 border-violet-200';
  }
  if (normalized.includes('khóa') || normalized.includes('mật khẩu')) {
    return 'bg-amber-50 text-amber-800 border-amber-200';
  }
  return 'bg-indigo-50 text-indigo-700 border-indigo-200';
};

const formatDateTimeVN = (isoStr: string) => {
  try {
    const d = new Date(isoStr);
    if (Number.isNaN(d.getTime())) return isoStr;
    const dd = String(d.getDate()).padStart(2, '0');
    const mm = String(d.getMonth() + 1).padStart(2, '0');
    const yyyy = d.getFullYear();
    const hh = String(d.getHours()).padStart(2, '0');
    const min = String(d.getMinutes()).padStart(2, '0');
    const ss = String(d.getSeconds()).padStart(2, '0');
    return `${dd}/${mm}/${yyyy} ${hh}:${min}:${ss}`;
  } catch {
    return isoStr;
  }
};

export const ActivityLogView: React.FC<ActivityLogViewProps> = ({ logs, spreadsheetName }) => {
  const [searchTerm, setSearchTerm] = useState('');
  const [selectedAccount, setSelectedAccount] = useState<string>('all');
  const [selectedModule, setSelectedModule] = useState<string>('all');
  const [selectedAction, setSelectedAction] = useState<string>('all');
  const [fromDate, setFromDate] = useState<string>('');
  const [toDate, setToDate] = useState<string>('');
  const [visibleLimit, setVisibleLimit] = useState<number>(100);

  const sortedLogs = useMemo(() => {
    return [...(logs || [])].sort((a, b) => {
      const ta = new Date(a.timestamp).getTime() || 0;
      const tb = new Date(b.timestamp).getTime() || 0;
      return tb - ta;
    });
  }, [logs]);

  const uniqueAccounts = useMemo(() => {
    const map = new Map<string, string>();
    sortedLogs.forEach(item => {
      const uname = (item.username || '').trim();
      if (uname && !map.has(uname)) {
        map.set(uname, item.userDisplayName || uname);
      }
    });
    return Array.from(map.entries()).map(([username, displayName]) => ({ username, displayName }));
  }, [sortedLogs]);

  const uniqueModules = useMemo(() => {
    return Array.from(new Set(sortedLogs.map(l => l.module).filter(Boolean)));
  }, [sortedLogs]);

  const uniqueActions = useMemo(() => {
    return Array.from(new Set(sortedLogs.map(l => l.action).filter(Boolean)));
  }, [sortedLogs]);

  const filteredLogs = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    return sortedLogs.filter(entry => {
      if (selectedAccount !== 'all' && entry.username !== selectedAccount) return false;
      if (selectedModule !== 'all' && entry.module !== selectedModule) return false;
      if (selectedAction !== 'all' && entry.action !== selectedAction) return false;

      if (fromDate || toDate) {
        const entryDate = (entry.timestamp || '').slice(0, 10);
        if (fromDate && entryDate < fromDate) return false;
        if (toDate && entryDate > toDate) return false;
      }

      if (q) {
        const haystack = [
          entry.username,
          entry.userDisplayName,
          entry.googleEmail,
          entry.module,
          entry.action,
          entry.summary,
          entry.details
        ]
          .filter(Boolean)
          .join(' ')
          .toLowerCase();
        if (!haystack.includes(q)) return false;
      }

      return true;
    });
  }, [sortedLogs, searchTerm, selectedAccount, selectedModule, selectedAction, fromDate, toDate]);

  const todayCount = useMemo(() => {
    const todayPrefix = new Date().toISOString().slice(0, 10);
    return sortedLogs.filter(l => (l.timestamp || '').startsWith(todayPrefix)).length;
  }, [sortedLogs]);

  const displayedLogs = useMemo(
    () => filteredLogs.slice(0, visibleLimit),
    [filteredLogs, visibleLimit]
  );

  const handleResetFilters = () => {
    setSearchTerm('');
    setSelectedAccount('all');
    setSelectedModule('all');
    setSelectedAction('all');
    setFromDate('');
    setToDate('');
    setVisibleLimit(100);
  };

  const handleExportExcel = () => {
    const rows = filteredLogs.map((entry, idx) => ({
      STT: idx + 1,
      'Thời Gian': formatDateTimeVN(entry.timestamp),
      'Tài Khoản Phần Mềm': entry.username,
      'Họ Tên Người Thực Hiện': entry.userDisplayName,
      'Vai Trò': getRoleLabel(entry.userRole),
      'Email Google': entry.googleEmail || '',
      'Phân Hệ': entry.module,
      'Hành Động': entry.action,
      'Nội Dung Thực Hiện': entry.summary,
      'Chi Tiết Bổ Sung': entry.details || ''
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'NhatKyHoatDong');
    const dateTag = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `NhatKy_HoatDong_${dateTag}.xlsx`);
  };

  return (
    <div className="space-y-5">
      {/* Header */}
      <div className="bg-white p-5 rounded-2xl border border-slate-200 shadow-xs flex flex-col lg:flex-row lg:items-center justify-between gap-4">
        <div>
          <h2 className="text-xl font-black text-slate-900 tracking-tight flex items-center gap-2.5">
            <History className="w-6 h-6 text-indigo-600" />
            <span>Nhật Ký Hoạt Động Hệ Thống</span>
          </h2>
          <p className="text-xs text-slate-500 mt-1">
            Theo dõi toàn bộ quá trình đăng nhập, thay đổi dữ liệu và thao tác nghiệp vụ của tất cả tài khoản
            {spreadsheetName ? ` • Đồng bộ trực tiếp với "${spreadsheetName}"` : ''}
          </p>
        </div>

        <button
          type="button"
          onClick={handleExportExcel}
          disabled={filteredLogs.length === 0}
          className="inline-flex items-center gap-2 px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-xs rounded-xl shadow-xs transition-colors cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed self-start lg:self-auto"
        >
          <Download className="w-4 h-4" />
          <span>Xuất Excel Nhật Ký ({filteredLogs.length})</span>
        </button>
      </div>

      {/* KPI Cards */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4 text-xs">
        <div className="bg-white p-4 rounded-2xl border border-slate-200 shadow-xs">
          <div className="flex items-center justify-between text-slate-500 font-semibold uppercase text-[10px]">
            <span>Tổng Sự Kiện Ghi Nhận</span>
            <Activity className="w-4 h-4 text-indigo-600" />
          </div>
          <div className="text-2xl font-black font-mono text-slate-900 mt-1.5">
            {sortedLogs.length.toLocaleString('vi-VN')}
          </div>
          <div className="text-[11px] text-slate-500 mt-0.5">Lưu & đồng bộ trên Google Sheets</div>
        </div>

        <div className="bg-white p-4 rounded-2xl border border-slate-200 shadow-xs">
          <div className="flex items-center justify-between text-slate-500 font-semibold uppercase text-[10px]">
            <span>Hoạt Động Hôm Nay</span>
            <Clock className="w-4 h-4 text-emerald-600" />
          </div>
          <div className="text-2xl font-black font-mono text-emerald-700 mt-1.5">
            {todayCount.toLocaleString('vi-VN')}
          </div>
          <div className="text-[11px] text-slate-500 mt-0.5">Số lượt thao tác trong ngày</div>
        </div>

        <div className="bg-white p-4 rounded-2xl border border-slate-200 shadow-xs">
          <div className="flex items-center justify-between text-slate-500 font-semibold uppercase text-[10px]">
            <span>Tài Khoản Phát Sinh</span>
            <UserCheck className="w-4 h-4 text-blue-600" />
          </div>
          <div className="text-2xl font-black font-mono text-blue-700 mt-1.5">
            {uniqueAccounts.length}
          </div>
          <div className="text-[11px] text-slate-500 mt-0.5">Tài khoản có lịch sử thực hiện</div>
        </div>

        <div className="bg-white p-4 rounded-2xl border border-slate-200 shadow-xs">
          <div className="flex items-center justify-between text-slate-500 font-semibold uppercase text-[10px]">
            <span>Kết Quả Đang Lọc</span>
            <Filter className="w-4 h-4 text-amber-600" />
          </div>
          <div className="text-2xl font-black font-mono text-amber-700 mt-1.5">
            {filteredLogs.length.toLocaleString('vi-VN')}
          </div>
          <div className="text-[11px] text-slate-500 mt-0.5">
            {filteredLogs.length < sortedLogs.length ? 'Đang áp dụng bộ lọc' : 'Hiển thị toàn bộ nhật ký'}
          </div>
        </div>
      </div>

      {/* Filters Bar */}
      <div className="bg-white p-4 rounded-2xl border border-slate-200 shadow-xs space-y-3 text-xs">
        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-5 gap-3">
          <div className="relative lg:col-span-2">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
            <input
              type="text"
              placeholder="Tìm theo tài khoản, email Google, nội dung thao tác..."
              value={searchTerm}
              onChange={e => setSearchTerm(e.target.value)}
              className="w-full pl-9 pr-3 py-2 border border-slate-300 rounded-xl focus:ring-2 focus:ring-indigo-500 outline-none"
            />
          </div>

          <select
            value={selectedAccount}
            onChange={e => setSelectedAccount(e.target.value)}
            className="px-3 py-2 border border-slate-300 rounded-xl bg-white font-medium text-slate-700 focus:ring-2 focus:ring-indigo-500 outline-none cursor-pointer"
          >
            <option value="all">Tất cả tài khoản</option>
            {uniqueAccounts.map(acc => (
              <option key={acc.username} value={acc.username}>
                @{acc.username} ({acc.displayName})
              </option>
            ))}
          </select>

          <select
            value={selectedModule}
            onChange={e => setSelectedModule(e.target.value)}
            className="px-3 py-2 border border-slate-300 rounded-xl bg-white font-medium text-slate-700 focus:ring-2 focus:ring-indigo-500 outline-none cursor-pointer"
          >
            <option value="all">Tất cả phân hệ</option>
            {uniqueModules.map(mod => (
              <option key={mod} value={mod}>
                {mod}
              </option>
            ))}
          </select>

          <select
            value={selectedAction}
            onChange={e => setSelectedAction(e.target.value)}
            className="px-3 py-2 border border-slate-300 rounded-xl bg-white font-medium text-slate-700 focus:ring-2 focus:ring-indigo-500 outline-none cursor-pointer"
          >
            <option value="all">Tất cả hành động</option>
            {uniqueActions.map(act => (
              <option key={act} value={act}>
                {act}
              </option>
            ))}
          </select>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-3 pt-1">
          <div className="flex flex-wrap items-center gap-2">
            <span className="text-slate-500 font-semibold flex items-center gap-1">
              <Calendar className="w-3.5 h-3.5" /> Khoảng ngày:
            </span>
            <input
              type="date"
              value={fromDate}
              onChange={e => setFromDate(e.target.value)}
              className="px-2.5 py-1.5 border border-slate-300 rounded-lg text-xs text-slate-700 outline-none focus:ring-2 focus:ring-indigo-500"
            />
            <span className="text-slate-400">→</span>
            <input
              type="date"
              value={toDate}
              onChange={e => setToDate(e.target.value)}
              className="px-2.5 py-1.5 border border-slate-300 rounded-lg text-xs text-slate-700 outline-none focus:ring-2 focus:ring-indigo-500"
            />
          </div>

          {(searchTerm || selectedAccount !== 'all' || selectedModule !== 'all' || selectedAction !== 'all' || fromDate || toDate) && (
            <button
              type="button"
              onClick={handleResetFilters}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-slate-600 hover:text-slate-900 bg-slate-100 hover:bg-slate-200 rounded-lg font-semibold cursor-pointer transition-colors"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              <span>Xóa bộ lọc</span>
            </button>
          )}
        </div>
      </div>

      {/* Table */}
      <div className="bg-white border border-slate-200 rounded-2xl shadow-xs overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full text-left text-xs">
            <thead className="bg-slate-100 text-slate-700 font-bold uppercase border-b border-slate-200">
              <tr>
                <th className="px-4 py-3 w-12 text-center">STT</th>
                <th className="px-4 py-3 min-w-[145px]">Thời Gian</th>
                <th className="px-4 py-3 min-w-[190px]">Tài Khoản Thực Hiện</th>
                <th className="px-4 py-3 min-w-[150px]">Phân Hệ</th>
                <th className="px-4 py-3 min-w-[125px]">Hành Động</th>
                <th className="px-4 py-3 min-w-[280px]">Nội Dung & Chi Tiết</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {displayedLogs.length === 0 ? (
                <tr>
                  <td colSpan={6} className="px-4 py-12 text-center text-slate-400">
                    <History className="w-8 h-8 mx-auto mb-2 opacity-40" />
                    <div className="font-semibold text-slate-500">Chưa có nhật ký hoạt động phù hợp</div>
                    <div className="text-[11px] mt-0.5">
                      Mọi thao tác thêm, sửa, xóa, cấu hình và đăng nhập của các tài khoản sẽ tự động được ghi lại tại đây.
                    </div>
                  </td>
                </tr>
              ) : (
                displayedLogs.map((entry, idx) => (
                  <tr key={entry.id} className="hover:bg-slate-50/70 transition-colors align-top">
                    <td className="px-4 py-3 text-center text-slate-400 font-mono">{idx + 1}</td>
                    <td className="px-4 py-3 font-mono text-slate-700 whitespace-nowrap">
                      {formatDateTimeVN(entry.timestamp)}
                    </td>
                    <td className="px-4 py-3">
                      <div className="flex items-center gap-1.5 flex-wrap">
                        <span className="font-bold text-slate-900">{entry.userDisplayName || entry.username}</span>
                        <span className="font-mono text-[11px] text-slate-500">@{entry.username}</span>
                      </div>
                      <div className="flex items-center gap-1.5 mt-1 flex-wrap">
                        <span className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10px] font-bold border ${getRoleBadgeStyle(entry.userRole)}`}>
                          <Shield className="w-2.5 h-2.5" />
                          {getRoleLabel(entry.userRole)}
                        </span>
                        {entry.googleEmail && (
                          <span className="inline-flex items-center gap-1 text-[10px] text-slate-500 font-mono">
                            <Mail className="w-2.5 h-2.5" />
                            {entry.googleEmail}
                          </span>
                        )}
                      </div>
                    </td>
                    <td className="px-4 py-3">
                      <span className="inline-block px-2.5 py-1 rounded-lg bg-slate-100 text-slate-700 font-semibold text-[11px]">
                        {entry.module}
                      </span>
                    </td>
                    <td className="px-4 py-3">
                      <span className={`inline-block px-2.5 py-1 rounded-full border font-bold text-[11px] ${getActionBadgeStyle(entry.action)}`}>
                        {entry.action}
                      </span>
                    </td>
                    <td className="px-4 py-3">
                      <div className="font-semibold text-slate-900">{entry.summary}</div>
                      {entry.details && (
                        <div className="text-[11px] text-slate-500 mt-0.5 break-words">{entry.details}</div>
                      )}
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>

        {filteredLogs.length > displayedLogs.length && (
          <div className="p-3 bg-slate-50 border-t border-slate-200 flex items-center justify-center">
            <button
              type="button"
              onClick={() => setVisibleLimit(prev => prev + 100)}
              className="px-4 py-2 bg-white hover:bg-slate-100 text-slate-700 border border-slate-300 rounded-xl text-xs font-bold cursor-pointer transition-colors"
            >
              Xem thêm ({filteredLogs.length - displayedLogs.length} bản ghi nữa)
            </button>
          </div>
        )}
      </div>
    </div>
  );
};
