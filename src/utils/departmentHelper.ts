import { Department } from '../types';

export interface HierarchicalDepartmentItem {
  department: Department;
  level: number; // 1 = Cấp 1, 2 = Cấp 2, 3 = Cấp 3...
  parentId: string | null;
  parentName: string | null;
  pathNames: string[];
  fullPathLabel: string; // VD: "Khối sản xuất > Bộ phận máy > Tổ 1"
  indentedLabel: string; // VD: "   ↳ Bộ phận máy"
  childrenCount: number;
  descendantIds: string[]; // Bao gồm cả ID của chính nó và tất cả cấp con/cháu
}

/**
 * Xây dựng cây phân cấp phòng ban theo thứ tự DFS (Cấp 1 -> Cấp 2 -> Cấp 3...).
 * Tự động chống vòng lặp cha-con và bảo toàn các nút bị trỏ sai parentId thành Cấp 1.
 */
export function buildDepartmentHierarchy(departments: Department[] = []): HierarchicalDepartmentItem[] {
  if (!Array.isArray(departments) || departments.length === 0) return [];

  const depById = new Map<string, Department>();
  departments.forEach(d => {
    if (d && d.id) depById.set(d.id, d);
  });

  // Gom con theo parentId hợp lệ (chỉ hợp lệ khi parentId tồn tại và không tự trỏ chính mình)
  const childrenMap = new Map<string, Department[]>();
  const roots: Department[] = [];

  departments.forEach(dep => {
    const pid = dep.parentId ? String(dep.parentId).trim() : '';
    if (pid && pid !== dep.id && depById.has(pid)) {
      const list = childrenMap.get(pid) || [];
      list.push(dep);
      childrenMap.set(pid, list);
    } else {
      roots.push(dep);
    }
  });

  const sortSiblings = (list: Department[]) =>
    [...list].sort((a, b) => {
      const sa = typeof a.sortOrder === 'number' ? a.sortOrder : Number.MAX_SAFE_INTEGER;
      const sb = typeof b.sortOrder === 'number' ? b.sortOrder : Number.MAX_SAFE_INTEGER;
      if (sa !== sb) return sa - sb;
      return 0;
    });

  const result: HierarchicalDepartmentItem[] = [];
  const visited = new Set<string>();

  const collectDescendants = (id: string, seen = new Set<string>()): string[] => {
    if (seen.has(id)) return [];
    seen.add(id);
    const kids = childrenMap.get(id) || [];
    const acc = [id];
    kids.forEach(k => {
      acc.push(...collectDescendants(k.id, seen));
    });
    return acc;
  };

  const visit = (dep: Department, level: number, parentPath: string[], parentName: string | null) => {
    if (visited.has(dep.id)) return;
    visited.add(dep.id);

    const pathNames = [...parentPath, dep.name];
    const fullPathLabel = pathNames.join(' › ');
    const prefix = level <= 1 ? '' : `${'\u00A0\u00A0\u00A0'.repeat(level - 1)}↳ `;
    const indentedLabel = `${prefix}${dep.name}`;
    const kids = sortSiblings(childrenMap.get(dep.id) || []);
    const descendantIds = collectDescendants(dep.id);

    result.push({
      department: {
        ...dep,
        parentId: level === 1 ? undefined : (dep.parentId || undefined),
        level
      },
      level,
      parentId: level === 1 ? null : (dep.parentId || null),
      parentName,
      pathNames,
      fullPathLabel,
      indentedLabel,
      childrenCount: kids.length,
      descendantIds
    });

    kids.forEach(child => visit(child, level + 1, pathNames, dep.name));
  };

  sortSiblings(roots).forEach(root => visit(root, 1, [], null));

  // Phòng trường hợp có vòng lặp khép kín hoàn toàn không có root nào
  departments.forEach(dep => {
    if (!visited.has(dep.id)) {
      visit({ ...dep, parentId: undefined }, 1, [], null);
    }
  });

  return result;
}

/**
 * Chuẩn hóa lại thuộc tính level cho toàn bộ danh sách phòng ban dựa trên parentId.
 */
export function normalizeDepartmentLevels(departments: Department[] = []): Department[] {
  const tree = buildDepartmentHierarchy(departments);
  const levelMap = new Map(tree.map(item => [item.department.id, { level: item.level, parentId: item.parentId }]));
  return departments.map(d => {
    const info = levelMap.get(d.id);
    return {
      ...d,
      parentId: info?.parentId || undefined,
      level: info?.level || 1
    };
  });
}

/**
 * Trả về tập ID gồm chính phòng ban đang chọn và tất cả các cấp con/cháu bên dưới.
 * Dùng cho bộ lọc ở Nhân sự, Chấm công, Bảng lương, Thuế, BHXH...
 */
export function getDepartmentDescendantIdSet(departments: Department[] = [], targetDepartmentId: string): Set<string> {
  if (!targetDepartmentId || targetDepartmentId === 'all') return new Set();
  const tree = buildDepartmentHierarchy(departments);
  const found = tree.find(item => item.department.id === targetDepartmentId);
  if (!found) return new Set([targetDepartmentId]);
  return new Set(found.descendantIds);
}

/**
 * Lấy đường dẫn phân cấp đầy đủ của một phòng ban (VD: "Khối sản xuất › Bộ phận máy › Tổ 1").
 */
export function getDepartmentFullPath(departments: Department[] = [], departmentId?: string | null): string {
  if (!departmentId) return '';
  const tree = buildDepartmentHierarchy(departments);
  const found = tree.find(item => item.department.id === departmentId);
  return found ? found.fullPathLabel : (departments.find(d => d.id === departmentId)?.name || '');
}

/**
 * Nhãn hiển thị trong thẻ <option> dropdown có thụt lề phân cấp và ký hiệu cấp.
 */
export function getDepartmentOptionLabel(item: HierarchicalDepartmentItem, includeLevel = true): string {
  return includeLevel
    ? `${item.indentedLabel} (Cấp ${item.level})`
    : item.indentedLabel;
}

/**
 * Trả về tập ID không hợp lệ để làm cấp trên của targetId (gồm chính nó và các con/cháu của nó).
 */
export function getInvalidParentIdsForDepartment(departments: Department[] = [], targetId: string): Set<string> {
  return getDepartmentDescendantIdSet(departments, targetId);
}
