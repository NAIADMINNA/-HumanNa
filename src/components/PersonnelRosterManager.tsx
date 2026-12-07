import { useMemo, useState } from 'react';
import {
  ArrowRightLeft,
  Download,
  Edit3,
  RotateCcw,
  Search,
  Trash2,
  UserMinus,
  UserPlus,
  Users,
  X,
} from 'lucide-react';
import type { ExcelEmployee } from '../types/attendance';
import { compareEmploymentTypes } from '../utils/dailyArchive';
import {
  exportMasterRosterToExcel,
  type RetiredEmployee,
} from '../utils/systemBackup';

interface PersonnelRosterManagerProps {
  employees: ExcelEmployee[];
  retiredEmployees: RetiredEmployee[];
  isLocked: boolean;
  onRequestUnlock: () => void;
  onAddEmployee: (input: {
    fullName: string;
    employmentType: string;
    positionTitle: string;
    positionId: string;
  }) => void;
  onUpdateEmployee: (
    targetRowIndex: number,
    targetFullName: string,
    updated: {
      fullName: string;
      employmentType: string;
      positionTitle: string;
      positionId: string;
    }
  ) => void;
  onRetireEmployee: (
    targetRowIndex: number,
    targetFullName: string,
    reason: string
  ) => void;
  onRestoreRetiredEmployee: (retiredIndex: number) => void;
  onDeleteRetiredPermanently: (retiredIndex: number) => void;
}

const STANDARD_EMPLOYMENT_TYPES = [
  'ข้าราชการ',
  'พนักงานราชการ',
  'พนักงานกองทุน',
  'ลูกจ้างชั่วคราว',
];

const RETIRE_REASONS = [
  'ลาออก',
  'โอนย้ายหน่วยงาน',
  'เกษียณอายุราชการ',
  'ครบสัญญาจ้าง',
  'พ้นสภาพการปฏิบัติงาน',
];

export function PersonnelRosterManager({
  employees,
  retiredEmployees,
  isLocked,
  onRequestUnlock,
  onAddEmployee,
  onUpdateEmployee,
  onRetireEmployee,
  onRestoreRetiredEmployee,
  onDeleteRetiredPermanently,
}: PersonnelRosterManagerProps) {
  const [activeTab, setActiveTab] = useState<'active' | 'retired'>('active');
  const [searchQuery, setSearchQuery] = useState('');
  const [typeFilter, setTypeFilter] = useState('all');

  // Add / Edit modal state
  const [editorMode, setEditorMode] = useState<'add' | 'edit' | null>(null);
  const [editingTarget, setEditingTarget] = useState<ExcelEmployee | null>(null);
  const [formFullName, setFormFullName] = useState('');
  const [formType, setFormType] = useState('ข้าราชการ');
  const [formCustomType, setFormCustomType] = useState('');
  const [formPositionTitle, setFormPositionTitle] = useState('');
  const [formPositionId, setFormPositionId] = useState('');
  const [formError, setFormError] = useState<string | null>(null);

  // Retire confirmation modal state
  const [retireTarget, setRetireTarget] = useState<ExcelEmployee | null>(null);
  const [retireReason, setRetireReason] = useState(RETIRE_REASONS[0]);
  const [customRetireReason, setCustomRetireReason] = useState('');

  const allEmploymentTypes = useMemo(() => {
    const set = new Set<string>(STANDARD_EMPLOYMENT_TYPES);
    for (const e of employees) {
      if (e.employmentType) set.add(e.employmentType);
    }
    return Array.from(set).sort(compareEmploymentTypes);
  }, [employees]);

  const typeCounts = useMemo(() => {
    const map = new Map<string, number>();
    for (const e of employees) {
      const t = e.employmentType || 'ไม่ระบุประเภท';
      map.set(t, (map.get(t) ?? 0) + 1);
    }
    return Array.from(map.entries()).sort((a, b) =>
      compareEmploymentTypes(a[0], b[0])
    );
  }, [employees]);

  const filteredActive = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return [...employees]
      .filter((e) => {
        if (typeFilter !== 'all' && e.employmentType !== typeFilter) {
          return false;
        }
        if (q) {
          const hay =
            `${e.fullName} ${e.positionTitle} ${e.employmentType} ${e.positionId}`.toLowerCase();
          if (!hay.includes(q)) return false;
        }
        return true;
      })
      .sort(
        (a, b) =>
          compareEmploymentTypes(a.employmentType, b.employmentType) ||
          a.fullName.localeCompare(b.fullName, 'th')
      );
  }, [employees, searchQuery, typeFilter]);

  const openAddModal = () => {
    if (isLocked) {
      onRequestUnlock();
      return;
    }
    setEditorMode('add');
    setEditingTarget(null);
    setFormFullName('');
    setFormType('ข้าราชการ');
    setFormCustomType('');
    setFormPositionTitle('');
    setFormPositionId('');
    setFormError(null);
  };

  const openEditModal = (emp: ExcelEmployee) => {
    if (isLocked) {
      onRequestUnlock();
      return;
    }
    setEditorMode('edit');
    setEditingTarget(emp);
    setFormFullName(emp.fullName);
    if (allEmploymentTypes.includes(emp.employmentType)) {
      setFormType(emp.employmentType);
      setFormCustomType('');
    } else {
      setFormType('__custom__');
      setFormCustomType(emp.employmentType);
    }
    setFormPositionTitle(emp.positionTitle);
    setFormPositionId(emp.positionId);
    setFormError(null);
  };

  const handleSubmitEditor = () => {
    const cleanName = formFullName.trim();
    const resolvedType =
      formType === '__custom__' ? formCustomType.trim() : formType.trim();
    const cleanTitle = formPositionTitle.trim() || 'ไม่ระบุตำแหน่ง';
    const cleanId = formPositionId.trim();

    if (!cleanName) {
      setFormError('กรุณาระบุชื่อ-นามสกุลบุคลากร');
      return;
    }
    if (!resolvedType) {
      setFormError('กรุณาระบุประเภทบุคลากร');
      return;
    }

    if (editorMode === 'add') {
      const dup = employees.some(
        (e) => e.fullName.trim().toLowerCase() === cleanName.toLowerCase()
      );
      if (dup) {
        setFormError('มีชื่อ-นามสกุลนี้อยู่ในทะเบียนบุคลากรแล้ว');
        return;
      }
      onAddEmployee({
        fullName: cleanName,
        employmentType: resolvedType,
        positionTitle: cleanTitle,
        positionId: cleanId,
      });
    } else if (editorMode === 'edit' && editingTarget) {
      onUpdateEmployee(editingTarget.rowIndex, editingTarget.fullName, {
        fullName: cleanName,
        employmentType: resolvedType,
        positionTitle: cleanTitle,
        positionId: cleanId,
      });
    }
    setEditorMode(null);
    setEditingTarget(null);
  };

  const handleConfirmRetire = () => {
    if (!retireTarget) return;
    const finalReason =
      retireReason === '__custom__'
        ? customRetireReason.trim() || 'พ้นสภาพ'
        : retireReason;
    onRetireEmployee(
      retireTarget.rowIndex,
      retireTarget.fullName,
      finalReason
    );
    setRetireTarget(null);
    setCustomRetireReason('');
  };

  return (
    <section className="clay-card p-6 space-y-4">
      {/* Header */}
      <div className="pb-4 border-b border-sky-200/80 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
        <div>
          <h2 className="font-display text-sm font-semibold text-[#123866] flex items-center gap-2">
            <Users className="w-4 h-4 text-[#1F74EC]" />
            <span>
              จัดการทะเบียนบุคลากรบนหน้าเว็บ ({employees.length} คน)
            </span>
          </h2>
          <p className="text-xs text-[#486B94] mt-0.5">
            เพิ่มบุคลากรเข้าใหม่ แก้ไขตำแหน่ง ย้ายประเภทบุคลากร หรือปรับสถานะพ้นสภาพได้ทันทีโดยไม่ต้องแก้ไฟล์ Excel ใหม่ทุกครั้ง
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={openAddModal}
            className="clay-btn-primary inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold whitespace-nowrap"
          >
            <UserPlus className="w-3.5 h-3.5" />
            <span>เพิ่มบุคลากรใหม่</span>
          </button>
          <button
            type="button"
            disabled={employees.length === 0}
            onClick={() => exportMasterRosterToExcel(employees)}
            className="clay-btn-emerald inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold disabled:opacity-50 whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" />
            <span>ส่งออกทะเบียน Excel</span>
          </button>
        </div>
      </div>

      {/* Group Count Summary Chips */}
      {typeCounts.length > 0 && (
        <div className="flex flex-wrap items-center gap-2">
          {typeCounts.map(([type, count]) => (
            <button
              key={type}
              type="button"
              onClick={() => {
                setActiveTab('active');
                setTypeFilter((prev) => (prev === type ? 'all' : type));
              }}
              className={`px-3 py-1 rounded-xl text-xs font-semibold border transition-all ${
                typeFilter === type && activeTab === 'active'
                  ? 'bg-[#1F74EC] text-white border-[#155CC2]'
                  : 'bg-[#F0F7FF] text-[#174885] border-[#9ECAFB] hover:bg-[#E1F0FF]'
              }`}
            >
              {type}{' '}
              <span className="font-mono tabular-nums opacity-90">
                ({count})
              </span>
            </button>
          ))}
        </div>
      )}

      {/* Tabs + Search/Filter */}
      <div className="flex flex-col md:flex-row md:items-center md:justify-between gap-2.5">
        <div className="clay-track inline-flex items-center gap-1 p-1 self-start">
          <button
            type="button"
            onClick={() => setActiveTab('active')}
            className={`px-3 py-1.5 text-xs font-medium transition-all whitespace-nowrap ${
              activeTab === 'active'
                ? 'clay-tab-active font-semibold'
                : 'text-[#426A99] hover:text-[#154A9B]'
            }`}
          >
            กำลังปฏิบัติงาน ({employees.length})
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('retired')}
            className={`px-3 py-1.5 text-xs font-medium transition-all whitespace-nowrap ${
              activeTab === 'retired'
                ? 'clay-tab-active font-semibold'
                : 'text-[#426A99] hover:text-[#154A9B]'
            }`}
          >
            พ้นสภาพ / ย้ายออก ({retiredEmployees.length})
          </button>
        </div>

        {activeTab === 'active' && (
          <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-2">
            <div className="relative sm:w-64">
              <Search className="w-4 h-4 text-[#5883B3] absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="ค้นหาชื่อ-สกุล ตำแหน่ง รหัส..."
                className="clay-input w-full pl-9 pr-3 py-2 text-xs placeholder:text-[#7A9EC4]"
              />
            </div>

            <select
              aria-label="กรองประเภทบุคลากร"
              value={typeFilter}
              onChange={(e) => setTypeFilter(e.target.value)}
              className="clay-input px-3 py-2 text-xs"
            >
              <option value="all">ประเภท: ทั้งหมด</option>
              {allEmploymentTypes.map((t) => (
                <option key={t} value={t}>
                  {t}
                </option>
              ))}
            </select>
          </div>
        )}
      </div>

      {/* Active Personnel Table */}
      {activeTab === 'active' ? (
        <div className="rounded-2xl border-2 border-[#B9DAFC] bg-white overflow-hidden">
          <div className="max-h-[380px] overflow-auto">
            {filteredActive.length === 0 ? (
              <div className="p-8 text-center text-xs text-[#557DA8]">
                ไม่พบรายชื่อบุคลากรตามเงื่อนไขที่ค้นหา
              </div>
            ) : (
              <table className="w-full text-left border-collapse text-xs">
                <thead className="sticky top-0 z-10">
                  <tr className="clay-table-head border-b border-sky-200/80 text-[11px] text-[#3B5F88] font-semibold">
                    <th className="py-2.5 pl-4 pr-2 w-10 text-right font-mono">
                      #
                    </th>
                    <th className="py-2.5 px-3 min-w-[180px]">ชื่อ-สกุล</th>
                    <th className="py-2.5 px-3 min-w-[125px]">ประเภท</th>
                    <th className="py-2.5 px-3 min-w-[180px]">ตำแหน่ง</th>
                    <th className="py-2.5 px-3 min-w-[100px]">รหัส/เลขตำแหน่ง</th>
                    <th className="py-2.5 pl-3 pr-4 text-right min-w-[185px]">
                      จัดการ
                    </th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredActive.map((emp, idx) => (
                    <tr
                      key={`${emp.rowIndex}-${emp.fullName}`}
                      className="hover:bg-sky-50/50 transition-colors"
                    >
                      <td className="py-2.5 pl-4 pr-2 text-right font-mono text-slate-400 tabular-nums">
                        {idx + 1}
                      </td>
                      <td className="py-2.5 px-3 font-medium text-[#123866]">
                        {emp.fullName}
                      </td>
                      <td className="py-2.5 px-3">
                        <span className="inline-flex items-center px-2 py-0.5 rounded-lg bg-[#EBF5FF] border border-[#9ECAFB] text-[#1755A8] text-[11px] font-medium whitespace-nowrap">
                          {emp.employmentType}
                        </span>
                      </td>
                      <td className="py-2.5 px-3 text-slate-600">
                        {emp.positionTitle}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-slate-500 tabular-nums">
                        {emp.positionId || '—'}
                      </td>
                      <td className="py-2.5 pl-3 pr-4 text-right">
                        <div className="inline-flex items-center justify-end gap-1.5">
                          <button
                            type="button"
                            onClick={() => openEditModal(emp)}
                            className="clay-btn-white inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-[#1755A8]"
                            title="แก้ไขข้อมูลหรือย้ายประเภทบุคลากร"
                          >
                            <Edit3 className="w-3 h-3" />
                            <span>แก้ไข/ย้ายประเภท</span>
                          </button>
                          <button
                            type="button"
                            onClick={() => {
                              if (isLocked) {
                                onRequestUnlock();
                                return;
                              }
                              setRetireTarget(emp);
                              setRetireReason(RETIRE_REASONS[0]);
                              setCustomRetireReason('');
                            }}
                            className="inline-flex items-center gap-1 px-2.5 py-1 rounded-xl border border-rose-200 bg-rose-50 hover:bg-rose-100 text-rose-700 text-[11px] font-semibold transition-colors"
                            title="ปรับสถานะพ้นสภาพ/ย้ายออก"
                          >
                            <UserMinus className="w-3 h-3" />
                            <span>พ้นสภาพ</span>
                          </button>
                        </div>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        </div>
      ) : (
        /* Retired Personnel Archive Table */
        <div className="rounded-2xl border-2 border-[#B9DAFC] bg-white overflow-hidden">
          {retiredEmployees.length === 0 ? (
            <div className="p-8 text-center text-xs text-[#557DA8]">
              ยังไม่มีรายชื่อบุคลากรที่ปรับสถานะพ้นสภาพ / ย้ายออก
            </div>
          ) : (
            <div className="max-h-[340px] overflow-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead className="sticky top-0 z-10">
                  <tr className="clay-table-head border-b border-sky-200/80 text-[11px] text-[#3B5F88] font-semibold">
                    <th className="py-2.5 pl-4 pr-2 w-10 text-right font-mono">
                      #
                    </th>
                    <th className="py-2.5 px-3">ชื่อ-สกุล</th>
                    <th className="py-2.5 px-3">ประเภทเดิม / ตำแหน่ง</th>
                    <th className="py-2.5 px-3">เหตุผล / วันที่บันทึก</th>
                    <th className="py-2.5 pl-3 pr-4 text-right">จัดการ</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {retiredEmployees.map((item, idx) => (
                    <tr
                      key={`${item.employee.fullName}-${item.retiredAt}-${idx}`}
                      className="hover:bg-slate-50/70"
                    >
                      <td className="py-2.5 pl-4 pr-2 text-right font-mono text-slate-400">
                        {idx + 1}
                      </td>
                      <td className="py-2.5 px-3 font-medium text-slate-700">
                        {item.employee.fullName}
                      </td>
                      <td className="py-2.5 px-3 text-slate-500">
                        {item.employee.employmentType} ·{' '}
                        {item.employee.positionTitle}
                      </td>
                      <td className="py-2.5 px-3">
                        <span className="inline-flex items-center px-2 py-0.5 rounded-lg bg-rose-50 border border-rose-200 text-rose-800 text-[11px] font-medium">
                          {item.reason}
                        </span>
                        <span className="ml-2 text-[11px] text-slate-400 font-mono">
                          {new Date(item.retiredAt).toLocaleDateString('th-TH')}
                        </span>
                      </td>
                      <td className="py-2.5 pl-3 pr-4 text-right">
                        <div className="inline-flex items-center gap-1.5">
                          <button
                            type="button"
                            onClick={() => {
                              if (isLocked) {
                                onRequestUnlock();
                                return;
                              }
                              onRestoreRetiredEmployee(idx);
                            }}
                            className="clay-btn-emerald inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold"
                          >
                            <RotateCcw className="w-3 h-3" />
                            <span>กู้คืนเข้าทะเบียน</span>
                          </button>
                          <button
                            type="button"
                            onClick={() => {
                              if (isLocked) {
                                onRequestUnlock();
                                return;
                              }
                              onDeleteRetiredPermanently(idx);
                            }}
                            title="ลบประวัติถาวร"
                            className="p-1.5 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}

      {/* Add / Edit / Transfer Type Modal */}
      {editorMode && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-[#123562]/40 backdrop-blur-[3px] p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="clay-card w-full max-w-lg p-6 space-y-4">
            <div className="flex items-start justify-between gap-3 pb-3 border-b border-sky-200/80">
              <div>
                <h3 className="font-display text-base font-semibold text-[#123866] flex items-center gap-2">
                  {editorMode === 'add' ? (
                    <UserPlus className="w-4 h-4 text-[#1F74EC]" />
                  ) : (
                    <ArrowRightLeft className="w-4 h-4 text-[#1F74EC]" />
                  )}
                  <span>
                    {editorMode === 'add'
                      ? 'เพิ่มบุคลากรใหม่เข้าทะเบียน'
                      : 'แก้ไขข้อมูล / ย้ายประเภทบุคลากร'}
                  </span>
                </h3>
                <p className="text-xs text-[#557DA8] mt-0.5">
                  {editorMode === 'add'
                    ? 'เพิ่มรายชื่อใหม่เพื่อใช้จับคู่กับไฟล์สแกนเวลา PDF ทันที'
                    : 'สามารถแก้ไขชื่อ ตำแหน่ง รหัสสแกน หรือเปลี่ยนประเภทบุคลากรได้โดยตรง'}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setEditorMode(null)}
                className="p-1.5 text-slate-400 hover:text-slate-700 rounded-xl"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="space-y-3">
              <label className="block">
                <span className="text-xs font-semibold text-[#123866]">
                  ชื่อ-นามสกุล (รวมคำนำหน้า เช่น นาย/นาง/นางสาว) *
                </span>
                <input
                  type="text"
                  value={formFullName}
                  onChange={(e) => {
                    setFormFullName(e.target.value);
                    setFormError(null);
                  }}
                  placeholder="เช่น นางสาวสมหญิง ใจดี"
                  className="clay-input mt-1 w-full px-3.5 py-2 text-xs"
                />
              </label>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <label className="block">
                  <span className="text-xs font-semibold text-[#123866]">
                    ประเภทบุคลากร *
                  </span>
                  <select
                    value={formType}
                    onChange={(e) => {
                      setFormType(e.target.value);
                      setFormError(null);
                    }}
                    className="clay-input mt-1 w-full px-3 py-2 text-xs"
                  >
                    {allEmploymentTypes.map((t) => (
                      <option key={t} value={t}>
                        {t}
                      </option>
                    ))}
                    <option value="__custom__">กำหนดประเภทเอง...</option>
                  </select>
                </label>

                <label className="block">
                  <span className="text-xs font-semibold text-[#123866]">
                    เลขตำแหน่ง / รหัสเครื่องสแกน (ถ้ามี)
                  </span>
                  <input
                    type="text"
                    value={formPositionId}
                    onChange={(e) => setFormPositionId(e.target.value)}
                    placeholder="เช่น 00145 หรือเว้นว่าง"
                    className="clay-input mt-1 w-full px-3.5 py-2 text-xs font-mono"
                  />
                </label>
              </div>

              {formType === '__custom__' && (
                <label className="block">
                  <span className="text-xs font-semibold text-[#123866]">
                    ระบุชื่อประเภทบุคลากร *
                  </span>
                  <input
                    type="text"
                    value={formCustomType}
                    onChange={(e) => {
                      setFormCustomType(e.target.value);
                      setFormError(null);
                    }}
                    placeholder="เช่น ลูกจ้างเหมาบริการ"
                    className="clay-input mt-1 w-full px-3.5 py-2 text-xs"
                  />
                </label>
              )}

              <label className="block">
                <span className="text-xs font-semibold text-[#123866]">
                  ตำแหน่งงาน
                </span>
                <input
                  type="text"
                  value={formPositionTitle}
                  onChange={(e) => setFormPositionTitle(e.target.value)}
                  placeholder="เช่น นักวิชาการสาธารณสุขปฏิบัติการ"
                  className="clay-input mt-1 w-full px-3.5 py-2 text-xs"
                />
              </label>

              {formError && (
                <p className="text-xs font-medium text-rose-700">{formError}</p>
              )}
            </div>

            <div className="pt-2 flex items-center justify-end gap-2 border-t border-sky-100">
              <button
                type="button"
                onClick={() => setEditorMode(null)}
                className="clay-btn-white px-4 py-2 text-xs font-semibold"
              >
                ยกเลิก
              </button>
              <button
                type="button"
                onClick={handleSubmitEditor}
                className="clay-btn-primary px-4 py-2 text-xs font-semibold"
              >
                {editorMode === 'add' ? 'เพิ่มเข้าทะเบียน' : 'บันทึกการเปลี่ยนแปลง'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Retire / Terminate Confirmation Modal */}
      {retireTarget && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-[#123562]/40 backdrop-blur-[3px] p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="clay-card w-full max-w-md p-6 space-y-4">
            <div className="flex items-start justify-between gap-3 pb-3 border-b border-rose-200">
              <div>
                <h3 className="font-display text-base font-semibold text-rose-900 flex items-center gap-2">
                  <UserMinus className="w-4 h-4 text-rose-600" />
                  <span>ยืนยันปรับสถานะพ้นสภาพ / ย้ายออก</span>
                </h3>
                <p className="text-xs text-slate-600 mt-1">
                  บุคลากรจะถูกถอดออกจากรายชื่อตรวจเวลาประจำวัน และเก็บไว้ในแท็บ &ldquo;พ้นสภาพ / ย้ายออก&rdquo; (กู้คืนได้ภายหลัง)
                </p>
              </div>
              <button
                type="button"
                onClick={() => setRetireTarget(null)}
                className="p-1 text-slate-400 hover:text-slate-700"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="rounded-xl bg-rose-50/80 border border-rose-200 p-3.5 text-xs space-y-1">
              <div className="font-semibold text-rose-950">
                {retireTarget.fullName}
              </div>
              <div className="text-rose-800">
                {retireTarget.employmentType} · {retireTarget.positionTitle}
              </div>
            </div>

            <div className="space-y-2.5">
              <label className="block">
                <span className="text-xs font-semibold text-[#123866]">
                  เหตุผลการพ้นสภาพ
                </span>
                <select
                  value={retireReason}
                  onChange={(e) => setRetireReason(e.target.value)}
                  className="clay-input mt-1 w-full px-3 py-2 text-xs"
                >
                  {RETIRE_REASONS.map((r) => (
                    <option key={r} value={r}>
                      {r}
                    </option>
                  ))}
                  <option value="__custom__">ระบุเหตุผลอื่น...</option>
                </select>
              </label>

              {retireReason === '__custom__' && (
                <input
                  type="text"
                  value={customRetireReason}
                  onChange={(e) => setCustomRetireReason(e.target.value)}
                  placeholder="พิมพ์เหตุผล เช่น ลาศึกษาต่อ"
                  className="clay-input w-full px-3.5 py-2 text-xs"
                />
              )}
            </div>

            <div className="pt-2 flex items-center justify-end gap-2 border-t border-sky-100">
              <button
                type="button"
                onClick={() => setRetireTarget(null)}
                className="clay-btn-white px-4 py-2 text-xs font-semibold"
              >
                ยกเลิก
              </button>
              <button
                type="button"
                onClick={handleConfirmRetire}
                className="px-4 py-2 rounded-2xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-semibold shadow-sm transition-colors"
              >
                ยืนยันปรับพ้นสภาพ
              </button>
            </div>
          </div>
        </div>
      )}
    </section>
  );
}
