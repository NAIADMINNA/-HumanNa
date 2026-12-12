import { useMemo, useState } from 'react';
import {
  ArrowRight,
  Check,
  Clock,
  Download,
  History,
  Search,
  UserCheck,
  X,
} from 'lucide-react';
import {
  exportAuditLogsToCsv,
  formatAuditTimestampThai,
  getAuditCategoryMeta,
  isSameLocalDay,
  type AuditLogCategory,
  type AuditLogEntry,
} from '../utils/auditLog';

interface AuditLogPanelProps {
  logs: AuditLogEntry[];
  actorName: string;
  googleUserDisplayName: string | null;
  onChangeActorName: (nextName: string) => void;
}

type CategoryFilter = 'all' | 'remark' | 'planned_leave' | 'roster' | 'files' | 'system';

export function AuditLogPanel({
  logs,
  actorName,
  googleUserDisplayName,
  onChangeActorName,
}: AuditLogPanelProps) {
  const [categoryFilter, setCategoryFilter] = useState<CategoryFilter>('all');
  const [searchQuery, setSearchQuery] = useState('');
  const [actorDraft, setActorDraft] = useState(actorName);
  const [savedNotice, setSavedNotice] = useState(false);

  const effectiveActorDisplay =
    actorName.trim() || googleUserDisplayName || 'เจ้าหน้าที่ (ไม่ระบุชื่อ)';

  const stats = useMemo(() => {
    const now = new Date();
    let todayCount = 0;
    let remarkAndLeaveCount = 0;
    let rosterAndUploadCount = 0;

    for (const log of logs) {
      if (isSameLocalDay(log.createdAtIso, now)) todayCount++;
      if (log.category === 'remark' || log.category === 'planned_leave') {
        remarkAndLeaveCount++;
      }
      if (
        log.category === 'roster' ||
        log.category === 'upload' ||
        log.category === 'snapshot'
      ) {
        rosterAndUploadCount++;
      }
    }

    return {
      total: logs.length,
      todayCount,
      remarkAndLeaveCount,
      rosterAndUploadCount,
    };
  }, [logs]);

  const filteredLogs = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return logs.filter((log) => {
      if (categoryFilter === 'remark' && log.category !== 'remark') return false;
      if (categoryFilter === 'planned_leave' && log.category !== 'planned_leave')
        return false;
      if (categoryFilter === 'roster' && log.category !== 'roster') return false;
      if (
        categoryFilter === 'files' &&
        log.category !== 'upload' &&
        log.category !== 'snapshot'
      ) {
        return false;
      }
      if (
        categoryFilter === 'system' &&
        log.category !== 'settings' &&
        log.category !== 'sync'
      ) {
        return false;
      }

      if (!q) return true;
      const haystack = [
        log.action,
        log.targetName,
        log.dateLabel,
        log.beforeValue,
        log.afterValue,
        log.actorName,
        getAuditCategoryMeta(log.category).label,
      ]
        .join(' ')
        .toLowerCase();
      return haystack.includes(q);
    });
  }, [categoryFilter, logs, searchQuery]);

  const handleSaveActor = () => {
    onChangeActorName(actorDraft.trim());
    setSavedNotice(true);
    window.setTimeout(() => setSavedNotice(false), 2000);
  };

  const filterTabs: Array<{ id: CategoryFilter; label: string }> = [
    { id: 'all', label: 'ทั้งหมด' },
    { id: 'remark', label: 'หมายเหตุรายวัน' },
    { id: 'planned_leave', label: 'แผนลาล่วงหน้า' },
    { id: 'roster', label: 'ทะเบียนบุคลากร' },
    { id: 'files', label: 'นำเข้า/ลบวัน' },
    { id: 'system', label: 'ตั้งค่า/ซิงค์' },
  ];

  const renderCategoryBadge = (category: AuditLogCategory) => {
    const meta = getAuditCategoryMeta(category);
    return (
      <span
        className={`inline-flex items-center px-2.5 py-0.5 rounded-lg text-[11px] font-semibold whitespace-nowrap ${meta.badgeClass}`}
      >
        {meta.label}
      </span>
    );
  };

  return (
    <div className="space-y-5">
      {/* KPI Summary Cards */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3.5">
        <div className="clay-card p-4">
          <div className="text-xs font-medium text-[#486B94]">
            ประวัติทั้งหมด (ล่าสุด 250 รายการ)
          </div>
          <div className="mt-1 font-display text-2xl font-bold text-[#143254] tabular-nums">
            {stats.total}
          </div>
          <div className="text-[11px] text-[#5B7DA6] mt-0.5">
            บันทึกอัตโนมัติแบบเรียลไทม์
          </div>
        </div>

        <div className="clay-mint-card p-4">
          <div className="text-xs font-medium text-emerald-900/80">
            แก้ไขวันนี้
          </div>
          <div className="mt-1 font-display text-2xl font-bold text-emerald-900 tabular-nums">
            {stats.todayCount}
          </div>
          <div className="text-[11px] text-emerald-800/80 mt-0.5">
            รายการที่มีการเปลี่ยนแปลงวันนี้
          </div>
        </div>

        <div className="clay-card p-4">
          <div className="text-xs font-medium text-[#486B94]">
            หมายเหตุ &amp; แผนลาล่วงหน้า
          </div>
          <div className="mt-1 font-display text-2xl font-bold text-[#1F74EC] tabular-nums">
            {stats.remarkAndLeaveCount}
          </div>
          <div className="text-[11px] text-[#5B7DA6] mt-0.5">
            แก้เหตุผลและทะเบียนการลา
          </div>
        </div>

        <div className="clay-yellow-card p-4">
          <div className="text-xs font-medium text-[#7A4B06]">
            นำเข้าไฟล์ &amp; รายชื่อ
          </div>
          <div className="mt-1 font-display text-2xl font-bold text-[#7A4B06] tabular-nums">
            {stats.rosterAndUploadCount}
          </div>
          <div className="text-[11px] text-[#8A5A12] mt-0.5">
            อัปโหลด PDF/Excel และปรับทะเบียน
          </div>
        </div>
      </div>

      {/* Officer / Workstation Name Strip */}
      <section className="clay-card p-4 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
        <div className="flex items-start gap-3 min-w-0">
          <div className="w-10 h-10 rounded-2xl bg-gradient-to-br from-[#D6FCE6] to-[#E8F6FF] border border-white shadow-xs flex items-center justify-center shrink-0">
            <UserCheck className="w-5 h-5 text-[#1F74EC]" />
          </div>
          <div className="min-w-0">
            <h2 className="font-display text-sm font-semibold text-[#143254]">
              ชื่อผู้ดำเนินการบนเครื่องนี้ (แสดงในประวัติทุกครั้งที่แก้ไข)
            </h2>
            <p className="text-xs text-[#486B94] mt-0.5">
              ค่าปัจจุบัน:{' '}
              <strong className="text-[#123866]">{effectiveActorDisplay}</strong>{' '}
              · กำหนดชื่อเจ้าหน้าที่หรือหมายเลขเครื่องเพื่อให้รู้ที่มาเมื่อใช้งานร่วมกันหลายเครื่องโดยไม่ต้อง Login
            </p>
          </div>
        </div>

        <div className="flex items-center gap-2 shrink-0 flex-wrap">
          <input
            type="text"
            value={actorDraft}
            onChange={(e) => setActorDraft(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') handleSaveActor();
            }}
            maxLength={100}
            placeholder="เช่น จนท.การเจ้าหน้าที่ (เครื่อง 1)"
            className="clay-input px-3 py-2 text-xs w-64 max-w-full"
          />
          <button
            type="button"
            onClick={handleSaveActor}
            className="clay-btn-primary inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold cursor-pointer whitespace-nowrap"
          >
            {savedNotice ? (
              <>
                <Check className="w-3.5 h-3.5" />
                <span>บันทึกชื่อแล้ว</span>
              </>
            ) : (
              <span>บันทึกชื่อเครื่อง</span>
            )}
          </button>
        </div>
      </section>

      {/* Filters & Export Toolbar */}
      <section className="clay-card p-5 space-y-4">
        <div className="flex flex-col md:flex-row md:items-center md:justify-between gap-3">
          <div className="flex items-center gap-1.5 flex-wrap">
            {filterTabs.map((tab) => {
              const active = categoryFilter === tab.id;
              return (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setCategoryFilter(tab.id)}
                  className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all cursor-pointer ${
                    active
                      ? 'bg-[#1F74EC] text-white shadow-xs'
                      : 'bg-[#F0F7FF] text-[#355A87] hover:bg-[#E1F0FF]'
                  }`}
                >
                  {tab.label}
                </button>
              );
            })}
          </div>

          <div className="flex items-center gap-2 flex-wrap">
            <div className="relative flex-1 sm:w-64">
              <Search className="w-3.5 h-3.5 text-[#5B7DA6] absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="ค้นหาชื่อบุคลากร, เหตุผล, ผู้แก้ไข..."
                className="clay-input w-full pl-8 pr-8 py-1.5 text-xs"
              />
              {searchQuery && (
                <button
                  type="button"
                  onClick={() => setSearchQuery('')}
                  aria-label="ล้างคำค้นหา"
                  className="absolute right-2.5 top-1/2 -translate-y-1/2 text-[#5B7DA6] hover:text-[#143254] cursor-pointer"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              )}
            </div>

            <button
              type="button"
              onClick={() => exportAuditLogsToCsv(filteredLogs)}
              disabled={filteredLogs.length === 0}
              className="clay-btn-emerald inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold disabled:opacity-50 cursor-pointer whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" />
              <span>ส่งออก CSV ({filteredLogs.length})</span>
            </button>
          </div>
        </div>

        {/* Audit Log Table */}
        {filteredLogs.length === 0 ? (
          <div className="rounded-2xl border border-dashed border-sky-200 bg-[#F7FBFF] py-12 px-6 text-center space-y-2">
            <div className="w-11 h-11 rounded-2xl bg-sky-100 text-[#1F74EC] flex items-center justify-center mx-auto">
              <History className="w-5 h-5" />
            </div>
            <div className="font-display text-sm font-semibold text-[#143254]">
              {logs.length === 0
                ? 'ยังไม่มีประวัติการแก้ไขข้อมูลในระบบ'
                : 'ไม่พบประวัติที่ตรงกับเงื่อนไขการค้นหา'}
            </div>
            <p className="text-xs text-[#5B7DA6] max-w-md mx-auto leading-relaxed">
              เมื่อมีการแก้ไขหมายเหตุ เพิ่มหรือลบแผนลาล่วงหน้า อัปโหลดไฟล์ PDF/Excel หรือปรับปรุงทะเบียนบุคลากร ระบบจะบันทึกวันเวลาและรายละเอียดไว้ที่นี่อัตโนมัติ
            </p>
          </div>
        ) : (
          <div className="overflow-x-auto rounded-2xl border border-sky-100 bg-white">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="bg-[#EEF7FF] text-[#1D4473] border-b border-sky-100">
                  <th className="py-2.5 px-3.5 font-semibold whitespace-nowrap">
                    วันเวลา
                  </th>
                  <th className="py-2.5 px-3.5 font-semibold whitespace-nowrap">
                    หมวดหมู่
                  </th>
                  <th className="py-2.5 px-3.5 font-semibold whitespace-nowrap">
                    การดำเนินการ / เป้าหมาย
                  </th>
                  <th className="py-2.5 px-3.5 font-semibold whitespace-nowrap">
                    วันที่อ้างอิง
                  </th>
                  <th className="py-2.5 px-3.5 font-semibold">
                    รายละเอียดการเปลี่ยนแปลง (เดิม → ใหม่)
                  </th>
                  <th className="py-2.5 px-3.5 font-semibold whitespace-nowrap">
                    ผู้ดำเนินการ
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-sky-100/80">
                {filteredLogs.map((log) => (
                  <tr
                    key={log.id}
                    className="hover:bg-[#F5FAFF] transition-colors align-top"
                  >
                    <td className="py-2.5 px-3.5 whitespace-nowrap text-[#3B6496] tabular-nums">
                      <div className="inline-flex items-center gap-1.5">
                        <Clock className="w-3.5 h-3.5 text-sky-500 shrink-0" />
                        <span>{formatAuditTimestampThai(log.createdAtIso)}</span>
                      </div>
                    </td>
                    <td className="py-2.5 px-3.5 whitespace-nowrap">
                      {renderCategoryBadge(log.category)}
                    </td>
                    <td className="py-2.5 px-3.5">
                      <div className="font-semibold text-[#143254]">
                        {log.action}
                      </div>
                      {log.targetName && (
                        <div className="text-[11px] text-[#486B94] mt-0.5">
                          {log.targetName}
                        </div>
                      )}
                    </td>
                    <td className="py-2.5 px-3.5 whitespace-nowrap text-[#355A87] tabular-nums">
                      {log.dateLabel || '-'}
                    </td>
                    <td className="py-2.5 px-3.5 min-w-[220px]">
                      {log.beforeValue && log.afterValue ? (
                        <div className="flex items-center gap-1.5 flex-wrap">
                          <span className="px-2 py-0.5 rounded-md bg-slate-100 text-slate-600 line-through decoration-slate-400">
                            {log.beforeValue}
                          </span>
                          <ArrowRight className="w-3.5 h-3.5 text-[#1F74EC] shrink-0" />
                          <span className="px-2 py-0.5 rounded-md bg-emerald-50 text-emerald-800 font-medium border border-emerald-200/70">
                            {log.afterValue}
                          </span>
                        </div>
                      ) : log.afterValue ? (
                        <span className="text-[#143254] font-medium">
                          {log.afterValue}
                        </span>
                      ) : log.beforeValue ? (
                        <span className="text-rose-700">
                          เดิม: {log.beforeValue}
                        </span>
                      ) : (
                        <span className="text-slate-400">-</span>
                      )}
                    </td>
                    <td className="py-2.5 px-3.5 whitespace-nowrap">
                      <span className="inline-flex items-center px-2 py-0.5 rounded-lg bg-[#F0F7FF] text-[#1D4473] font-medium">
                        {log.actorName || 'เจ้าหน้าที่'}
                      </span>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>
    </div>
  );
}
