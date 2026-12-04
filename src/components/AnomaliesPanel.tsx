import { AlertTriangle, Check, CheckCircle2, FileWarning, UserX } from 'lucide-react';
import type {
  MatchedAttendanceRecord,
  UnmatchedPdfEmployee,
} from '../types/attendance';

interface AnomaliesPanelProps {
  records: MatchedAttendanceRecord[];
  unmatchedPdf: UnmatchedPdfEmployee[];
  crossPageFixedCount: number;
  onConfirmId: (recordKey: string, pdfId: string) => void;
  onConfirmAllSuggested: () => void;
  onUpdateRemark: (recordKey: string, remark: string) => void;
}

export function AnomaliesPanel({
  records,
  unmatchedPdf,
  crossPageFixedCount,
  onConfirmId,
  onConfirmAllSuggested,
  onUpdateRemark,
}: AnomaliesPanelProps) {
  const idIssues = records.filter(
    (r) =>
      r.matchMethod === 'name_missing_id' || r.matchMethod === 'name_mismatched_id'
  );
  const unconfirmedIdIssues = idIssues.filter((r) => !r.idConfirmed);

  const singleScans = records.filter((r) => r.status === 'incomplete_scan');

  const spellingDiffs = records.filter(
    (r) => r.matchMethod === 'exact_id' && r.nameDiffNote !== null
  );

  const excelMissingIdAndPdf = records.filter(
    (r) => r.matchMethod === 'unmatched_missing_id'
  );

  return (
    <div className="space-y-6">
      {/* Cross-page PDF stitch notice (factual data quality insight) */}
      {crossPageFixedCount > 0 && (
        <div className="clay-ice-panel px-5 py-4 flex items-start gap-3">
          <CheckCircle2 className="w-5 h-5 text-emerald-600 shrink-0 mt-0.5" />
          <div className="text-sm">
            <div className="font-display font-semibold text-[#143254]">
              ระบบจัดการแถวข้อมูลที่ถูกตัดข้ามหน้า PDF ให้อัตโนมัติแล้ว{' '}
              <span className="font-mono tabular-nums text-[#1E6EE8]">
                {crossPageFixedCount}
              </span>{' '}
              รายการ
            </div>
            <p className="mt-0.5 text-xs text-[#486B94] leading-relaxed">
              ไฟล์รายงาน PDF จากเครื่องสแกนมีการแบ่งหน้าทำให้ชื่อพนักงานอยู่ท้ายหน้าหนึ่ง ส่วนวันที่และเวลาสแกนหลุดไปอยู่ต้นหน้าถัดไป ระบบได้เชื่อมข้อมูลกลับให้ครบถ้วนโดยอัตโนมัติ
            </p>
          </div>
        </div>
      )}

      {/* 1. Missing or Mismatched Position IDs matched by Thai name */}
      <section className="clay-card overflow-hidden">
        <div className="px-5 py-4 border-b border-sky-100 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
          <div>
            <h2 className="font-display text-sm font-semibold text-[#143254]">
              01. เลขตำแหน่งว่างหรือไม่ตรงกับ PDF แต่จับคู่ชื่อได้ ({idIssues.length} รายการ)
            </h2>
            <p className="text-xs text-[#486B94] mt-0.5">
              ระบบถอดรหัสภาษาไทยจาก PDF แล้วเทียบชื่อ-สกุลให้อัตโนมัติ กรุณาตรวจสอบและกดยืนยันเพื่ออัปเดตรหัสในรายงานส่งออก
            </p>
          </div>
          {unconfirmedIdIssues.length > 0 && (
            <button
              type="button"
              onClick={onConfirmAllSuggested}
              className="clay-btn-primary px-4 py-2 text-xs font-medium whitespace-nowrap shrink-0"
            >
              ยืนยันทั้งหมด ({unconfirmedIdIssues.length})
            </button>
          )}
        </div>

        {idIssues.length === 0 ? (
          <div className="p-6 text-center text-xs text-[#5B7FA8]">
            ไม่พบรายการเลขตำแหน่งว่างหรือรหัสไม่ตรงกัน
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="clay-table-head border-b border-sky-100 text-[#3B5F88] font-semibold">
                  <th className="py-2.5 px-4">ชื่อ-สกุล (Excel)</th>
                  <th className="py-2.5 px-3">เลขตำแหน่ง Excel</th>
                  <th className="py-2.5 px-3">รหัสที่พบใน PDF</th>
                  <th className="py-2.5 px-3">ชื่อที่อ่านได้จาก PDF</th>
                  <th className="py-2.5 px-3 text-right">เวลาสแกน</th>
                  <th className="py-2.5 px-4 text-right">การดำเนินการ</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-sky-100/70">
                {idIssues.map((r) => (
                  <tr key={r.key} className="hover:bg-sky-50/50 transition-colors">
                    <td className="py-3 px-4 font-medium text-[#143254]">
                      {r.employee.fullName}
                      <div className="text-[11px] text-[#5B7FA8] font-normal">
                        {r.employee.positionTitle} · {r.employee.employmentType}
                      </div>
                    </td>
                    <td className="py-3 px-3 font-mono tabular-nums">
                      {r.employee.positionId ? (
                        <span className="text-rose-700 font-medium">
                          {r.employee.positionId}
                        </span>
                      ) : (
                        <span className="text-[#7E9EC2] font-sans italic">(ช่องว่าง)</span>
                      )}
                    </td>
                    <td className="py-3 px-3 font-mono font-semibold text-[#1E6EE8] tabular-nums">
                      {r.pdfEmployee?.employeeId}
                    </td>
                    <td className="py-3 px-3 text-[#274B74]">
                      {r.pdfEmployee?.decodedName}
                    </td>
                    <td className="py-3 px-3 text-right font-mono tabular-nums text-[#274B74]">
                      {r.firstTime || r.lastTime
                        ? `${r.firstTime ?? '—'} - ${r.lastTime ?? '—'}`
                        : 'ไม่พบเวลาสแกน'}
                    </td>
                    <td className="py-3 px-4 text-right">
                      {r.idConfirmed ? (
                        <span className="inline-flex items-center gap-1 text-emerald-700 font-medium">
                          <Check className="w-3.5 h-3.5" /> ยืนยันแล้ว
                        </span>
                      ) : (
                        <button
                          type="button"
                          onClick={() =>
                            r.pdfEmployee && onConfirmId(r.key, r.pdfEmployee.employeeId)
                          }
                          className="clay-btn-soft px-3 py-1.5 text-xs font-medium whitespace-nowrap"
                        >
                          ยืนยันใช้รหัสนี้
                        </button>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>

      {/* 2. Single Scan (Incomplete Check-in / Check-out) */}
      <section className="clay-card overflow-hidden">
        <div className="px-5 py-4 border-b border-sky-100">
          <h2 className="font-display text-sm font-semibold text-[#143254] flex items-center gap-2">
            <AlertTriangle className="w-4 h-4 text-orange-600" />
            <span>02. สแกนเวลาไม่ครบ (พบเพียง 1 ครั้ง) ({singleScans.length} รายการ)</span>
          </h2>
          <p className="text-xs text-[#486B94] mt-0.5">
            เครื่องสแกนบันทึกเวลาเพียงครั้งเดียว อาจเกิดจากการลืมสแกนนิ้วเข้างานหรือเลิกงาน ควรให้บุคลากรจัดทำบันทึกชี้แจง
          </p>
        </div>

        {singleScans.length === 0 ? (
          <div className="p-6 text-center text-xs text-[#5B7FA8]">
            ไม่พบบุคลากรที่สแกนเวลาไม่ครบในรอบนี้
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="clay-table-head border-b border-sky-100 text-[#3B5F88] font-semibold">
                  <th className="py-2.5 px-4">เลขตำแหน่ง</th>
                  <th className="py-2.5 px-3">ชื่อ-สกุล</th>
                  <th className="py-2.5 px-3 text-right">เวลาที่พบ</th>
                  <th className="py-2.5 px-3">ข้อสังเกตจากระบบ</th>
                  <th className="py-2.5 px-4">บันทึกหมายเหตุด่วน</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-sky-100/70">
                {singleScans.map((r) => (
                  <tr key={r.key} className="hover:bg-sky-50/50 transition-colors">
                    <td className="py-3 px-4 font-mono tabular-nums text-[#274B74]">
                      {r.resolvedId}
                    </td>
                    <td className="py-3 px-3 font-medium text-[#143254]">
                      {r.employee.fullName}
                      <div className="text-[11px] text-[#5B7FA8] font-normal">
                        {r.employee.positionTitle} · {r.employee.employmentType}
                      </div>
                    </td>
                    <td className="py-3 px-3 text-right font-mono font-semibold text-orange-700 tabular-nums">
                      {r.firstTime ?? r.lastTime}
                    </td>
                    <td className="py-3 px-3 text-[#486B94]">{r.singleScanHint}</td>
                    <td className="py-3 px-4">
                      <div className="flex items-center gap-1.5 flex-wrap">
                        {['ลืมสแกนเข้า', 'ลืมสแกนออก', 'ไปราชการครึ่งวัน'].map((preset) => (
                          <button
                            key={preset}
                            type="button"
                            onClick={() => onUpdateRemark(r.key, preset)}
                            className={`px-2.5 py-1 text-[11px] font-medium transition-all whitespace-nowrap ${
                              r.remark === preset
                                ? 'clay-btn-primary'
                                : 'clay-btn-soft'
                            }`}
                          >
                            {preset}
                          </button>
                        ))}
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>

      {/* 3. Found in PDF but NOT in Excel */}
      <div className="grid grid-cols-1 xl:grid-cols-2 gap-6">
        <section className="clay-card overflow-hidden">
          <div className="px-5 py-4 border-b border-sky-100">
            <h2 className="font-display text-sm font-semibold text-[#143254] flex items-center gap-2">
              <FileWarning className="w-4 h-4 text-rose-600" />
              <span>
                03. พบในไฟล์ PDF แต่ไม่มีในไฟล์ Excel ({unmatchedPdf.length} รายการ)
              </span>
            </h2>
            <p className="text-xs text-[#486B94] mt-0.5">
              อาจเป็นบุคลากรบรรจุใหม่ โอนย้ายมาช่วยราชการ หรือเปลี่ยนชื่อ-นามสกุล
            </p>
          </div>

          {unmatchedPdf.length === 0 ? (
            <div className="p-6 text-center text-xs text-[#5B7FA8]">
              รายชื่อใน PDF ตรงกับไฟล์ Excel ครบถ้วนทุกรายการ
            </div>
          ) : (
            <div className="divide-y divide-sky-100/70 text-xs">
              {unmatchedPdf.map((u) => (
                <div
                  key={u.pdfEmployee.employeeId}
                  className="px-5 py-3 flex items-center justify-between gap-4 hover:bg-sky-50/50 transition-colors"
                >
                  <div>
                    <div className="font-medium text-[#143254]">
                      <span className="font-mono text-[#1E6EE8] mr-2 tabular-nums">
                        {u.pdfEmployee.employeeId}
                      </span>
                      {u.pdfEmployee.decodedName}
                    </div>
                    <div className="text-[11px] text-[#5B7FA8] mt-0.5">
                      พบใน PDF หน้า {u.pdfEmployee.pageNumber}
                    </div>
                  </div>
                  <div className="font-mono tabular-nums text-[#274B74] text-right shrink-0">
                    {u.firstTime || u.lastTime
                      ? `${u.firstTime ?? '—'} - ${u.lastTime ?? '—'}`
                      : 'ไม่มีเวลาสแกน'}
                  </div>
                </div>
              ))}
            </div>
          )}
        </section>

        {/* 4. Minor Spelling Differences between Excel and Fingerprint Machine */}
        <section className="clay-card overflow-hidden">
          <div className="px-5 py-4 border-b border-sky-100">
            <h2 className="font-display text-sm font-semibold text-[#143254] flex items-center gap-2">
              <UserX className="w-4 h-4 text-sky-600" />
              <span>
                04. จับคู่ด้วยเลขตำแหน่งสำเร็จ แต่ชื่อสะกดต่างกัน ({spellingDiffs.length}{' '}
                รายการ)
              </span>
            </h2>
            <p className="text-xs text-[#486B94] mt-0.5">
              ตรวจสอบเวลาได้ปกติ แนะนำให้ปรับฐานข้อมูลเครื่องสแกนหรือ Excel ให้ตรงกันในอนาคต
            </p>
          </div>

          {spellingDiffs.length === 0 ? (
            <div className="p-6 text-center text-xs text-[#5B7FA8]">
              ชื่อ-สกุลตรงกันทั้งหมด
            </div>
          ) : (
            <div className="divide-y divide-sky-100/70 text-xs">
              {spellingDiffs.map((r) => (
                <div
                  key={r.key}
                  className="px-5 py-3 flex items-center justify-between gap-4 hover:bg-sky-50/50 transition-colors"
                >
                  <div>
                    <div className="font-medium text-[#143254]">
                      <span className="font-mono text-[#5B7FA8] mr-2 tabular-nums">
                        {r.resolvedId}
                      </span>
                      {r.employee.fullName}
                    </div>
                    <div className="text-[11px] text-amber-700 mt-0.5">
                      {r.nameDiffNote}
                    </div>
                  </div>
                </div>
              ))}
            </div>
          )}
        </section>
      </div>

      {/* 5. Excel employees with blank ID and not in PDF */}
      {excelMissingIdAndPdf.length > 0 && (
        <section className="clay-card overflow-hidden">
          <div className="px-5 py-4 border-b border-sky-100">
            <h2 className="font-display text-sm font-semibold text-[#143254]">
              05. รายชื่อใน Excel ที่ไม่มีเลขตำแหน่งและไม่พบใน PDF ({excelMissingIdAndPdf.length}{' '}
              รายการ)
            </h2>
            <p className="text-xs text-[#486B94] mt-0.5">
              ควรตรวจสอบว่าบุคลากรกลุ่มนี้ได้ขึ้นทะเบียนรหัสพนักงานในเครื่องสแกนนิ้วหรือยัง หรืออยู่กลุ่มที่ไม่ต้องสแกน
            </p>
          </div>
          <div className="p-5 grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-3 text-xs">
            {excelMissingIdAndPdf.map((r) => (
              <div
                key={r.key}
                className="clay-subcard px-3.5 py-2.5 flex flex-col"
              >
                <span className="font-medium text-[#143254]">{r.employee.fullName}</span>
                <span className="text-[11px] text-[#5B7FA8]">
                  {r.employee.positionTitle} · {r.employee.employmentType}
                </span>
              </div>
            ))}
          </div>
        </section>
      )}
    </div>
  );
}
