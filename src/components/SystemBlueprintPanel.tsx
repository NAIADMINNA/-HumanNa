import { ArrowRight, CheckCircle2 } from 'lucide-react';
import type { AttendanceSummary } from '../types/attendance';

interface SystemBlueprintPanelProps {
  summary: AttendanceSummary;
  crossPageFixedCount: number;
  onGoToAudit: () => void;
}

export function SystemBlueprintPanel({
  summary,
  crossPageFixedCount,
  onGoToAudit,
}: SystemBlueprintPanelProps) {
  const architectures = [
    {
      number: '01',
      title: 'เว็บแอปประมวลผลบนเบราว์เซอร์ (พร้อมใช้งานแล้วในหน้านี้)',
      audience: 'เหมาะสำหรับเจ้าหน้าที่ HR / ธุรการ ใช้งานประจำวันทันที',
      howItWorks:
        'ลากวางไฟล์ Excel รายชื่อและไฟล์ PDF รายงานเวลาลงหน้าเว็บ ระบบอ่านพิกัดข้อความจาก PDF, ถอดรหัสฟอนต์ไทย, ต่อแถวข้ามหน้า, จับคู่เลขตำแหน่ง/ชื่อ และส่งออก Excel สรุปผลได้ทันทีภายใน 1–2 วินาที',
      pros: [
        'ไม่ต้องติดตั้งโปรแกรม ไม่ต้องขอเซิร์ฟเวอร์ ข้อมูลรายชื่อไม่ถูกส่งออกนอกเครื่อง',
        'ตรวจจับเคสผิดปกติอัตโนมัติ (ช่องรหัสว่าง, รหัสไม่ตรงกัน, สแกนครั้งเดียว)',
        'รองรับการบันทึกหมายเหตุลา/ไปราชการ และส่งออกเป็น .xlsx พร้อมเสนอผู้บริหาร',
      ],
    },
    {
      number: '02',
      title: 'ระบบอัตโนมัติบน Google Workspace (Google Drive + Apps Script / Sheets)',
      audience: 'เหมาะสำหรับหน่วยงานที่ใช้ Google Sheets เก็บทะเบียนบุคลากรและใบลาอยู่แล้ว',
      howItWorks:
        'ตั้งโฟลเดอร์ Google Drive ประจำวัน เมื่อเจ้าหน้าที่โยนไฟล์ PDF เข้าโฟลเดอร์ สคริปต์จะดึงข้อมูลมาเทียบกับ Master Sheet อัตโนมัติ, แยกแท็บคนมาสาย/ไม่สแกน และส่งสรุปแจ้งเตือนเข้า LINE OA หรืออีเมลหัวหน้ากลุ่มงานทุกเช้า 09:00 น.',
      pros: [
        'ลดงาน Manual รายวันเหลือแค่การอัปโหลด PDF ลงโฟลเดอร์เดียว',
        'เชื่อมกับแบบฟอร์ม Google Forms แจ้งลา/ไปราชการ เพื่อตัดยอดคนลาออกอัตโนมัติ',
        'บันทึกประวัติสะสมรายเดือนและรายปีงบประมาณได้ต่อเนื่อง',
      ],
    },
    {
      number: '03',
      title: 'สคริปต์ภายในองค์กร (Python + Power Automate / Microsoft 365)',
      audience: 'เหมาะสำหรับหน่วยงานที่ใช้ระบบ Microsoft 365 / Intranet ภายใน',
      howItWorks:
        'ใช้ Python (pdfplumber / PyMuPDF + pandas) รันเป็นบริการภายในหรือผ่าน Power Automate เมื่อมีไฟล์ PDF ใหม่ส่งเข้าอีเมล/SharePoint ระบบจะสร้างไฟล์สรุป Excel และแจ้งเตือนผ่าน Microsoft Teams อัตโนมัติ',
      pros: [
        'ทำงานในเครือข่าย Intranet 100% รองรับไฟล์ขนาดใหญ่หลายร้อยหน้า (สรุปรายเดือนทั้งกรม)',
        'สามารถคำนวณวันลาสะสม โควตาสาย และส่งออกหนังสือชี้แจง PDF รายบุคคลได้',
      ],
    },
    {
      number: '04',
      title: 'เชื่อมฐานข้อมูลเครื่องสแกนโดยตรง (Direct Database / BioTime API)',
      audience: 'เหมาะสำหรับการยกระดับระยะยาว เพื่อตัดขั้นตอนการส่งออก PDF',
      howItWorks:
        'แทนที่จะรอ Export ไฟล์ PDF จากเครื่องสแกน ให้ระบบดึง Log การสแกน (Check-in/Check-out) จากฐานข้อมูลเครื่องสแกน (SQL Server / MySQL / API) มาจับคู่กับทะเบียนเลขตำแหน่ง ก.พ.7 แบบเรียลไทม์',
      pros: [
        'หมดปัญหาฟอนต์ภาษาไทยเพี้ยนใน PDF และการตัดบรรทัดข้ามหน้าอย่างถาวร',
        'เห็นสถานะการมาทำงานแบบ Real-time และรองรับข้อมูลดิบทุกครั้งที่สแกน (ไม่ใช่แค่เวลาแรก/สุดท้าย)',
      ],
    },
  ];

  return (
    <div className="space-y-6">
      {/* Real findings from the user's attached files */}
      <section className="clay-card p-6">
        <div className="flex flex-col md:flex-row md:items-center md:justify-between gap-4 pb-5 border-b border-sky-100">
          <div>
            <h2 className="font-display text-base font-semibold text-[#143254]">
              จุดสำคัญที่ตรวจพบจากโครงสร้างไฟล์จริงของคุณ (ที่ระบบต้องรองรับ)
            </h2>
            <p className="text-xs text-[#486B94] mt-1">
              จากการวิเคราะห์ไฟล์ CSV ({summary.totalExcel} คน) และ PDF ({summary.totalPdf}{' '}
              คน) พบเงื่อนไขทางเทคนิค 5 ข้อที่ทำให้การ VLOOKUP ธรรมดาเกิดข้อผิดพลาด
            </p>
          </div>
          <button
            type="button"
            onClick={onGoToAudit}
            className="clay-btn-primary inline-flex items-center gap-1.5 px-4 py-2 text-xs font-medium whitespace-nowrap shrink-0"
          >
            <span>กลับไปดูตารางผลตรวจจริง</span>
            <ArrowRight className="w-3.5 h-3.5" />
          </button>
        </div>

        <div className="mt-5 grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4 text-xs">
          <div className="clay-ice-panel p-4 space-y-1.5">
            <div className="font-display font-semibold text-[#143254]">
              1. ฟอนต์ภาษาไทยใน PDF เข้ารหัสแบบเก่า (Crystal Reports)
            </div>
            <p className="text-[#486B94] leading-relaxed">
              เมื่อคัดลอกข้อความจาก PDF ตรงๆ สระและวรรณยุกต์จะเพี้ยน (เช่น <span className="font-mono">ขจรศั´กดิ์·Í</span>) แต่เลขรหัส 6 หลักสะอาด 100% ระบบนี้จึงใช้ <strong className="text-[#143254]">เลขตำแหน่งเป็นคีย์หลัก</strong> และเพิ่มตัวถอดรหัสฟอนต์ไทยเพื่อใช้เทียบชื่อสำรอง
            </p>
          </div>

          <div className="clay-ice-panel p-4 space-y-1.5">
            <div className="font-display font-semibold text-[#143254]">
              2. ข้อมูลถูกตัดแบ่งข้ามหน้า PDF ({crossPageFixedCount} รายการ)
            </div>
            <p className="text-[#486B94] leading-relaxed">
              บรรทัดสุดท้ายของหน้า 1, 3, 5, 7 มีเฉพาะรหัสและชื่อ ส่วนเวลาสแกนไปขึ้นต้นหน้าถัดไป ระบบอ่าน PDF ต้องจดจำรหัสพนักงานข้ามรอยต่อหน้าเพื่อไม่ให้เวลาหาย
            </p>
          </div>

          <div className="clay-ice-panel p-4 space-y-1.5">
            <div className="font-display font-semibold text-[#143254]">
              3. เลขตำแหน่งว่างหรือคลาดเคลื่อน ({summary.missingIdMatchedCount + summary.mismatchedIdCount} รายการ)
            </div>
            <p className="text-[#486B94] leading-relaxed">
              พบรายชื่อที่ช่องเลขตำแหน่งว่าง (เช่น วีณา มาลิกัน, พลอยดาลัด พรหมมะ) และรหัสไม่ตรงกัน (บุษกร ดวงเงิน Excel 321273 vs PDF 321276) จึงต้องมีขั้นตอนจับคู่ด้วยชื่อเป็นชั้นที่ 2
            </p>
          </div>

          <div className="clay-ice-panel p-4 space-y-1.5">
            <div className="font-display font-semibold text-[#143254]">
              4. สแกนเวลาเพียง 1 ครั้ง ({summary.incompleteScan} รายการ)
            </div>
            <p className="text-[#486B94] leading-relaxed">
              เครื่องสแกนนำเวลาเดียวไปวางในคอลัมน์ "เวลาแรก" แม้จะเป็นเวลาเย็น (เช่น 18:08, 16:39) ระบบจึงต้องแยกสถานะเป็น <strong className="text-[#143254]">สแกนไม่ครบ</strong> แทนที่จะตีความว่ามาสาย 9 ชั่วโมง
            </p>
          </div>

          <div className="clay-ice-panel p-4 space-y-1.5">
            <div className="font-display font-semibold text-[#143254]">
              5. รายชื่อส่วนต่างระหว่าง 2 ไฟล์ ({summary.pdfOnlyCount} คนเฉพาะใน PDF)
            </div>
            <p className="text-[#486B94] leading-relaxed">
              ระบบควรแสดงรายงานฝั่งตกหล่นทั้ง 2 ด้าน (มีใน Excel แต่ไม่พบใน PDF และมีใน PDF แต่ไม่มีใน Excel) เพื่อให้ทะเบียนบุคลากรเป็นปัจจุบันเสมอ
            </p>
          </div>

          <div className="clay-ice-panel p-4 space-y-1.5">
            <div className="font-display font-semibold text-[#143254]">
              6. การจัดการคำนำหน้าและการสะกดชื่อ
            </div>
            <p className="text-[#486B94] leading-relaxed">
              Excel มีคำนำหน้า (นาย/นางสาว/ว่าที่ร้อยโท) ส่วน PDF ไม่มีคำนำหน้า และมีคำสะกดต่างเล็กน้อย ระบบจึงตัดคำนำหน้าและวัดความคล้ายคลึงของชื่อก่อนจับคู่
            </p>
          </div>
        </div>
      </section>

      {/* 4 Architectural Options */}
      <section className="space-y-4">
        <div>
          <h2 className="font-display text-base font-semibold text-[#143254]">
            4 แนวทางการสร้างระบบดำเนินการที่เหมาะสมกับหน่วยงาน
          </h2>
          <p className="text-xs text-[#486B94] mt-0.5">
            เลือกเริ่มต้นจากแนวทางที่ 1 ได้ทันที และต่อยอดไปแนวทางที่ 2–4 ตามความพร้อมของระบบสารสนเทศในหน่วยงาน
          </p>
        </div>

        <div className="grid grid-cols-1 lg:grid-cols-2 gap-5">
          {architectures.map((item) => (
            <article
              key={item.number}
              className="clay-card p-5 flex flex-col justify-between gap-4"
            >
              <div>
                <div className="text-xs font-mono font-semibold text-[#1E6EE8]">
                  แนวทางที่ {item.number}
                </div>
                <h3 className="mt-1 font-display text-sm font-semibold text-[#143254]">
                  {item.title}
                </h3>
                <div className="mt-1 text-xs text-[#5B7FA8]">{item.audience}</div>
                <p className="mt-3 text-xs text-[#274B74] leading-relaxed">
                  {item.howItWorks}
                </p>
              </div>

              <ul className="pt-3 border-t border-sky-100 space-y-1.5 text-xs text-[#486B94]">
                {item.pros.map((pro) => (
                  <li key={pro} className="flex items-start gap-2">
                    <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0 mt-0.5" />
                    <span>{pro}</span>
                  </li>
                ))}
              </ul>
            </article>
          ))}
        </div>
      </section>
    </div>
  );
}
