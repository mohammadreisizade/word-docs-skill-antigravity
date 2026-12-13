#!/usr/bin/env node
/**
 * End-to-end example generating a bilingual Persian (RTL) + English (LTR)
 * Word (.docx) document and auditing it immediately with audit_docx.mjs.
 *
 * Usage: node examples/generate_sample_bilingual.mjs [output.docx]
 */
import fs from "node:fs";
import path from "node:path";
import { WordDocumentBuilder } from "../scripts/create_docx.mjs";
import { auditDocxBuffer } from "../scripts/audit_docx.mjs";

const outPath = process.argv[2] || "sample-bilingual-standard.docx";

const doc = new WordDocumentBuilder({
  title: "مشخصات فنی معماری سیستم و استانداردهای Word",
  subject: "مستند دوزبانه راست‌چین با استانداردهای ECMA-376 و WCAG 2.2",
  creator: "تیم مهندسی مستندات",
  keywords: "OOXML, RTL, Persian, BiDi, ECMA-376, WCAG",
  fontPreset: "b-nazanin",
  codeFont: "Consolas",
  bodySizePt: 11,
  persianDigits: true,
});

doc
  .addCoverPage({
    title: "مشخصات فنی معماری سیستم و استانداردهای Word",
    subtitle: "راهنمای عملی ترکیب متن فارسی و انگلیسی در فرمت OOXML (ECMA-376)",
    metadata: [
      { label: "نسخه سند", value: "۲.۰ (استاندارد اجرایی و دوزبانه)" },
      { label: "فونت معیار", value: "B Nazanin (متن فارسی) + Calibri (متن انگلیسی) + Consolas (کد)" },
      { label: "کد استاندارد", value: "ECMA-376 / WCAG 2.2 AA" },
    ],
    confidentiality: "سطح دسترسی: عمومی — نمونه مرجع اسکیل word-docx",
  })
  .addTableOfContents({ title: "فهرست مطالب", maxLevel: 2 })
  .addChapter("فصل ۱: مقدمه و چالش‌های متن ترکیبی (Mixed BiDi)", {
    subtitle: "اصول جداسازی runها، حفظ فونت، مسیرهای وب و علائم سجاوندی",
    pageBreakBefore: false,
  })
  .addParagraph(
    "**نکته کلیدی:** در مستندات فنی فارسی، هم‌جواری کلمات فارسی با عبارات انگلیسی مانند Microsoft Word 365، استاندارد ECMA-376، مسیرهایی نظیر /about و /api/events/ یا قالب `{Province}_{SubID}.jpg` و نام زبان‌هایی مثل C++ یا C# بدون جداسازی runها و تنظیم w:rFonts باعث برهم‌خوردن راست‌چینی و تغییر ناخواسته فونت می‌شود. آیا تفاوت این روش را با خروجی دستی دیده‌اید (T&M)؟"
  )
  .addParagraph(
    "Word برای شروع پاراگراف با یک نام انگلیسی مانند Python 3.12 نیازمند تگ `<w:bidi/>` در سطح پاراگراف و عدم استفاده از `<w:rtl/>` روی بخش‌های انگلیسی است."
  )
  .addCallout({
    title: "پیشنهاد کارشناسی ما (با ذکر دلیل): معماری دوزبانه ایزوله",
    variant: "recommendation",
    body: [
      "در متن فارسی، همیشه کاف (ک) و ی (ی) استاندارد ISIRI 9147 و نیم‌فاصله (می‌شود، کتاب‌ها) را حفظ کنید و بازه‌های عددی مثل 10-20 یا آدرس‌هایی نظیر https://example.com/v2 را در run مستقل LTR نگه دارید.",
      "استفاده از `<w:jc w:val=\"start\"/>` در تمام پاراگراف‌های RTL و لیست‌ها تضمین می‌کند تراز راست در Word هرگز معکوس نشود.",
    ],
  })
  .addHeading(2, "۱.۱. اصول حفظ فونت و جهت")
  .addBullet("**تنظیم هم‌زمان اسلات‌های فونت:** مقداردهی `w:ascii`، `w:hAnsi` و `w:cs` در `<w:rFonts>` و حذف تداخل‌های `*Theme`.")
  .addBullet("**همگام‌سازی اندازه و ضخامت:** تنظیم هم‌زمان `w:sz` با `w:szCs` و `w:b` با `w:bCs` برای یکنواختی خط.")
  .addBullet("**نگهداری کدهای درون‌خطی:** نمایش شناسه‌هایی مانند `audit_docx.mjs` با فونت Consolas بدون فعال‌سازی `<w:rtl/>`.")
  .addCheckboxItem("**گزینه ۱ (توصیه‌شده):** استفاده از پروفایل `B Nazanin` به‌عنوان فونت پیش‌فرض فارسی (با جفت‌سازی نوری 13pt).", { checked: true })
  .addCheckboxItem("**گزینه ۲:** استفاده از فونت یکدست مدرن `Vazirmatn` برای هر دو متن فارسی و انگلیسی.", { checked: false })
  .addChapter("فصل ۲: جداول استاندارد، بخش افقی (Landscape) و فرمول‌ها", { divider: true })
  .addTable({
    caption: "نگاشت تگ‌های OOXML در مستندات دوزبانه",
    description: "مقایسه سطح پاراگراف، run، جدول و بخش در WordprocessingML",
    tableStyle: "modern",
    colTypes: ["rtl", "code", "rtl"],
    colWidthsDxa: [2400, 3400, 3600],
    headers: ["بخش مستند", "تگ استاندارد XML", "کاربرد اصلی در راست‌چین"],
    rows: [
      ["پاراگراف فارسی", "<w:bidi/> + w:jc=\"start\"", "تنظیم جریان راست‌به‌چپ کل خط و علائم"],
      ["متن انگلیسی میانی", "w:lang=\"en-US\" (بدون w:rtl)", "جلوگیری از چرخش پرانتزها و تغییر فونت"],
      ["جدول راست‌چین", "<w:bidiVisual/> + <w:tblHeader/>", "چینش ستون اول از راست و تکرار سرستون"],
      ["صفحه‌بندی A4", "<w:pgSz w:w=\"11906\" w:h=\"16838\"/>", "تطابق با استاندارد بین‌المللی ISO 216"],
    ],
  })
  .addHeading(2, "۲.۱. جدول جامع عریض در بخش افقی خودکار (Landscape A4)")
  .addTable({
    caption: "نمونه جدول آکادمیک ۵ ستونه با تغییر جهت خودکار به Landscape",
    description: "نمایش تغییر خودکار صفحه به Landscape برای جلوگیری از شکستن کلمات سرستون، به‌همراه ردیف جمع کل و هم‌ترازی عددی",
    tableStyle: "academic",
    landscape: "auto",
    colTypes: ["center", "rtl", "code", "number", "center"],
    colWidthsDxa: [900, 4200, 3600, 2600, 2900],
    headers: ["کد", "ماژول سیستم", "شناسه فنی", "حجم (KB)", "وضعیت"],
    rows: [
      ["۱", "پردازشگر متن راست‌چین و تجزیه‌گر BiDi", "bidi_text.mjs", "14.20", "تایید"],
      ["۲", "سازنده بسته OOXML و بخش‌های Landscape", "create_docx.mjs", "38.50", "تایید"],
      ["۳", "ممیز استانداردهای جدول، فونت و دسترسی‌پذیری", "audit_docx.mjs", "26.10", "تایید"],
    ],
    totalRow: ["—", "مجموع حجم اسکریپت‌های هسته", "3 modules", "78.80", "فعال"],
  })
  .addHeading(2, "۲.۲. فرمول محاسباتی و بلوک کد چپ‌چین (Pure LTR)")
  .addParagraph("فرمول و بلوک کد زیر بدون `<w:bidi/>` ساخته شده‌اند تا پرانتزها و علامت‌ها جابه‌جا نشوند:")
  .addFormulaBlock("Savings = max(0, Baseline_adj - ActualConsumption)")
  .addCodeBlock(
    'node scripts/patch_docx_rtl.mjs input.docx output.docx --cs-font "B Nazanin" --a4\n' +
    "node scripts/audit_docx.mjs output.docx --strict"
  )
  .addHeading(2, "۲.۳. چک‌لیست دسترس‌پذیری (WCAG 2.2)")
  .addNumbered("ثبت متادیتای کامل شامل Title و Creator در `docProps/core.xml` و صفحه جلد مجزا.")
  .addNumbered("رعایت سلسله‌مراتب سرفصل‌ها (Heading 1 تا Heading 3) با `outlineLvl` و بوکمارک‌های `PAGEREF` در فهرست مطالب.")
  .addNumbered("حفظ سطر عنوان جدول با `tblHeader`، جلوگیری از شکست سطر با `cantSplit` و استفاده از بخش Landscape برای جداول عریض.");

const buf = doc.buildBuffer();
fs.mkdirSync(path.dirname(path.resolve(outPath)), { recursive: true });
fs.writeFileSync(outPath, buf);

const report = auditDocxBuffer(buf);
console.log(`Generated: ${outPath} (${buf.length} bytes)`);
console.log(`Audit -> ok=${report.ok}, errors=${report.errors.length}, warnings=${report.warnings.length}`);
if (!report.ok || report.warnings.length > 0) {
  console.log(JSON.stringify(report, null, 2));
  if (!report.ok) process.exit(1);
}
