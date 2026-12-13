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
  asciiFont: "Calibri",
  csFont: "Vazirmatn",
  codeFont: "Consolas",
  bodySizePt: 11,
  persianDigits: true,
});

doc
  .addTitle(
    "مشخصات فنی معماری سیستم و استانداردهای Word",
    "راهنمای عملی ترکیب متن فارسی و انگلیسی در فرمت OOXML (ECMA-376)"
  )
  .addHeading(1, "۱. مقدمه و چالش‌های متن ترکیبی (Mixed BiDi)")
  .addParagraph(
    "در مستندات فنی فارسی، هم‌جواری کلمات فارسی با عبارات انگلیسی مانند Microsoft Word 365، استاندارد ECMA-376، و نام زبان‌هایی مثل C++ یا C# بدون جداسازی runها و تنظیم w:rFonts باعث برهم‌خوردن راست‌چینی و تغییر ناخواسته فونت می‌شود."
  )
  .addParagraph(
    "Word برای شروع پاراگراف با یک نام انگلیسی مانند Python 3.12 نیازمند تگ <w:bidi/> در سطح پاراگراف و عدم استفاده از <w:rtl/> روی بخش‌های انگلیسی است."
  )
  .addQuote(
    "نکته کلیدی: در متن فارسی، همیشه کاف (ک) و ی (ی) استاندارد ISIRI 9147 و نیم‌فاصله (می‌شود، کتاب‌ها) را حفظ کنید و بازه‌های عددی مثل 10-20 یا آدرس‌هایی نظیر https://example.com/v2 را در run مستقل LTR نگه دارید."
  )
  .addHeading(2, "۱.۱. اصول حفظ فونت و جهت")
  .addBullet("تنظیم هم‌زمان w:ascii، w:hAnsi و w:cs در <w:rFonts> و حذف تداخل‌های *Theme.")
  .addBullet("همگام‌سازی اندازه و ضخامت فونت (w:sz با w:szCs و w:b با w:bCs) برای یکنواختی خط.")
  .addBullet("نگهداری کدهای درون‌خطی مانند `audit_docx.mjs` با فونت Consolas بدون فعال‌سازی <w:rtl/>.")
  .addHeading(1, "۲. جدول مقایسه ویژگی‌های استاندارد OOXML")
  .addTable({
    caption: "نگاشت تگ‌های OOXML در مستندات دوزبانه",
    description: "مقایسه سطح پاراگراف، run، جدول و بخش در WordprocessingML",
    tableStyle: "modern",
    colTypes: ["rtl", "code", "rtl"],
    colWidthsDxa: [2400, 3400, 3600],
    headers: ["بخش مستند", "تگ استاندارد XML", "کاربرد اصلی در راست‌چین"],
    rows: [
      ["پاراگراف فارسی", "<w:bidi/> + w:jc=\"right\"", "تنظیم جریان راست‌به‌چپ کل خط و علائم"],
      ["متن انگلیسی میانی", "w:lang=\"en-US\" (بدون w:rtl)", "جلوگیری از چرخش پرانتزها و تغییر فونت"],
      ["جدول راست‌چین", "<w:bidiVisual/> + <w:tblHeader/>", "چینش ستون اول از راست و تکرار سرستون"],
      ["صفحه‌بندی A4", "<w:pgSz w:w=\"11906\" w:h=\"16838\"/>", "تطابق با استاندارد بین‌المللی ISO 216"],
    ],
  })
  .addTable({
    caption: "نمونه جدول آکادمیک با ستون‌های عددی، کد و وضعیت",
    description: "نمایش خطوط افقی Booktabs، ردیف جمع کل، شماره‌گذاری خودکار SEQ و هم‌ترازی عددی",
    tableStyle: "academic",
    colTypes: ["center", "rtl", "code", "number", "center"],
    colWidthsDxa: [900, 3100, 2300, 1700, 1400],
    headers: ["ردیف", "ماژول سیستم", "شناسه فنی", "حجم (KB)", "وضعیت"],
    rows: [
      ["۱", "پردازشگر متن راست‌چین", "bidi_text.mjs", "11.09", "تایید"],
      ["۲", "سازنده بسته OOXML", "create_docx.mjs", "32.40", "تایید"],
      ["۳", "ممیز استانداردها", "audit_docx.mjs", "24.10", "تایید"],
    ],
    totalRow: ["—", "مجموع حجم اسکریپت‌ها", "3 modules", "67.59", "فعال"],
  })
  .addHeading(2, "۲.۱. نمونه بلوک کد چپ‌چین (Pure LTR)")
  .addParagraph("بلوک زیر بدون <w:bidi/> و با تراز چپ ساخته شده است تا دستورها جابه‌جا نشوند:")
  .addCodeBlock(
    'node scripts/patch_docx_rtl.mjs input.docx output.docx --cs-font "Vazirmatn" --a4\n' +
    "node scripts/audit_docx.mjs output.docx"
  )
  .addHeading(2, "۲.۲. چک‌لیست دسترس‌پذیری (WCAG 2.2)")
  .addNumbered("ثبت متادیتای کامل شامل Title و Creator در docProps/core.xml.")
  .addNumbered("رعایت سلسله‌مراتب سرفصل‌ها (Heading 1 تا Heading 3) با outlineLvl بدون پرش سطح.")
  .addNumbered("حفظ سطر عنوان جدول با tblHeader و جلوگیری از شکست سطر با cantSplit.");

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
