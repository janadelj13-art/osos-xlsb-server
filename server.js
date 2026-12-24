/*!
 * OSOS XLSB Server Converter
 * --------------------------
 * سيرفر بسيط بيستقبل ملف إكسل/CSV/TXT ويرجّعه محوّل لصيغة XLSB.
 *
 * مبادئ الخصوصية المتبعة هنا (مهم تفهمها قبل ما تنشره):
 * - الملف بيتعالج بالكامل في الذاكرة (RAM) فقط — مفيش أي كتابة على القرص.
 * - مفيش أي console.log لمحتوى الملف أو حتى اسمه.
 * - بعد إرسال الرد، النسخة اللي في الذاكرة بتتمسح تلقائيًا (garbage collection)
 *   لأننا مش محتفظين بأي reference ليها في أي متغيّر عام.
 * - السيرفر بياخد الملف "مؤقتًا" بس وقت الطلب نفسه، ومفيش تخزين دائم أو قاعدة بيانات.
 *
 * لازم تعرف: ده معناه إن بيانات الملف بتعدي فعليًا على السيرفر ده (اللي هو
 * حسابك انت على المنصة اللي هتختارها)، حتى لو مش بيتحفظ. لو عايز خصوصية
 * كاملة بدون أي استثناء، سيب التحويل يحصل محليًا فقط (زي ما كان قبل كده)
 * ومتحطش رابط سيرفر في الواجهة.
 */

const express = require("express");
const multer = require("multer");
const XLSX = require("xlsx");
const cors = require("cors");
const path = require("path");
const { extractText, getDocumentProxy, renderPageAsImage, createIsomorphicCanvasFactory } = require("unpdf");
const { createCanvas } = require("@napi-rs/canvas");
const { createWorker } = require("tesseract.js");

const app = express();

// تحديد مين مسموح له يستخدم السيرفر (حط دومين موقعك هنا بدل * لو حابب تقفلها أكتر)
app.use(cors({ origin: "*" }));
app.use("/api/vin/read", express.json({ limit: "8mb" }));     // صورة الشاصي (base64) أكبر من 1 ميجا أحيانًا
app.use("/api/plates/read", express.json({ limit: "8mb" }));  // صورة جدول اللوحات
app.use("/api/pull/send", express.json({ limit: "12mb" }));   // سحب مباشر: 5 صور
app.use("/api/reports/ref-memory", express.json({ limit: "4mb" }));   // لوحات الإحالة + التشيك (20 ألف في الطلب)
app.use(express.json({ limit: "1mb" })); // لازمة عشان endpoint استخراج أرقام اللوحات (بياخد JSON مش ملف)

// نخزن الملف في الذاكرة مباشرة، مش على القرص أبدًا.
const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 120 * 1024 * 1024 } // سقف أمان 120 ميجا للملف الواحد
});

app.get("/", (req, res) => {
  res.send("OSOS XLSB converter server is running.");
});

/* =================================================================
 * استخراج أرقام اللوحات من شهادات الـ PDF (بدل ما يحصل ده في المتصفح)
 * -----------------------------------------------------------------
 * الفكرة: الموبايل بيبعتلنا هنا بس IDs بتاعة الملفات، إحنا بنجيب كل PDF
 * من نفس رابط التنزيل الموجود أصلًا في Worker الشهادات (osos-certificates)
 * وبعدين نستخرج النص ونلاقي فيه رقم اللوحة، ونرجّع النتيجة الجاهزة.
 *
 * مهم: الـ Worker مقفول ومحتاج إثبات دخول Firebase، فالموقع بيبعت التوكن في
 * هيدر Authorization وإحنا بنمرره زي ما هو للـ Worker عند تنزيل كل PDF.
 * ================================================================= */

const CERT_DOWNLOAD_BASE = "https://osos-certificates.ososapp.workers.dev";
// الشهادات الخاصة: سيرفر منفصل وإيميل منفصل -- بيستخدم بس لما الطلب يقول src:"private"
const PRIVATE_CERT_DOWNLOAD_BASE = "https://osos-private-certs.ososapp.workers.dev";
const CERT_RESOLVE_MAX_IDS = 20; // سقف أمان لعدد الملفات في الطلب الواحد (كان 30 — قللناه)
const CERT_RESOLVE_CONCURRENCY = 3; // كام ملف بيتفتح بالتوازي جوه نفس الطلب (كان 6 — قللناه عشان Render Free)

// فاصل مسموح بين حروف اللوحة أو بينها وبين الأرقام: مسافة أو شرطة (كان بس مسافة قبل كده)
const SEP = "[\\s\\-]*";

// نفس ترتيب الأنماط اللي كانت شغالة في المتصفح، منقولة هنا بالظبط عشان النتيجة متطابقة
// (دي طريقة احتياطية، بتتفتش لو الطريقة الأدق اللي تحت (بالعنوان) مالقتش حاجة)
const CERT_PLATE_PATTERNS = [
  // العربي: {2,4} مش {3} بالظبط — مرونة لضوضاء الـOCR (حرف زيادة أو ناقص)
  { re: new RegExp("(?<![\\u0621-\\u064A])((?:[\\u0621-\\u064A]" + SEP + "){2,4})(?![\\u0621-\\u064A])" + SEP + "(?:^|[^\\d])(\\d{4})(?!\\d)"), lettersFirst: true },
  { re: new RegExp("(?:^|[^\\d])(\\d{4})(?!\\d)" + SEP + "((?:[\\u0621-\\u064A]" + SEP + "){2,4})(?![\\u0621-\\u064A])"), lettersFirst: false },
  // الإنجليزي: فاضل {3} بالظبط لأنه من نص حقيقي مش OCR، دقيق أصلًا
  { re: new RegExp("(?:^|[^\\d])(\\d{4})(?!\\d)" + SEP + "((?:[A-Za-z]" + SEP + "){3})(?![A-Za-z])"), lettersFirst: false },
  { re: new RegExp("(?:^|[^A-Za-z])((?:[A-Za-z]" + SEP + "){3})(?![A-Za-z])" + SEP + "(?:^|[^\\d])(\\d{4})(?!\\d)"), lettersFirst: true }
];

// الطريقة الأدق: نلاقي عنوان الحقل نفسه ("رقم اللوحة باللغة العربية:" أو الإنجليزية)
// ونفتش بس في الجزء اللي بعده مباشرة — عشان منتأثرش بأي نص تاني في الشهادة
const AR_PLATE_LABEL = /رقم\s*اللوحة\s*باللغة\s*العربية\s*:?/;
const EN_PLATE_LABEL = /رقم\s*اللوحة\s*باللغة\s*الإنجليزية\s*:?/;
const LABEL_WINDOW = 60; // عدد الحروف اللي بنفتش فيها بعد العنوان مباشرة

function grabPlateAfterLabel(text, labelRe, letterClass, stopRe) {
  const m = text.match(labelRe);
  if (!m) return null;
  const start = m.index + m[0].length;
  let end = start + LABEL_WINDOW;
  // مهم: لو الحقل ده فاضي (مفيش رقم لوحة عربي مثلاً)، النص هيروح على طول لعنوان الحقل
  // اللي بعده (زي "رقم اللوحة باللغة الإنجليزية:") — لازم نوقف قبله عشان منلخبطش
  // ونفتكر إن كلمة "رقم" بتاعت العنوان التاني هي حروف اللوحة بالغلط
  if (stopRe) {
    const stopM = text.slice(start, end).match(stopRe);
    if (stopM) end = start + stopM.index;
  }
  const windowText = text.slice(start, end);
  // {2,4} مش {3} بالظبط — عشان الـOCR أحيانًا بيقرا حرف زيادة أو ناقص غلط، فمرونة بسيطة
  // في عدد الحروف بتخلينا نمسك اللوحة برضه بدل ما نرفضها تمامًا لمجرد فرق حرف واحد
  const lettersRe = new RegExp("(?:[" + letterClass + "]" + SEP + "){2,4}(?![" + letterClass + "])");
  const lettersMatch = windowText.match(lettersRe);
  const digitsMatch = windowText.match(/(\d{4})(?!\d)/);
  if (!lettersMatch || !digitsMatch) return null;
  const letters = lettersMatch[0].replace(/[\s\-]+/g, "");
  return letters + " " + digitsMatch[1];
}

// الحقل الإنجليزي: ساعات بيبقى مكتوب فيه "None" (مفيش لوحة إنجليزي) — ده مش لوحة، ولازم نتجاهله
// ونرجع للعربي. كمان مبنمسكش حروف وأرقام من الحقل اللي بعده (زي رقم الهيكل VIN) لأن الحروف والأرقام
// لازم يكونوا ملزوقين في بعض (3 حروف إنجليزي + 4 أرقام، بأي ترتيب).
const EN_FIELD_STOP = /رقم\s*الهيكل|لون\s*المركبة|نوع\s*المركبة|المصنع/;
function grabEnglishPlateAfterLabel(text) {
  const m = text.match(EN_PLATE_LABEL);
  if (!m) return null;
  const start = m.index + m[0].length;
  let win = text.slice(start, start + LABEL_WINDOW);
  const stopM = win.match(EN_FIELD_STOP);
  if (stopM) win = win.slice(0, stopM.index);
  win = win.replace(/\b(?:none|null|nil|n\/a)\b/gi, " ");
  const L3 = "((?:[A-Za-z][\\s\\-]*){3})(?![A-Za-z])";
  let r = win.match(new RegExp("(?<!\\d)(\\d{4})(?!\\d)[\\s\\-]*(?<![A-Za-z])" + L3));
  if (r) return r[2].replace(/[\s\-]+/g, "") + " " + r[1];
  r = win.match(new RegExp("(?<![A-Za-z])" + L3 + "[\\s\\-]*(?<!\\d)(\\d{4})(?!\\d)"));
  if (r) return r[1].replace(/[\s\-]+/g, "") + " " + r[2];
  return null;
}

// 20/12: شهادات قالب جديد (سجل 17-12 / REPO-290) — الفونت العربي مشفّر بترميز تاني
// فعنوان الحقل نفسه بيطلع رموز، والطرق اللي بتدوّر على العنوان بتفشل. لكن رقم اللوحة
// الإنجليزي بيطلع نص إنجليزي سليم بالشكل "4051-RHR" (٣-٤ أرقام - ٣ حروف). بندوّر عليه
// في كل النص: لازم يكون لوحة واحدة واضحة بس، والحروف الـ٣ كلها من جدول اللوح السعودية،
// عشان منمسكش رقم هيكل (١٧ خانة) أو سجل تجاري (أرقام بس) أو تاريخ بالغلط. حل أخير قبل الـOCR.
function grabEnglishPlateLoose(text) {
  const re = /(?<![A-Za-z0-9])(?:(\d{3,4})\s*-\s*([A-Za-z]{3})|([A-Za-z]{3})\s*-\s*(\d{3,4}))(?![A-Za-z0-9])/g;
  const seen = new Set();
  let m;
  while ((m = re.exec(String(text || "")))) {
    const digits = m[1] || m[4];
    const letters = (m[2] || m[3]).toUpperCase();
    if (![...letters].every((c) => EN_TO_AR_PLATE[c])) continue;
    seen.add(letters + " " + digits);
  }
  return seen.size === 1 ? [...seen][0] : null;
}

// شهادات "توثيق" (ARN / مستخرج السند التنفيذي): العنوان "رقم اللوحة:" والقيمة حروف منفصلة
// بمسافات + من 1 لـ 4 أرقام، زي "أ ط ط 1637". مكتبة قراءة الـPDF أحيانًا بتطلّع كلمات العنوان
// بالمقلوب ("أ ط ط 1637 :اللوحة رقم")، فبنجرب الشكلين. الحروف لازم تكون منفصلة (حرف حرف)
// عشان منمسكش كلمة عادية من الشهادة بالغلط.
const TW_LETTERS = "(?<![\\u0621-\\u064A])([\\u0621-\\u064A](?:[ \\t]+[\\u0621-\\u064A]){1,3})(?![\\u0621-\\u064A])";
const TW_DIGITS = "(\\d{1,4})";
const TAWTHEEQ_PATTERNS = [
  { re: new RegExp(TW_LETTERS + "[ \\t]+" + TW_DIGITS + "\\s*:\\s*اللوحة\\s+رقم"), l: 1, d: 2 },
  { re: new RegExp("(?<!\\d)" + TW_DIGITS + "[ \\t]+" + TW_LETTERS + "\\s*:\\s*اللوحة\\s+رقم"), l: 2, d: 1 },
  { re: new RegExp("رقم\\s+اللوحة\\s*:[ \\t]*" + TW_LETTERS + "[ \\t]+" + TW_DIGITS + "(?!\\d)"), l: 1, d: 2 },
  { re: new RegExp("رقم\\s+اللوحة\\s*:[ \\t]*" + TW_DIGITS + "[ \\t]+" + TW_LETTERS), l: 2, d: 1 },
];
function extractTawtheeqPlate(text) {
  for (const p of TAWTHEEQ_PATTERNS) {
    const m = text.match(p.re);
    if (m) return m[p.l].replace(/\s+/g, "") + " " + m[p.d];
  }
  return null;
}

function extractPlateFromText(text) {
  // 1) جرب العنوان العربي الصريح (ولازم نوقف قبل عنوان الإنجليزي لو الحقل العربي فاضي)
  const ar = grabPlateAfterLabel(text, AR_PLATE_LABEL, "\\u0621-\\u064A", EN_PLATE_LABEL);
  if (ar) return ar;
  // 2) لو مفيش، جرب العنوان الإنجليزي الصريح (بيتجاهل "None" وأي قيمة فاضية، ولازم الحروف والأرقام يكونوا ملزوقين في بعض)
  const en = grabEnglishPlateAfterLabel(text);
  if (en) return en;
  // 2.5) شهادات توثيق (ARN): "رقم اللوحة:" من غير "باللغة العربية"
  const tw = extractTawtheeqPlate(text);
  if (tw) return tw;
  // 3) أخيرًا، الطريقة القديمة (فحص النص كله بدون الاعتماد على العنوان)
  for (let i = 0; i < CERT_PLATE_PATTERNS.length; i++) {
    const { re, lettersFirst } = CERT_PLATE_PATTERNS[i];
    const m = text.match(re);
    if (!m) continue;
    const letters = (lettersFirst ? m[1] : m[2]).replace(/[\s\-]+/g, "");
    const digits = lettersFirst ? m[2] : m[1];
    if (digits && letters) return letters + " " + digits;
  }
  return null;
}

/* =================================================================
 * شهادات سجل (REPO/CRN): قراءة اللوحة من مكان الحقل في الصفحة مباشرة
 * -----------------------------------------------------------------
 * الحروف العربي في شهادات سجل متخزنة كأرقام "شكل الحرف" (glyph) في خط
 * Microsoft Sans Serif من غير جدول تحويل لحروف، فالنص بيطلع رموز غريبة.
 * أرقام الأشكال دي ثابتة في الخط (اتأكدنا منها من cmap الخط المدمج في الشهادات
 * نفسها)، فبنحولها لحروف عربي بجدول ثابت — من غير OCR ومن غير تخمين.
 * وبنمسك قيمة الحقل من السطر بتاع عنوانه ("رقم اللوحة باللغة العربية/الإنجليزية")
 * فالمسافات بين الحروف أو بين الأرقام (زي "3 4 2 0 U N R") مش بتفرق.
 * ================================================================= */
const SIJIL_GID_AR = {"787":"ا","788":"أ","789":"آ","790":"إ","791":"ب","792":"ت","793":"ث","794":"ج","796":"ح","797":"ح","798":"خ","799":"خ","800":"س","801":"ش","802":"ص","813":"ض","814":"ع","815":"ع","816":"ع","817":"غ","818":"غ","819":"غ","820":"ف","821":"ف","823":"ق","824":"ق","825":"ك","826":"ل","827":"م","828":"ن","829":"ه","830":"ه","831":"ه","832":"ي","833":"ي","834":"ة","835":"ى","836":"ي","837":"ئ","838":"لا","839":"لا","843":"لأ","844":"لأ","845":"لآ","848":"لآ","851":"ء","852":"آ","853":"أ","854":"ؤ","855":"إ","857":"ا","858":"ب","859":"ة","860":"ت","863":"ح","865":"د","866":"ذ","867":"ر","868":"ز","869":"س","870":"ش","871":"ص","872":"ض","873":"ط","874":"ظ","875":"ع","877":"ـ","878":"ف","879":"ق","880":"ك","881":"ل","882":"م","883":"ن","884":"ه","885":"و","886":"ى","887":"ي","896":"لإ","897":"لإ","903":"ى","1022":"ل","1035":"ي","2694":"الله","2695":"رال","3035":"ر","3036":"ز","3050":"ت","3051":"ث","3052":"ي","3162":"محمد","3163":"صلىاللهعليهوسلم","3165":"جلجلاله"};
// الحروف اللي بتيجي في اللوح السعودية بس (شكل الحرف المنفصل في الخط)
const SIJIL_PLATE_GID = { 857: "ا", 858: "ب", 863: "ح", 865: "د", 867: "ر", 869: "س", 871: "ص", 873: "ط", 875: "ع", 879: "ق", 880: "ك", 881: "ل", 882: "م", 883: "ن", 884: "ه", 885: "و", 886: "ى" };
const SIJIL_PLATE_LETTERS = new Set("ابحدرسصطعقكلمنهوىي".split(""));
// تحويل حروف اللوحة الإنجليزي للعربي (جدول اللوح السعودية الرسمي)
const EN_TO_AR_PLATE = { A: "ا", B: "ب", J: "ح", D: "د", R: "ر", S: "س", X: "ص", T: "ط", E: "ع", G: "ق", K: "ك", L: "ل", Z: "م", N: "ن", H: "ه", U: "و", V: "ي" };
function englishPlateToArabic(plate) {
  const m = String(plate || "").trim().match(/^([A-Za-z]{3})\s*(\d{1,4})$/);
  if (!m) return plate;
  const letters = m[1].toUpperCase().split("");
  if (!letters.every((c) => EN_TO_AR_PLATE[c])) return plate; // حرف مش في جدول اللوح السعودية: نسيبها زي ما هي
  // الحروف الإنجليزي بتتقري من الشمال لليمين والعربي من اليمين للشمال، وكل حرف عربي فوق اللي يقابله
  // في اللوحة → الترتيب العربي = عكس الإنجليزي (اتأكدنا: "V N R" في نفس الشهادة عربيها "ر ن ي")
  return letters.reverse().map((c) => EN_TO_AR_PLATE[c]).join("") + " " + m[2];
}
// نص العنصر (بالترتيب المرئي من الشمال لليمين) → نص عربي مقروء (من اليمين للشمال)
function sijilDecodeLabel(str) {
  const out = [];
  for (const ch of String(str || "")) {
    const cp = ch.codePointAt(0);
    if (cp < 128) { if (ch !== " " && ch !== ":") out.push(ch); continue; }
    out.push(SIJIL_GID_AR[cp] || "?");
  }
  return out.reverse().join("");
}
async function plateFromSijilItems(pdf, want) {
  const page = await pdf.getPage(1);
  const content = await page.getTextContent();
  const items = content.items.filter((it) => it.str && it.str.trim());
  let arLabel = null, enLabel = null;
  for (const it of items) {
    const t = sijilDecodeLabel(it.str);
    if (!/اللوحةباللغة/.test(t)) continue;
    if (/العربية/.test(t)) arLabel = it;
    else if (/نجليزية/.test(t)) enLabel = it;
  }
  // قيمة الحقل = العناصر اللي على نفس السطر وعلى شمال العنوان (لحد العنوان اللي قبله في نفس السطر)
  function valueOf(label) {
    if (!label) return null;
    const ly = label.transform[5], lx = label.transform[4];
    const row = items.filter((it) => it !== label && Math.abs(it.transform[5] - ly) < 3 && it.transform[4] < lx)
      .sort((a, b) => a.transform[4] - b.transform[4]);
    // نوقف عند أي عنوان تاني على نفس السطر (بيخلص بـ ":")
    let start = 0;
    row.forEach((it, i) => { if (/:\s*$/.test(it.str) || /^\s*:/.test(it.str)) start = i + 1; });
    return row.slice(start).map((it) => it.str).join(" ");
  }
  // الإنجليزي الأول (بأي مسافات) → نحوله عربي
  const enVal = want === "ar" ? null : valueOf(enLabel);
  if (enVal) {
    const v = enVal.replace(/[\s\-]+/g, "").toUpperCase();
    let m = v.match(/^([A-Z]{3})(\d{1,4})$/);
    if (m) return englishPlateToArabic(m[1] + " " + m[2]);
    m = v.match(/^(\d{1,4})([A-Z]{3})$/);
    if (m) return englishPlateToArabic(m[2] + " " + m[1]);
  }
  if (want === "en") return null;
  // بعده العربي: أرقام + أشكال حروف (بالترتيب المرئي، فبنقلب الحروف عشان تبقى من اليمين)
  const arVal = valueOf(arLabel);
  if (arVal) {
    const digits = (arVal.match(/\d/g) || []).join("");
    const letters = [];
    let bad = false;
    for (const ch of arVal) {
      const cp = ch.codePointAt(0);
      if (cp < 128) { if (!/[\d\s\-]/.test(ch)) bad = true; continue; }
      // أي شكل حرف في الخط (من جدول الخط) طالما هو حرف لوح سعودي -- زي الياء ي (887) اللي ماكانتش في الجدول الصغير
      let lt = SIJIL_PLATE_GID[cp] || SIJIL_GID_AR[cp];
      if (lt === "أ" || lt === "إ" || lt === "آ") lt = "ا";
      if (lt && SIJIL_PLATE_LETTERS.has(lt)) letters.push(lt); else bad = true;
    }
    if (!bad && letters.length === 3 && digits.length >= 1 && digits.length <= 4) return letters.reverse().join("") + " " + digits;
  }
  return null;
}

/* =================================================================
 * OCR للعربي (حل أخير، بس للشهادات اللي فشل معاها استخراج النص العادي)
 * -----------------------------------------------------------------
 * المشكلة: الفونت العربي في الشهادات دي بيتحول لرموز عشوائية لما نحاول
 * نقرأه كنص من جوه الـ PDF (مش مشكلة ترتيب أو مسافات، المشكلة في الفونت
 * نفسه). الحل الوحيد الشغال: نحوّل الصفحة لصورة، ونشغّل عليها "قراءة
 * ضوئية" (OCR) بالعربي — تمامًا زي ما العين البشرية بتقرا صورة.
 *
 * ده أبطأ بكتير من قراءة النص، فبنستخدمه كملاذ أخير بس، لما كل الطرق
 * التانية (العنوان الصريح + الأنماط القديمة) تفشل تمامًا.
 * ================================================================= */

const OCR_LANG_PATH = path.join(__dirname, "node_modules", "@tesseract.js-data", "ara", "4.0.0_best_int");
const OCR_RENDER_SCALE = 8; // دقة عالية — مضمونة سريعة دلوقتي لأننا بنقص المنطقة المطلوبة بس غالبًا
const OCR_TIMEOUT_MS = 30000; // 30 ثانية — كافية جدًا (بالتجربة الفعلية بياخد ثانية-اتنين بس)

let ocrWorkerPromise = null;
function getOcrWorker() {
  if (!ocrWorkerPromise) {
    ocrWorkerPromise = createWorker("ara", 1, {
      langPath: OCR_LANG_PATH,
      gzip: true,
      cacheMethod: "none"
    });
  }
  return ocrWorkerPromise;
}

// طابور بسيط بيضمن إن ملف واحد بس بيتعمل له OCR في نفس اللحظة — عشان
// الاستخدام الكتير للمعالج (CPU) في نفس الوقت ممكن يوقع سيرفر Render الضعيف
let ocrQueueTail = Promise.resolve();
function runInOcrQueue(fn) {
  const run = ocrQueueTail.then(fn, fn);
  ocrQueueTail = run.catch(() => {}); // فشل ملف واحد متوقفش اللي بعده
  return run;
}

// نلاقي مكان سطر رقم اللوحة العربي من غير ما نحتاج نقرا الحروف المشوهة خالص:
// بندور على "عنصر نص" شكله رقم من 4 خانات ومعاه كام رمز مش إنجليزي بعده مباشرة
// (ده بالظبط شكل سطر اللوحة العربي زي ما بيطلع من استخراج النص العادي، حتى لو
// الحروف نفسها مش مفهومة) — واستخدام موقعه (y) عشان نعرف نقص الصورة عليه بس.
function findArabicPlateAnchor(items) {
  for (const it of items) {
    const s = it.str || "";
    const m = s.match(/^(\d{4})\s+(.+)$/);
    if (!m) continue;
    if (/[A-Za-z]/.test(m[2])) continue; // ده سطر إنجليزي (زي "9496 A J S")، مش اللي محتاجينه
    if (m[2].replace(/\s+/g, "").length > 10) continue; // طويل قوي، مش شكل 3-4 حروف لوحة
    return it;
  }
  return null;
}

async function ocrArabicPlate(pdf, debugId) {
  return runInOcrQueue(async () => {
    const t0 = Date.now();
    console.log("[ocr] id=" + debugId + " step=start");
    const worker = await getOcrWorker();

    const page = await pdf.getPage(1);
    const viewport1x = page.getViewport({ scale: 1.0 });
    const content = await page.getTextContent();
    const anchor = findArabicPlateAnchor(content.items);

    const scale = OCR_RENDER_SCALE;
    let targetBuffer;

    if (anchor) {
      // مهم لاستهلاك الذاكرة على السيرفر: بدل ما نرسم الصفحة A4 كاملة بدقة عالية
      // (ممكن توصل لأكتر من 100 ميجا في الذاكرة للصفحة الواحدة) وبعدين نقص منها،
      // بنرسم على كانفاس صغير بحجم السطر المطلوب بس من الأول (كذا ميجا بالكتير)
      // — بنزيح نقطة الرسم لفوق (translate) عشان السطر اللي عايزينه يظهر جوه
      // حدود الكانفاس الصغير، وأي حاجة برة الحدود دي متترسمش أصلًا (متتاخدش
      // مساحة في الذاكرة).
      const fontSize = anchor.transform[0];
      const yBaseline = anchor.transform[5];
      const yTopPdf = yBaseline + fontSize * 1.6; // هامش فوق السطر (يغطي الهمزة وعلامات التشكيل)
      const yBottomPdf = yBaseline - fontSize * 0.8; // هامش تحت السطر
      const viewport = page.getViewport({ scale });
      // لازم نعمل الخطوة دي مرة واحدة قبل أي رسم يدوي بتاعنا إحنا (مش عن طريق
      // دوال unpdf الجاهزة) — بتظبط شوية أوامر لازمة لمكتبة الرسم تشتغل في Node
      await createIsomorphicCanvasFactory(() => import("@napi-rs/canvas"));
      const cropTopPx = Math.max(0, Math.round((viewport1x.height - yTopPdf) * scale));
      const cropBottomPx = Math.min(viewport.height, Math.round((viewport1x.height - yBottomPdf) * scale));
      const cropHeightPx = Math.max(8, cropBottomPx - cropTopPx);

      const canvas = createCanvas(Math.ceil(viewport.width), Math.ceil(cropHeightPx));
      const ctx = canvas.getContext("2d");
      ctx.translate(0, -cropTopPx);
      await page.render({ canvas, canvasContext: ctx, viewport }).promise;
      targetBuffer = canvas.toBuffer("image/png");
    } else {
      // لو ملقيناش مكان السطر بدقة (تصميم شهادة مختلف مثلًا)، منحاولش نصور الصفحة
      // كاملة كحل بديل — ده كان بيسبب مشكلة خطيرة: قراءة صورة الصفحة كاملة بالـOCR
      // أحيانًا بتاخد وقت طويل جدًا (شفنا حالات فضلت شغالة أكتر من 40 ثانية)، وطول
      // الوقت ده كان بيقفل طابور المعالجة بالكامل ويأخر كل الملفات اللي وراه. أفضل
      // بكتير نسيب الملف ده باسمه الأصلي (REPO/CRN) بدل ما نخاطر بتعليق الباقي كله.
      console.log("[ocr] id=" + debugId + " step=no-anchor-skip");
      return null;
    }
    console.log("[ocr] id=" + debugId + " step=rendered ms=" + (Date.now() - t0) + " cropped=" + !!anchor + " bytes=" + targetBuffer.length);

    // حماية إضافية: لو القراءة نفسها علّقت لأي سبب (حتى بعد القص)، نوقف الـworker
    // بالقوة (terminate) بدل ما نسيبه معلق يقفل الطابور للأبد — وهنعمل واحد جديد
    // بدل منه تلقائيًا في المرة الجاية.
    const RECOGNIZE_TIMEOUT_MS = 15000;
    let recognizeTimer;
    const recognizePromise = worker.recognize(targetBuffer);
    const timeoutPromise = new Promise((_, reject) => {
      recognizeTimer = setTimeout(() => reject(new Error("recognize-timeout")), RECOGNIZE_TIMEOUT_MS);
    });
    let text;
    try {
      const result = await Promise.race([recognizePromise, timeoutPromise]);
      text = result.data.text;
    } catch (e) {
      console.log("[ocr] id=" + debugId + " step=recognize-failed ms=" + (Date.now() - t0) + " error=" + (e && e.message));
      // الـworker ممكن يكون لسه شغال جوه، نتخلص منه ونعمل واحد جديد بدل منه
      worker.terminate().catch(() => {});
      ocrWorkerPromise = null;
      return null;
    } finally {
      clearTimeout(recognizeTimer);
    }
    console.log("[ocr] id=" + debugId + " step=recognized ms=" + (Date.now() - t0) + " text=" + JSON.stringify(String(text || "").slice(0, 300)));
    return text ? extractPlateFromText(text) : null;
  });
}


/* =================================================================
 * اسم المؤجر (طالب التنفيذ) — عشان نعرف كل شهادة تبع أنهي شركة
 * -----------------------------------------------------------------
 * - توثيق (ARN): الاسم نص عادي مقروء → بنقراه مباشرة من النص.
 * - سجل (REPO/CRN): الاسم العربي متشفّر، لكن رقم السجل التجاري للمؤجر أرقام
 *   عادية → بنقراه سريع، ولو أول مرة نشوف الرقم ده بنعمل OCR لسطر الاسم بس
 *   مرة واحدة ونحفظ (رقم السجل → الاسم) في الذاكرة، وكل شهادة بعدها بنفس الرقم
 *   بتاخد الاسم من الذاكرة من غير OCR.
 * ================================================================= */
const lessorNameByCr = new Map();      // رقم السجل التجاري → اسم الشركة
const lessorOcrPending = new Map();    // رقم السجل → Promise شغالة (عشان منكررش OCR لنفس الشركة)

function cleanLessorName(s) {
  if (!s) return null;
  s = String(s)
    .replace(/[\u064B-\u065F\u0670\u200E\u200F\u202A-\u202E]/g, "")
    .replace(/اسم\s*المؤجر\s*:?/g, " ")
    .replace(/(^|\s)الاسم(?=\s|$|:)/g, " ")
    .replace(/الرقم\s*الوطني\s*الموحد|رقم\s*التواصل|رقم\s*الترخيص|رقم\s*السجل\s*التجاري|السجل\s*التجاري|المدينة|العنوان\s*الوطني/g, " ")
    .replace(/[A-Za-z0-9\u0660-\u0669]/g, " ")
    .replace(/[|:؛;_\[\]{}()<>«»"'`~^*=+\\\/\-.,،؟?!]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  const arLetters = (s.match(/[\u0621-\u064A]/g) || []).length;
  if (arLetters < 3 || s.length > 80) return null;
  return s;
}

// توثيق: تحت "المؤجر (طالب التنفيذ)" في سطر "الاسم: ..." (بنجرب الشكلين: عادي ومقلوب)
function extractTawtheeqLessor(text) {
  if (!text) return null;
  const m = text.match(/المؤجر\s*\(?\s*طالب\s*التنفيذ\s*\)?/);
  const from = m ? m.index + m[0].length : text.search(/طالب\s*التنفيذ/);
  if (from < 0) return null;
  const win = text.slice(from, from + 400);
  const STOP = /\s*(?::|\d|الرقم|رقم|المدينة|العنوان|التواصل|الترخيص|السجل|الصفة)/;
  let mm = win.match(/(?:^|\s)الاسم\s*:\s*([^\n\r]+)/);
  if (mm) {
    const v = cleanLessorName(mm[1].split(STOP)[0]);
    if (v) return v;
  }
  mm = win.match(/([^\n\r:]+?)\s*:\s*الاسم/);
  if (mm) {
    const v = cleanLessorName(mm[1]);
    if (v) return v;
  }
  return null;
}

// بيحسب مكان اسم المؤجر في الصفحة (من مواضع عناصر النص، مش من ترتيب النص):
// - توثيق: تحت عنوان "المؤجر (طالب التنفيذ)" أول سطر "الاسم" — بنقص السطر ده من النص الأيمن للصفحة
// - سجل: فوق سطر السجل التجاري للمؤجر مباشرة (أعلى رقم من 10 خانات مش بيبدأ بـ 700)
// بيرجّع { page, cr, band: { yTop, yBottom, x0 } | null, kind }
async function locateLessor(pdf) {
  const page = await pdf.getPage(1);
  const content = await page.getTextContent();
  const W = page.getViewport({ scale: 1.0 }).width;
  const items = content.items.filter((it) => it.str && it.str.trim());

  let crBest = null;
  for (const it of items) {
    const m = it.str.match(/(?<![\d\-])(\d{10})(?!\d)/);
    if (!m || /^700/.test(m[1])) continue;
    const y = it.transform[5];
    if (!crBest || y > crBest.y) crBest = { it, cr: m[1], y };
  }

  // توثيق؟
  let header = null;
  for (const it of items) {
    if (!/(?:طالب\s*التنفيذ|التنفيذ\s*طالب)/.test(it.str)) continue;
    const y = it.transform[5];
    if (!header || y > header.transform[5]) header = it;
  }
  if (header) {
    const hy = header.transform[5];
    let label = null;
    for (const it of items) {
      if (!/الاسم/.test(it.str)) continue;
      const y = it.transform[5];
      if (y < hy - 2 && (!label || y > label.transform[5])) label = it;
    }
    if (label) {
      const f = Math.abs(label.height || label.transform[0]) || 10;
      const ly = label.transform[5];
      return { page, items, cr: crBest ? crBest.cr : null, kind: "tawtheeq",
               band: { yTop: ly + f * 1.1, yBottom: ly - f * 0.5, x0: W * 0.4 } };
    }
  }
  // سجل
  if (crBest) {
    const f = Math.abs(crBest.it.height || crBest.it.transform[0]) || 10;
    const yb = crBest.it.transform[5];
    return { page, items, cr: crBest.cr, kind: "sijil",
             band: { yTop: yb + f * 3.3, yBottom: yb + f * 1.1, x0: 0 } };
  }
  return { page, items, cr: null, band: null, kind: null };
}

// OCR لشريط صغير من الصفحة (سطر اسم المؤجر بس)
async function ocrBand(page, band, debugId) {
  return runInOcrQueue(async () => {
    const worker = await getOcrWorker();
    const viewport1x = page.getViewport({ scale: 1.0 });
    const scale = OCR_RENDER_SCALE;
    const viewport = page.getViewport({ scale });
    await createIsomorphicCanvasFactory(() => import("@napi-rs/canvas"));
    const x0px = Math.max(0, Math.round((band.x0 || 0) * scale));
    const cropTopPx = Math.max(0, Math.round((viewport1x.height - band.yTop) * scale));
    const cropBottomPx = Math.min(viewport.height, Math.round((viewport1x.height - band.yBottom) * scale));
    const cropHeightPx = Math.max(8, cropBottomPx - cropTopPx);
    const cropWidthPx = Math.max(8, Math.ceil(viewport.width) - x0px);
    const canvas = createCanvas(cropWidthPx, Math.ceil(cropHeightPx));
    const ctx = canvas.getContext("2d");
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, cropWidthPx, Math.ceil(cropHeightPx));
    ctx.translate(-x0px, -cropTopPx);
    await page.render({ canvas, canvasContext: ctx, viewport }).promise;
    const buf = canvas.toBuffer("image/png");

    let timer;
    try {
      const result = await Promise.race([
        worker.recognize(buf),
        new Promise((_, reject) => { timer = setTimeout(() => reject(new Error("recognize-timeout")), 15000); })
      ]);
      const raw = String(result.data.text || "");
      const name = cleanLessorName(raw);
      console.log("[lessor] id=" + debugId + " ocr=" + JSON.stringify(raw.slice(0, 120)) + " -> " + JSON.stringify(name));
      return name;
    } catch (e) {
      console.log("[lessor] id=" + debugId + " ocr-failed " + (e && e.message));
      worker.terminate().catch(() => {});
      ocrWorkerPromise = null;
      return null;
    } finally {
      clearTimeout(timer);
    }
  });
}

// بيرجّع { name, cr } أو null
// توثيق: اسم المؤجر من مكانه في الصفحة. الكلمات في النص بتطلع مقلوبة الترتيب في السطر
// ("الراجحي مصرف :االسم") وكلمة الاسم ساعات بتطلع "االسم"، فبنقرا السطر من مواضع الكلمات:
// عنوان "المؤجر (طالب التنفيذ)" → أول سطر تحته فيه "الاسم" → الكلمات اللي على شماله لحد الحقل اللي بعده.
async function tawtheeqLessorFromItems(pdf) {
  const page = await pdf.getPage(1);
  const content = await page.getTextContent();
  const items = content.items.filter((it) => it.str && it.str.trim()).map((it) => ({ s: it.str.trim(), x: it.transform[4], y: it.transform[5], w: it.width || 0 }));
  const lines = new Map();
  for (const it of items) { const k = Math.round(it.y); let key = null; for (const kk of lines.keys()) if (Math.abs(kk - k) <= 2) { key = kk; break; } if (key == null) { key = k; lines.set(key, []); } lines.get(key).push(it); }
  const lineText = (arr) => arr.slice().sort((a, b) => b.x - a.x).map((i) => i.s).join(" ");
  let headY = null;
  for (const [y, arr] of lines) {
    const t = lineText(arr);
    if (/المؤجر/.test(t) && /طالب/.test(t) && /التنفيذ/.test(t) && !/المستأجر/.test(t)) { if (headY == null || y > headY) headY = y; }
  }
  if (headY == null) return null;
  const isNameLabel = (s) => /^(?:ا?الاسم|االسم|الإسم)\s*:?$/.test(s);
  const below = [...lines.keys()].filter((y) => y < headY && headY - y < 120).sort((a, b) => b - a);
  for (const y of below) {
    const arr = lines.get(y).slice().sort((a, b) => b.x - a.x);   // من اليمين للشمال
    const li = arr.findIndex((i) => isNameLabel(i.s));
    if (li < 0) continue;
    const words = [];
    let prevX = arr[li].x;
    for (let j = li + 1; j < arr.length; j++) {
      const it = arr[j];
      if (it.s === ":" ) { if (!words.length) { prevX = it.x; continue; } break; }
      if (prevX - (it.x + it.w) > 40) break;            // فراغ كبير = حقل تاني
      if (/[:0-9]/.test(it.s)) break;
      words.push(it.s); prevX = it.x;
    }
    const name = cleanLessorName(words.join(" "));
    if (name) return name;
  }
  return null;
}

async function resolveLessor(pdf, text, id) {
  // توثيق (النص مقروء): الاسم من مكانه في الصفحة الأول
  if (/توثيق|Tawtheeq/i.test(text || "")) {
    try {
      const nm = await tawtheeqLessorFromItems(pdf);
      if (nm) { const loc0 = await locateLessor(pdf); return { name: nm, cr: loc0.cr || null }; }
    } catch (e) {}
  }
  const loc = await locateLessor(pdf);
  // شهادات توثيق: الاسم نص عادي مقروء → نقراه مباشرة من النص (أسرع وأدق من OCR، ومن غير ما نخمّن رقم السجل)
  let name = null;
  if (loc.kind === "tawtheeq") name = extractTawtheeqLessor(text);
  if (!name) name = loc.cr ? (lessorNameByCr.get(loc.cr) || null) : null;
  if (!name && loc.band) {
    const run = () => ocrBand(loc.page, loc.band, id);
    if (loc.cr) {
      let pending = lessorOcrPending.get(loc.cr);
      if (!pending) {
        pending = run()
          .then((n) => { if (n) lessorNameByCr.set(loc.cr, n); return n; })
          .finally(() => lessorOcrPending.delete(loc.cr));
        lessorOcrPending.set(loc.cr, pending);
      }
      name = await withTimeout(pending, OCR_TIMEOUT_MS, null);
    } else {
      name = await withTimeout(run(), OCR_TIMEOUT_MS, null);
    }
  }
  if (!name && loc.kind !== "sijil") name = extractTawtheeqLessor(text); // احتياطي أخير (من النص)
  if (!name && !loc.cr) return null;
  return { name: name || null, cr: loc.cr || null };
}

async function mapWithConcurrency(items, limit, fn) {
  const results = new Array(items.length);
  let idx = 0;
  async function worker() {
    while (idx < items.length) {
      const current = idx++;
      try { results[current] = await fn(items[current], current); }
      catch (e) { results[current] = null; }
    }
  }
  const workers = [];
  for (let i = 0; i < Math.min(limit, items.length); i++) workers.push(worker());
  await Promise.all(workers);
  return results;
}

/* =================================================================
 * بيانات العربية من الشهادة (للإكسل): الهيكل + المصنع + الطراز + اللون
 * -----------------------------------------------------------------
 * شهادات سجل: الحروف العربي أشكال (glyph) في خط Microsoft Sans Serif -> نفس جدول SIJIL_GID_AR
 * اللي بيقرا اللوحة. القيمة = العناصر اللي على نفس سطر العنوان وعلى شماله (لحد العنوان اللي قبله).
 * لو فيه شكل حرف مش في الجدول (؟) -> OCR على مكان القيمة بس (ملاذ أخير).
 * شهادات توثيق: النص بيتقري عادي -> من extractCertFields (المصنع / نوع الأصل / لون الأصل / رقم الهيكل).
 * ================================================================= */
function sijilDecodeValue(str) {
  // النص بالترتيب المرئي (شمال -> يمين): العربي بيتقلب، والإنجليزي/الأرقام اللي جنب بعض تفضل بترتيبها
  const rev = [...String(str || "")].reverse();
  const out = [];
  let run = [];
  const flush = () => { if (run.length) { out.push(run.reverse().join("")); run = []; } };
  for (const ch of rev) {
    const cp = ch.codePointAt(0);
    if (/[A-Za-z0-9.\-\/]/.test(ch)) { run.push(ch); continue; }
    flush();
    if (ch === " ") { out.push(" "); continue; }
    if (ch === ":") continue;
    if (cp < 128) { out.push(ch); continue; }
    let t = SIJIL_GID_AR[cp];
    if (t === "ھ") t = "ه";
    out.push(t || "?");
  }
  flush();
  return out.join("").replace(/\s+/g, " ").trim();
}
async function ocrValueBand(page, x0, x1, yMid, debugId) {
  return runInOcrQueue(async () => {
    const worker = await getOcrWorker();
    const v1 = page.getViewport({ scale: 1.0 });
    const S = 8;
    const vp = page.getViewport({ scale: S });
    await createIsomorphicCanvasFactory(() => import("@napi-rs/canvas"));
    const top = Math.max(0, (v1.height - (yMid + 10)) * S);
    const w = Math.max(8, Math.round((x1 - x0) * S)), h = Math.round(16 * S);
    const canvas = createCanvas(w, h);
    const ctx = canvas.getContext("2d");
    ctx.fillStyle = "#ffffff"; ctx.fillRect(0, 0, w, h);
    ctx.translate(-x0 * S, -top);
    await page.render({ canvas, canvasContext: ctx, viewport: vp }).promise;
    let timer;
    try {
      const r = await Promise.race([worker.recognize(canvas.toBuffer("image/png")),
        new Promise((_, rej) => { timer = setTimeout(() => rej(new Error("recognize-timeout")), 15000); })]);
      const txt = String((r && r.data && r.data.text) || "").replace(/[^؀-ۿA-Za-z0-9 \-]/g, " ").replace(/\s+/g, " ").trim();
      console.log("[veh-ocr] id=" + debugId + " -> " + JSON.stringify(txt));
      return txt;
    } catch (e) { return ""; } finally { clearTimeout(timer); }
  });
}
// نسخة قراية بيانات العربية: 2 = سجل بيتقري من أوامر الرسم (تويوتا/كورولا/ابيض كاملين).
// الشهادات اللي اتقرت بالنسخة القديمة بتتقري تاني مرة واحدة.
const VEH_VER = 4;   // 4 = + اسم المستأجر (المستخدم الفعلي).    // 3 = + حروف ناقصة (غ/ش/ث/ي): «بكب غمارتين»، «راش»
function certNeedVer(e) {
  // vr = آخر نسخة اتجرّبت عليها إعادة القراية (مرة واحدة لكل نسخة)
  return !!(e && (e.v || e.mk) && (e.vv || 0) < VEH_VER && (e.vr || 0) < VEH_VER);
}
function certNeedRp(e, name) {
  if (!e || e.rp || (e.ra || 0) >= AUTO_VEH_ATTEMPTS) return false;
  return !/REPO-\d+-\d+/i.test(String(name || ""));   // اسم الملف REPO = هو رقم الشهادة
}

// ===== سجل: قراية القيم من أوامر الرسم نفسها (كل قيمة = أمر كتابة واحد بمكانه) =====
// getTextContent بتاع pdf.js بيلزق أول حروف القيمة في العنوان اللي جنبها (تويوتا -> «تويو»، كورولا -> «كورو»)
// وبيحط مسافات جوه الكلمة («ابي ض»). أوامر الرسم بتدّي كل قيمة كاملة ومظبوطة.
let __pdfOpsSijil = { showText: 44, moveText: 40, setTextMatrix: 42, beginText: 31 };
(async () => { try { const m = require("unpdf"); if (typeof m.getResolvedPDFJS === "function") { const p = await m.getResolvedPDFJS(); if (p && p.OPS) __pdfOpsSijil = { showText: p.OPS.showText, moveText: p.OPS.moveText, setTextMatrix: p.OPS.setTextMatrix, beginText: p.OPS.beginText }; } } catch (e) {} })();
async function sijilRunsFromOps(page) {
  const O = __pdfOpsSijil;
  const ol = await page.getOperatorList();
  const runs = [];
  let lx = 0, ly = 0;
  for (let i = 0; i < ol.fnArray.length; i++) {
    const fn = ol.fnArray[i], a = ol.argsArray[i];
    if (fn === O.beginText) { lx = 0; ly = 0; }
    else if (fn === O.moveText && a) { lx += Number(a[0]) || 0; ly += Number(a[1]) || 0; }
    else if (fn === O.setTextMatrix && a) { lx = Number(a[4]) || 0; ly = Number(a[5]) || 0; }
    else if (fn === O.showText && a && Array.isArray(a[0])) {
      let str = "";
      for (const g of a[0]) {
        if (!g || typeof g !== "object") continue;
        const c = g.originalCharCode;
        // الخط العربي في سجل: الأرقام والرموز متسجلة بـ (كود ASCII - 29): مسافة=3، «:»=29، «8»=27، «-»=16
        if (c === 3 || c === 32) str += " ";
        else if (c === 29 || c === 58) str += ":";
        else if (c > 3 && c < 32) str += String.fromCharCode(c + 29);
        else if (c >= 33 && c < 127) str += String.fromCharCode(c);
        else if (c >= 128) str += String.fromCodePoint(c);
      }
      if (str.trim()) runs.push({ x: lx, y: ly, str });
    }
  }
  return runs;
}
function sijilValuesFromRuns(runs) {
  const want = { mk: /^المصنع$/, md: /^نوعالمركبة$/, co: /^لونالمركبة$/, nm: /^اسمالمستأجر$/ };
  const isLabel = (r) => /:/.test(r.str);
  const out = {};
  for (const k of Object.keys(want)) {
    const label = runs.find((r) => isLabel(r) && want[k].test(sijilDecodeLabel(r.str)));
    if (!label) continue;
    // القيمة = كل الكتابة على شمال العنوان في نفس السطر لحد العنوان اللي قبله
    // (ساعات القيمة متقسمة: «بي ام دبيلو اي» + «8» لوحدها)
    const cands = runs.filter((r) => r !== label && Math.abs(r.y - label.y) < 3 && r.x < label.x).sort((a, b) => b.x - a.x);
    const parts = [];
    for (const r of cands) { if (isLabel(r)) break; parts.unshift(r); }
    if (!parts.length) { out[k] = ""; continue; }
    let vis = "";
    parts.forEach((r, i) => {
      if (i) { const L = vis.slice(-1), R = r.str.charAt(0); vis += (/[A-Za-z0-9]/.test(L) || /[A-Za-z0-9]/.test(R)) ? "" : " "; }
      vis += r.str;
    });
    out[k] = sijilDecodeValue(vis).replace(/\s+/g, " ").trim();
  }
  return out;
}

async function extractVehicle(pdf, debugId) {
  const out = { v: "", mk: "", md: "", co: "", rp: "", nm: "" };
  const page = await pdf.getPage(1);
  const content = await page.getTextContent();
  const items = content.items.filter((it) => it.str && it.str.trim());
  // رقم الشهادة: سجل = REPO-xxx-xxxxxxxx (مكتوب في الشهادة نفسها حتى لو اسم الملف لوحة)
  const repoIt = items.find((it) => /REPO-\d+-\d+/.test(it.str));
  if (repoIt) out.rp = repoIt.str.match(/REPO-\d+-\d+/)[0];
  // الهيكل: 17 حرف/رقم (ساعات بيتكتب بمسافة جواه زي «W BA11AK08R7R29553»)
  const vinIt = items.find((it) => /^[A-HJ-NPR-Z0-9]{17}$/.test(it.str.replace(/\s+/g, "")) && /[0-9]/.test(it.str));
  if (vinIt) out.v = vinIt.str.replace(/\s+/g, "");
  const lab = {};
  for (const it of items) {
    const t = sijilDecodeLabel(it.str);
    if (!lab.mk && /^المصنع$/.test(t)) lab.mk = it;
    else if (!lab.md && /^نوعالمركبة$/.test(t)) lab.md = it;
    else if (!lab.co && /^لونالمركبة$/.test(t)) lab.co = it;
  }
  if (lab.mk || lab.md || lab.co) {
    let fromOps = {};
    try { fromOps = sijilValuesFromRuns(await sijilRunsFromOps(page)); } catch (e) { fromOps = {}; }
    // المستخدم الفعلي = «اسم المستأجر»
    if (fromOps.nm && !/\?/.test(fromOps.nm)) out.nm = fromOps.nm;
    for (const k of ["mk", "md", "co"]) {
      if (fromOps[k] && !/\?/.test(fromOps[k])) { out[k] = /^none$/i.test(fromOps[k]) ? "" : fromOps[k]; continue; }
      const label = lab[k];
      if (!label) continue;
      const ly = label.transform[5], lx = label.transform[4];
      const row = items.filter((it) => it !== label && Math.abs(it.transform[5] - ly) < 3 && it.transform[4] < lx)
        .sort((a, b) => a.transform[4] - b.transform[4]);
      let start = 0;
      row.forEach((it, i) => { if (/:\s*$/.test(it.str) || /^\s*:/.test(it.str)) start = i + 1; });
      const vals = row.slice(start);
      if (!vals.length) continue;
      let txt = vals.slice().reverse().map((it) => sijilDecodeValue(it.str)).join(" ").replace(/\s+/g, " ").trim();
      if (/\?/.test(txt) || !txt) {
        const x0 = Math.min(...vals.map((it) => it.transform[4])) - 14;
        const x1 = Math.max(...vals.map((it) => it.transform[4] + (it.width || 0))) + 10;
        try { txt = await withTimeout(ocrValueBand(page, x0, x1, ly, debugId), OCR_TIMEOUT_MS, ""); } catch (e) { txt = ""; }
      }
      if (/^none$/i.test(txt)) txt = "";
      out[k] = txt;
    }
    return out;
  }
  // توثيق: النص عادي
  try {
    const r = await extractCertFields(pdf, { showText: __pdfOpsShowText });
    const F = (r && r.fields) || {};
    out.mk = F["المصنع"] || "";
    out.md = F["نوع الأصل (الطراز)"] || "";
    out.co = F["لون الأصل"] || "";
    out.nm = String(F["اسم المستأجر"] || "").trim();   // المستخدم الفعلي
    if (!out.v) out.v = String(F["رقم الهيكل"] || "").replace(/\s+/g, "");
    // توثيق: رقم الشهادة = «رقم السند»
    if (!out.rp) out.rp = String(F["رقم السند"] || "").replace(/\s+/g, "");
  } catch (e) {}
  return out;
}

const CERT_RESOLVE_PER_ITEM_TIMEOUT_MS = 15000; // 15 ثانية أقصى حد للملف الواحد — لو زاد، نعتبره فشل ونكمل اللي بعده

function withTimeout(promise, ms, fallbackValue) {
  return new Promise((resolve) => {
    let settled = false;
    const timer = setTimeout(() => {
      if (!settled) { settled = true; resolve(fallbackValue); }
    }, ms);
    promise.then((v) => {
      if (!settled) { settled = true; clearTimeout(timer); resolve(v); }
    }).catch(() => {
      if (!settled) { settled = true; clearTimeout(timer); resolve(fallbackValue); }
    });
  });
}

// authHeader: هيدر Authorization اللي جه من الموقع (Bearer توكن Firebase) — بنمرره زي ما هو للـ Worker
async function resolveOnePlateRaw(id, mode, authHeader, srcBase) {
  const controller = new AbortController();
  const abortTimer = setTimeout(() => controller.abort(), CERT_RESOLVE_PER_ITEM_TIMEOUT_MS);
  let pdf = null;
  try {
    const res = await fetch((srcBase || CERT_DOWNLOAD_BASE) + "/api/certificates/" + encodeURIComponent(id) + "/download", {
      signal: controller.signal,
      headers: (authHeader && typeof authHeader === "object") ? authHeader : (authHeader ? { Authorization: authHeader } : {})
    });
    if (!res.ok) return { plate: null, lessor: null, error: "download HTTP " + res.status };
    const buf = await res.arrayBuffer();
    // تشخيص الشهادات الخاصة بس (من غير أي محتوى): حجم الملف ونوعه
    if (srcBase === PRIVATE_CERT_DOWNLOAD_BASE) {
      const head = Buffer.from(buf.slice(0, 5)).toString("latin1").replace(/[^ -~]/g, "?");
      if (head !== "%PDF-") return { plate: null, lessor: null, error: "not pdf: " + (res.headers.get("content-type") || "?") + " bytes=" + buf.byteLength };
    }
    pdf = await getDocumentProxy(new Uint8Array(buf));
    const { text } = await extractText(pdf, { mergePages: true });
    // mode: "lessor" = أسماء الشركات بس | "plate" = أرقام اللوحات بس | غير كده = الاتنين
    // + "+veh" = كمان بيانات العربية (الهيكل/المصنع/الطراز/اللون) | "veh" لوحده = بيانات العربية بس
    const mStr = String(mode || "both");
    const wantVeh = /veh/.test(mStr);
    const base = mStr.replace(/\+?veh/, "") || "none";
    const wantPlate = base !== "lessor" && base !== "none";
    const wantLessor = base !== "plate" && base !== "none";
    let result = null;
    // شهادات سجل: من مكان الحقل في الصفحة (الأدق، وبيقرا العربي من غير OCR)
    // الترتيب: الإنجليزي الأول (سجل بالمكان، وبعده عنوان الحقل في النص)، وبعدين العربي
    if (wantPlate) { try { result = await plateFromSijilItems(pdf, "en"); } catch (e) { result = null; } }
    if (wantPlate && !result && text) result = grabEnglishPlateAfterLabel(text);
    if (result) result = englishPlateToArabic(result);
    if (wantPlate) {
      let ar = null;
      try { ar = await plateFromSijilItems(pdf, "ar"); } catch (e) { ar = null; }
      // لو الشهادة فيها الاتنين واختلفوا، العربي المكتوب في الشهادة هو المرجع
      if (ar && (!result || ar.replace(/\s+/g, "") !== result.replace(/\s+/g, ""))) result = ar;
    }
    if (wantPlate && !result && text) result = extractPlateFromText(text);
    // قالب REPO-290 الجديد: اللوحة الإنجليزي "4051-RHR" في النص -> عربي، قبل ما نلجأ للـOCR
    if (wantPlate && !result && text) { const en = grabEnglishPlateLoose(text); if (en) result = englishPlateToArabic(en); }
    if (wantPlate && !result) {
      // ملاذ أخير: الفونت العربي في الشهادة ده مش قابل للقراءة كنص (مشكلة معروفة
      // في الفونت نفسه)، فنحول الصفحة لصورة ونقراها بالعربي (OCR) بدل النص
      result = await withTimeout(ocrArabicPlate(pdf, id), OCR_TIMEOUT_MS, null);
    }
    // اسم المؤجر (طالب التنفيذ) — فشله مايأثرش على رقم اللوحة
    let lessor = null;
    if (wantLessor) { try { lessor = await resolveLessor(pdf, text || "", id); } catch (e) { lessor = null; } }
    if (result) result = englishPlateToArabic(result); // اللوحة الإنجليزي تتكتب بالحروف العربي
    let veh = null;
    if (wantVeh) { try { veh = await extractVehicle(pdf, id); } catch (e) { veh = null; } }
    return { plate: result, lessor, veh };
  } finally {
    clearTimeout(abortTimer);
  }
}

// طبقة حماية إضافية: حتى لو الـ fetch نجح بس استخراج النص نفسه علّق (ملف تالف مثلًا)،
// بعد المهلة القصوى (نص عادي + OCR لو احتاج) بنعتبره فشل ونرجع null بدل ما نستنى للأبد
// المهلة هنا لازم تستحمل وقت الـ OCR كمان (لو احتجناه) مش بس وقت التنزيل والنص العادي
async function resolveOnePlate(id, mode, authHeader, base) {
  const isPriv = base === PRIVATE_CERT_DOWNLOAD_BASE;
  try {
    const r = await withTimeout(resolveOnePlateRaw(id, mode, authHeader, base), CERT_RESOLVE_PER_ITEM_TIMEOUT_MS + OCR_TIMEOUT_MS * 2, null);
    if (isPriv && !r) return { plate: null, lessor: null, error: "timeout" };
    return r;
  } catch (e) {
    // الشهادات العادية زي ما هي (null). الخاصة بس بترجع سبب الفشل عشان نعرفه
    if (isPriv) return { plate: null, lessor: null, error: "exception: " + String((e && e.message) || e).slice(0, 80) };
    return null;
  }
}

// جسم الطلب: { ids: ["driveFileId1", "driveFileId2", ...] }
// الرد: { ok:true, results: { "driveFileId1": "AJS 9496" | null, ... }, lessors: { "driveFileId1": {name, cr} | null }, errors: { id: "سبب الفشل" } }
app.post("/api/certificates/resolve-plates", async (req, res) => {
  try {
    const ids = Array.isArray(req.body && req.body.ids) ? req.body.ids : [];
    const cleanIds = Array.from(new Set(ids.filter((x) => typeof x === "string" && x.trim()))).slice(0, CERT_RESOLVE_MAX_IDS);
    if (!cleanIds.length) return res.status(400).json({ ok: false, error: "لا يوجد ids" });

    const mode = (req.body && typeof req.body.mode === "string") ? req.body.mode : "both";
    const authHeader = req.headers.authorization || "";
    // src:"private" = الشهادات الخاصة (رابط ثابت، مش بياخد رابط من الطلب)
    const isPrivate = !!(req.body && req.body.src === "private");
    const base = isPrivate ? PRIVATE_CERT_DOWNLOAD_BASE : CERT_DOWNLOAD_BASE;
    const results = {};
    const lessors = {};
    const errors = {};
    await mapWithConcurrency(cleanIds, CERT_RESOLVE_CONCURRENCY, async (id) => {
      try {
        const r = await resolveOnePlate(id, mode, authHeader, base);
        results[id] = r ? r.plate : null;
        lessors[id] = r ? r.lessor : null;
        if (r && r.error) errors[id] = r.error;
      } catch (e) { results[id] = null; lessors[id] = null; errors[id] = "exception: " + String((e && e.message) || e).slice(0, 80); }
    });

    // تشخيص (بدون أي محتوى ملفات): عدد الملفات، هل جه توكن، كام لوحة اتقرت، وأسباب الفشل
    try {
      const okCount = cleanIds.filter((i) => results[i]).length;
      console.log("[resolve] n=" + cleanIds.length + " mode=" + mode + (isPrivate ? " src=private" : "") + " hasAuth=" + !!authHeader +
        " plates=" + okCount + " errors=" + JSON.stringify(errors).slice(0, 300));
    } catch (_) {}
    // lessors: { id: { name: "شركة ..." | null, cr: "4030206631" | null } | null }
    res.json({ ok: true, v: 2, results, lessors, errors });
  } catch (e) {
    res.status(500).json({ ok: false, error: String((e && e.message) || e) });
  }
});


/* ============================================================
   الاستخراج الكامل للشهادة (شهادات يوم معيّن -> إكسل زي ملف المحفظة)
   POST /api/certificates/extract-full  { ids: [...] }  -- للأدمن بس
   الرد: { ok, results: { id: { fields: {اسم الحقل: القيمة}, found, total } | null }, errors }
   مفيش أي حاجة بتتخزن: الشهادة بتتقري وترجع على طول.
   ============================================================ */
// استخراج كل بيانات شهادة «توثيق» (سند تنفيذي لاسترداد الأصل) من الـ PDF
// النص بيتبني من الحروف نفسها (glyphs) عشان «لا/لأ/لى» تطلع صح، ويترتب سطر سطر من اليمين للشمال.
async function certFixedItems(pdf, OPS) {
  const page = await pdf.getPage(1);
  const ol = await page.getOperatorList();
  const map = new Map();
  for (let i = 0; i < ol.fnArray.length; i++) {
    if (ol.fnArray[i] !== OPS.showText) continue;
    const gl = (ol.argsArray[i][0] || []).filter((g) => g && typeof g === "object" && g.unicode != null).map((g) => g.unicode);
    const vis = gl.join("");
    if (/[؀-ۿ]/.test(vis)) map.set([...vis].reverse().join("").trim(), gl.slice().reverse().join("").trim());
  }
  const tc = await page.getTextContent();
  return tc.items.filter((it) => it.str && it.str.trim()).map((it) => {
    const s = it.str.trim();
    return { s: map.has(s) ? map.get(s) : s, x: it.transform[4], y: it.transform[5], w: it.width || 0 };
  });
}

const CERT_SECTIONS = [
  [/الصفة في العقد:? ?المؤجر/, "lessor"],
  [/الصفة في العقد:? ?المستأجر/, "lessee"],
  [/معلومات العقد محل التنفيذ/, "contract"],
  [/معلومات الأصل المؤجر/, "asset"],
];

function certParseItems(items) {
  const lines = new Map();
  for (const it of items) { const k = Math.round(it.y / 3); if (!lines.has(k)) lines.set(k, []); lines.get(k).push(it); }
  const keys = [...lines.keys()].sort((a, b) => b - a);
  let sec = "head";
  const out = {};               // "section|label" -> value
  let fieldsInSec = [];          // الحقول اللي في القسم ده (عشان السطور اللي بتكمّل)
  for (const k of keys) {
    const arr = lines.get(k).sort((a, b) => b.x - a.x);
    const lineText = arr.map((a) => a.s).join(" ");
    const sw = CERT_SECTIONS.find(([re]) => re.test(lineText));
    if (sw) { sec = sw[1]; fieldsInSec = []; continue; }
    // نص الشروط اللي تحت (مش بيانات) -- بعده بيجي سطر تاريخ الإصدار والطباعة بس
    if (/تم اصدار هذه الوثيقة من خلال|تستخدم هذه الوثيقة|يلغي صلاحيتها|يستخدم للغرض|شركة توثيق لتسجيل عقود الإيجار التمويلي -|www\.|Page \d+ of/.test(lineText)) { sec = "footer"; fieldsInSec = []; continue; }
    if (sec === "head" && !/:/.test(lineText)) continue;
    // تقسيم السطر لحتت: فراغ كبير بين كلمتين = حقل تاني
    const segs = []; let cur = [];
    for (let i = 0; i < arr.length; i++) {
      const a = arr[i];
      if (cur.length) {
        const prev = cur[cur.length - 1];
        const gap = prev.x - (a.x + a.w);
        const prevIsColon = prev.s === ":" || /:$/.test(prev.s);
        if (gap > 28 && !prevIsColon) { segs.push(cur); cur = []; }
      }
      cur.push(a);
    }
    if (cur.length) segs.push(cur);
    for (const seg of segs) {
      const ci = seg.findIndex((a) => a.s === ":" || /:$/.test(a.s));
      const xs = seg.map((a) => a.x), xMax = Math.max(...seg.map((a) => a.x + a.w)), xMin = Math.min(...xs);
      if (ci < 0) {
        if (sec === "footer") continue;
        // سطر بيكمّل حقل فوقه: أقرب حقل في نفس العمود
        let best = null, bestD = 1e9;
        for (const F of fieldsInSec) {
          const d = Math.abs((F.lMin + F.lMax) / 2 - (xMin + xMax) / 2) < 1 ? 0 : Math.min(Math.abs(F.lMin - xMin), Math.abs(F.vMax - xMax), Math.abs(F.lMax - xMax));
          if (xMax > F.vMin - 15 && xMin < F.lMax + 15 && d < bestD) { best = F; bestD = d; }
        }
        if (!best) continue;
        // الكلمات اللي تحت عنوان الحقل = تكملة العنوان، والباقي تكملة القيمة
        const labPart = seg.filter((a) => a.x >= best.lMin - 8 && /^[\u0600-\u06FF]+$/.test(a.s));
        const valPart = seg.filter((a) => labPart.indexOf(a) < 0);
        if (labPart.length) {
          const old = best.key; best.label += " " + labPart.map((a) => a.s).join(" ");
          best.key = best.sec + "|" + best.label; out[best.key] = out[old]; delete out[old];
        }
        if (valPart.length) out[best.key] = ((out[best.key] || "") + " " + orderLtr(valPart)).trim();
        continue;
      }
      const label = seg.slice(0, ci + 1).map((a) => a.s.replace(/:$/, "")).filter(Boolean).join(" ").trim();
      const valSeg = seg.slice(ci + 1);
      const key = sec + "|" + label;
      out[key] = orderLtr(valSeg);
      const labX = seg.slice(0, ci + 1).map((a) => a.x);
      fieldsInSec.push({ key, sec, label, lMin: Math.min(...labX), lMax: xMax, vMin: valSeg.length ? Math.min(...valSeg.map((a) => a.x)) : Math.min(...labX), vMax: valSeg.length ? Math.max(...valSeg.map((a) => a.x + a.w)) : Math.min(...labX) });
    }
  }
  // «العنوان» في سطر و«الوطني:» في السطر اللي بعده
  for (const k of Object.keys(out)) {
    const m = k.match(/^(\w+)\|الوطني$/);
    if (m && out[m[1] + "|العنوان الوطني"] == null) { out[m[1] + "|العنوان الوطني"] = out[k]; delete out[k]; }
  }
  return out;
}
// القيمة: الكلمات من اليمين للشمال، بس الأرقام/الإنجليزي اللي جنب بعض تفضل بترتيبها
function orderLtr(seg) {
  const toks = seg.slice().sort((a, b) => b.x - a.x);
  const out = []; let run = [];
  const isLtr = (s) => /^[A-Za-z]+$/.test(s);   // كلمات إنجليزي ورا بعض بس (زي Not Applicable)
  for (const t of toks) {
    if (isLtr(t.s)) run.push(t); else { if (run.length) { out.push(...run.reverse()); run = []; } out.push(t); }
  }
  if (run.length) out.push(...run.reverse());
  return out.map((t) => t.s).join(" ").replace(/\s+/g, " ").trim();
}

// أسماء الحقول بالترتيب اللي هتطلع بيه (زي ملف المحفظة الأول، وبعدين الباقي)
const CERT_FIELDS = [
  ["رقم العقد المسجل", "head|رقم العقد المسجل"],
  ["رقم الأصل المسجل", "head|رقم الأصل المسجل"],
  ["رقم السند", "head|رقم السند"],
  ["سبب التنفيذ", "contract|سبب التنفيذ"],
  ["رقم اللوحة", "asset|رقم اللوحة"],
  ["نوع الأصل (الطراز)", "asset|نوع الأصل"],
  ["المؤجر", "lessor|الاسم"],
  ["رقم الهيكل", "asset|رقم الهيكل"],
  ["المصنع", "asset|المصنع"],
  ["سنة الصنع", "asset|سنة الصنع"],
  ["لون الأصل", "asset|لون الأصل"],
  ["اسم المستأجر", "lessee|الاسم"],
  ["تاريخ تسجيل الأصل", "head|تاريخ تسجيل الأصل"],
  ["الرقم الوطني الموحد للمؤجر", "lessor|الرقم الوطني الموحد"],
  ["مدينة المؤجر", "lessor|المدينة"],
  ["عنوان المؤجر", "lessor|العنوان الوطني"],
  ["رقم تواصل المؤجر", "lessor|رقم التواصل"],
  ["رقم الترخيص", "lessor|رقم الترخيص"],
  ["السجل التجاري", "lessor|رقم السجل التجاري"],
  ["رقم هوية المستأجر", "lessee|رقم الهوية"],
  ["نوع الهوية", "lessee|نوع الهوية"],
  ["تاريخ انتهاء الهوية", "lessee|تاريخ انتهاء الهوية"],
  ["تاريخ الميلاد", "lessee|تاريخ الميلاد"],
  ["رقم تواصل المستأجر", "lessee|رقم التواصل"],
  ["الجنسية", "lessee|الجنسية"],
  ["مصدر الهوية", "lessee|مصدرها"],
  ["عنوان المستأجر", "lessee|العنوان الوطني"],
  ["رقم العقد", "contract|رقم العقد"],
  ["حالة العقد", "contract|حالة العقد"],
  ["تاريخ انتهاء العقد", "contract|تاريخ انتهاء العقد"],
  ["المبلغ المستحق", "contract|المبلغ المستحق"],
  ["الدفعات الحالة", "contract|الدفعات الحالة"],
  ["مكان الوفاء", "contract|مكان الوفاء"],
  ["مكان التحرير", "contract|مكان التحرير"],
  ["الحقوق المتعلقة للأصل المؤجر", "contract|الحقوق المتعلقة للأصل المؤجر"],
  ["إشعار بسداد الدفعات المتأخرة", "contract|حالة اشعار المؤجر للمستأجر بسداد الدفعات المتأخرة"],
  ["إشعار عند التعثر", "contract|حالة اشعار المؤجر للمستأجر عند التعثر"],
  ["تعذر الاتفاق", "contract|حالة تعذر الاتفاق بين المؤجر والمستأجر"],
  ["إشعار بفسخ العقد", "contract|حالة اشعار المؤجر للمستأجر بفسخ العقد"],
  ["الرقم التسلسلي", "asset|الرقم التسلسلي"],
  ["بلد المنشأ", "asset|بلد المنشأ"],
  ["مستند إثبات الملكية", "asset|نوع مستند اثبات الملكية"],
  ["التأمين", "asset|التامين"],
  ["تاريخ إصدار السند", "footer|تاريخ اصدار السند"],
  ["تاريخ طباعة الشهادة", "footer|تاريخ طباعة الشهادة"],
];

async function extractCertFields(pdf, OPS) {
  const items = await certFixedItems(pdf, OPS);
  const raw = certParseItems(items);
  const fields = {};
  let n = 0;
  for (const [name, key] of CERT_FIELDS) { const v = raw[key]; if (v != null && v !== "") { fields[name] = v; n++; } }
  return { fields, found: n, total: CERT_FIELDS.length, raw };
}

let __pdfOpsShowText = 44;   // رقم أمر «كتابة نص» في pdf.js (ثابت)، وبنتأكد منه من المكتبة لو متاحة
(async () => { try { const m = require("unpdf"); if (typeof m.getResolvedPDFJS === "function") { const p = await m.getResolvedPDFJS(); if (p && p.OPS && p.OPS.showText) __pdfOpsShowText = p.OPS.showText; } } catch (e) {} })();

// الأدمن بس: بنسأل سيرفر الشهادات (Cloudflare) بنفس دخول المستخدم -- لو مش أدمن بيرفض
const __adminCheckCache = new Map();
async function isCertAdmin(authHeader) {
  if (!authHeader) return false;
  const c = __adminCheckCache.get(authHeader);
  if (c && Date.now() < c.exp) return c.ok;
  let ok = false;
  try {
    const r = await fetch(CERT_DOWNLOAD_BASE + "/api/certificates/accounts", { headers: { Authorization: authHeader } });
    ok = r.status !== 401 && r.status !== 403 && r.status < 500;
  } catch (e) { ok = false; }
  __adminCheckCache.set(authHeader, { ok, exp: Date.now() + 5 * 60 * 1000 });
  if (__adminCheckCache.size > 200) __adminCheckCache.delete(__adminCheckCache.keys().next().value);
  return ok;
}

async function extractFullOne(id, authHeader) {
  const controller = new AbortController();
  const t = setTimeout(() => controller.abort(), CERT_RESOLVE_PER_ITEM_TIMEOUT_MS);
  try {
    const res = await fetch(CERT_DOWNLOAD_BASE + "/api/certificates/" + encodeURIComponent(id) + "/download", {
      signal: controller.signal, headers: { Authorization: authHeader }
    });
    if (!res.ok) return { error: "download HTTP " + res.status };
    const pdf = await getDocumentProxy(new Uint8Array(await res.arrayBuffer()));
    const r = await extractCertFields(pdf, { showText: __pdfOpsShowText });
    return { fields: r.fields, found: r.found, total: r.total };
  } finally {
    clearTimeout(t);
  }
}

app.post("/api/certificates/extract-full", async (req, res) => {
  try {
    const authHeader = req.headers.authorization || "";
    if (!(await isCertAdmin(authHeader))) return res.status(403).json({ ok: false, error: "admin_only" });
    const ids = Array.isArray(req.body && req.body.ids) ? req.body.ids : [];
    const cleanIds = Array.from(new Set(ids.filter((x) => typeof x === "string" && x.trim()))).slice(0, CERT_RESOLVE_MAX_IDS);
    if (!cleanIds.length) return res.status(400).json({ ok: false, error: "لا يوجد ids" });
    const results = {}, errors = {};
    await mapWithConcurrency(cleanIds, CERT_RESOLVE_CONCURRENCY, async (id) => {
      try {
        const r = await withTimeout(extractFullOne(id, authHeader), CERT_RESOLVE_PER_ITEM_TIMEOUT_MS + 5000, null);
        if (!r) { results[id] = null; errors[id] = "timeout"; return; }
        if (r.error) { results[id] = null; errors[id] = r.error; return; }
        results[id] = r;
      } catch (e) { results[id] = null; errors[id] = "exception: " + String((e && e.message) || e).slice(0, 80); }
    });
    try { console.log("[extract-full] n=" + cleanIds.length + " ok=" + cleanIds.filter((i) => results[i]).length); } catch (_) {}
    res.json({ ok: true, results, errors });
  } catch (e) {
    res.status(500).json({ ok: false, error: String((e && e.message) || e) });
  }
});

/* ============================================================
   استخراج تلقائي بالليل (من غير ما حد يفتح التطبيق)
   - Worker الشهادات بينده على POST /api/certificates/auto-run كل 5 دقايق بمفتاح سري (SERVER_KEY)
   - السيرفر بيجيب الشهادات الجديدة، يستخرج لوحاتها وأسماء مؤجريها، ويحفظ النتايج في Firestore
     (collection: certMetaDay ، مستند لكل يوم) والتطبيق بيقراها أول ما يفتح
   - لو SERVER_KEY مش متضاف في Variables: الـ endpoint مقفول تمامًا
   ============================================================ */
const crypto = require("crypto");
const SERVER_KEY = process.env.SERVER_KEY || "";
const FS_PROJECT = process.env.FIRESTORE_PROJECT || "jta-cloud-daeb1";
const FS_BASE = "https://firestore.googleapis.com/v1/projects/" + FS_PROJECT + "/databases/(default)/documents/certMetaDay/";
const AUTO_HOURS = 72;          // بنراجع آخر 72 ساعة
// مفيش حد لعدد الشهادات: الجولة بتستخرج كل اللي لقته لحد ما تخلّص.
// الحد الوحيد مهلة الطلب في Cloud Run (أقصاها ساعة -- لازم --timeout=3600): بنقف قبلها بـ 5 دقايق،
// واللي فضل (لو فضل) بيكمّل في الجولة اللي بعدها على طول.
const AUTO_MAX_PER_RUN = Number(process.env.AUTO_MAX_PER_RUN || 0) || Infinity;
const AUTO_BUDGET_MS = Math.max(60000, Number(process.env.AUTO_BUDGET_MS || 3300000));   // 55 دقيقة
const AUTO_FLUSH_MS = 30000;    // كل 30 ثانية: اللي اتقرا يتضاف للتقارير على طول (مايستناش آخر الجولة)
// كام شهادة بتتفتح في نفس الوقت في الجولة التلقائية (كانت 3 -> 120 شهادة بتاخد دقيقة ونص).
// الافتراضي 12 (محتاج --cpu 2 --memory 2Gi). ممكن تتغير من المتغير AUTO_CONCURRENCY من غير رفع كود.
const AUTO_CONCURRENCY = Math.max(1, Math.min(32, Number(process.env.AUTO_CONCURRENCY || 12)));
const AUTO_MAX_ATTEMPTS = 8;   // 20/12: كان 3 -- الشهادات اللي فشلت بالقارئ القديم تتقرا تاني بالجديد
const AUTO_VEH_ATTEMPTS = 2;    // محاولات قراية بيانات العربية (الهيكل/المصنع/الطراز/اللون) للشهادة
let autoRunning = false;
// 24/12 (جان): الاستخراج الفوري
// - AUTO_FAST_FIRST: الشهادة الجديدة بتتقري لوحتها وشركتها بس الأول (التقرير يطلع على طول)،
//   وبيانات العربية (للإكسيل) بتتقري في الجولة اللي بعدها (بعد دقيقة). AUTO_FAST_FIRST=0 يرجّع القديم.
// - autoRerun: لو الـWorker لقى شهادة جديدة والجولة لسه شغالة -> جولة تانية على طول بعد ما تخلص (بدل ما تستنى)
const AUTO_FAST_FIRST = String(process.env.AUTO_FAST_FIRST || "1") !== "0";
let autoRerun = false;
let gcpTok = { v: "", exp: 0 };

function keyEq(a, b) {
  const x = crypto.createHash("sha256").update(String(a)).digest();
  const y = crypto.createHash("sha256").update(String(b)).digest();
  return crypto.timingSafeEqual(x, y);
}

async function gcpToken() {
  if (gcpTok.v && Date.now() < gcpTok.exp) return gcpTok.v;
  const r = await fetch("http://metadata.google.internal/computeMetadata/v1/instance/service-accounts/default/token", { headers: { "Metadata-Flavor": "Google" } });
  if (!r.ok) throw new Error("metadata token HTTP " + r.status);
  const d = await r.json();
  gcpTok = { v: d.access_token, exp: Date.now() + Math.max(60, (d.expires_in || 600) - 120) * 1000 };
  return gcpTok.v;
}

function dayOf(f) {
  const t = Date.parse(f.createdTime || f.modifiedTime || "");
  return new Date(isNaN(t) ? Date.now() : t).toISOString().slice(0, 10); // يوم UTC
}

// بيرجع { id: { p, l, c, a } } لليوم ده
async function fsGetDay(day) {
  const r = await fetch(FS_BASE + day, { headers: { Authorization: "Bearer " + (await gcpToken()) } });
  if (r.status === 404) return {};
  if (!r.ok) throw new Error("firestore get HTTP " + r.status + " " + (await r.text()).slice(0, 150));
  const d = await r.json();
  const m = (((d.fields || {}).m || {}).mapValue || {}).fields || {};
  const out = {};
  for (const id of Object.keys(m)) {
    const cell = m[id] || {};
    // 21/12: الشكل الجديد = بيانات الشهادة كلها في string واحد (JSON) بدل 15 خانة متفهرسة.
    // بنقرا الاتنين عشان الشهادات القديمة اللي لسه بالشكل القديم تفضل تطلع صح.
    if (typeof cell.stringValue === "string") {
      out[id] = metaExpand(cell.stringValue);
      continue;
    }
    const f = (cell.mapValue || {}).fields || {};
    out[id] = {
      p: (f.p && f.p.stringValue) || "",
      l: (f.l && f.l.stringValue) || "",
      c: (f.c && f.c.stringValue) || "",
      a: Number((f.a && f.a.integerValue) || 0),
      v: (f.v && f.v.stringValue) || "",
      mk: (f.mk && f.mk.stringValue) || "",
      md: (f.md && f.md.stringValue) || "",
      co: (f.co && f.co.stringValue) || "",
      va: Number((f.va && f.va.integerValue) || 0),
      rp: (f.rp && f.rp.stringValue) || "",
      ra: Number((f.ra && f.ra.integerValue) || 0),
      vv: Number((f.vv && f.vv.integerValue) || 0),
      nm: (f.nm && f.nm.stringValue) || "",
      vr: Number((f.vr && f.vr.integerValue) || 0),
      r: (f.r && f.r.integerValue != null) ? Number(f.r.integerValue) : -1
    };
  }
  return out;
}

// بيانات شهادة واحدة <-> string (JSON). بنسيب الفاضي بره عشان نصغّر الحجم.
const META_KEYS = ["p","l","c","a","v","mk","md","co","va","rp","ra","vv","nm","vr","r"];
function metaExpand(str) {
  let o = {};
  try { o = JSON.parse(str) || {}; } catch (e) { o = {}; }
  return {
    p: o.p || "", l: o.l || "", c: o.c || "", a: Number(o.a || 0),
    v: o.v || "", mk: o.mk || "", md: o.md || "", co: o.co || "", va: Number(o.va || 0),
    rp: o.rp || "", ra: Number(o.ra || 0), vv: Number(o.vv || 0), nm: o.nm || "",
    vr: Number(o.vr || 0), r: (o.r == null ? -1 : Number(o.r))
  };
}
function metaCompact(e) {
  const o = {};
  for (const k of META_KEYS) {
    const v = e[k];
    if (k === "r") { if (v != null && v !== -1) o.r = v; continue; }
    if (typeof v === "number") { if (v) o[k] = v; }
    else if (v) o[k] = v;
  }
  return JSON.stringify(o);
}

async function fsSaveDay(day, entries) {
  const ids = Object.keys(entries);
  if (!ids.length) return;
  // 21/12: بنخزّن بيانات كل شهادة في string واحد (JSON) بدل 15 خانة متفهرسة.
  // ده بيقلّل عدد الفهارس ~15 ضعف، فمستند اليوم مهما كبر مابيعداش سقف الفهرسة (40 ألف)
  // اللي كان بيوقف الحفظ («too many index entries»). بنقرا اليوم كله ونمرج الجديد ونكتبه
  // كله تاني بالشكل المضغوط -- عشان الشهادات القديمة بالشكل القديم تتحوّل كمان وتفك الزحمة.
  const merged = await fsGetDay(day);
  for (const id of ids) merged[id] = entries[id];
  const fields = {};
  for (const id of Object.keys(merged)) fields[id] = { stringValue: metaCompact(merged[id]) };
  const r = await fetch(FS_BASE + day + "?updateMask.fieldPaths=m", {
    method: "PATCH",
    headers: { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" },
    body: JSON.stringify({ fields: { m: { mapValue: { fields } } } })
  });
  if (!r.ok) throw new Error("firestore save HTTP " + r.status + " " + (await r.text()).slice(0, 150));
}

/* ============================================================
   إشعارات الآيفون (Push) لحسابات الأدمن: "نزلت شهادات جديدة"
   - تطبيق الآيفون بيحفظ رقم الجهاز في users/{uid}.pushTokens (للأدمن بس)
   - بعد كل جولة auto-run: لو فيه شهادات أول مرة تتشاف -> إشعار لكل أجهزة الأدمن
   - محتاج 3 Variables في Cloud Run (من حساب Apple Developer):
       APNS_KEY     = محتوى ملف AuthKey_XXXX.p8 كامل
       APNS_KEY_ID  = Key ID (10 حروف)
       APNS_TEAM_ID = Team ID (10 حروف)
     ولو مش موجودين: الإشعارات بتتقفل بهدوء وكل حاجة تانية شغالة عادي.
   ============================================================ */
const http2 = require("http2");
const APNS_KEY = String(process.env.APNS_KEY || "").replace(/\\n/g, "\n").trim();
const APNS_KEY_ID = String(process.env.APNS_KEY_ID || "").trim();
const APNS_TEAM_ID = String(process.env.APNS_TEAM_ID || "").trim();
const APNS_TOPIC = String(process.env.APNS_TOPIC || "com.osos.app").trim();
const FS_DOCS = "https://firestore.googleapis.com/v1/projects/" + FS_PROJECT + "/databases/(default)/documents";
let apnsJwt = { v: "", at: 0 };

function b64url(buf) {
  return Buffer.from(buf).toString("base64").replace(/=+$/, "").replace(/\+/g, "-").replace(/\//g, "_");
}

function apnsAuth() {
  // Apple بتقبل نفس التوكن لحد ساعة -- بنجدده كل 40 دقيقة
  if (apnsJwt.v && Date.now() - apnsJwt.at < 40 * 60 * 1000) return apnsJwt.v;
  const head = b64url(JSON.stringify({ alg: "ES256", kid: APNS_KEY_ID }));
  const claims = b64url(JSON.stringify({ iss: APNS_TEAM_ID, iat: Math.floor(Date.now() / 1000) }));
  const sig = crypto.sign("sha256", Buffer.from(head + "." + claims), { key: APNS_KEY, dsaEncoding: "ieee-p1363" });
  apnsJwt = { v: head + "." + claims + "." + b64url(sig), at: Date.now() };
  return apnsJwt.v;
}

// اتصال واحد لكل سيرفر Apple (HTTP/2 بيبعت كتير على نفس الاتصال)
function apnsSession(host, cache) {
  let c = cache[host];
  if (c && !c.closed && !c.destroyed) return c;
  c = http2.connect("https://" + host);
  c.on("error", () => {});
  cache[host] = c;
  return c;
}

function apnsSendOne(host, token, payload, cache) {
  return new Promise((resolve) => {
    let done = false;
    const finish = (r) => { if (!done) { done = true; resolve(r); } };
    let req;
    try {
      req = apnsSession(host, cache).request({
        ":method": "POST",
        ":path": "/3/device/" + token,
        "authorization": "bearer " + apnsAuth(),
        "apns-topic": APNS_TOPIC,
        "apns-push-type": "alert",
        "apns-priority": "10",
        "content-type": "application/json"
      });
    } catch (e) { return finish({ status: 0, reason: String((e && e.message) || e) }); }
    let status = 0, body = "";
    req.on("response", (h) => { status = Number(h[":status"]) || 0; });
    req.setEncoding("utf8");
    req.on("data", (c) => { body += c; });
    req.on("end", () => {
      let reason = "";
      try { reason = (JSON.parse(body || "{}").reason) || ""; } catch (_) {}
      finish({ status, reason });
    });
    req.on("error", (e) => finish({ status: 0, reason: String((e && e.message) || e) }));
    req.setTimeout(15000, () => { try { req.close(); } catch (_) {} finish({ status: 0, reason: "timeout" }); });
    req.end(JSON.stringify(payload));
  });
}

// النسخة من المتجر/TestFlight بتستخدم سيرفر Apple الأساسي، ونسخة التجربة من Xcode بتستخدم sandbox
async function apnsSend(token, payload, cache) {
  let r = await apnsSendOne("api.push.apple.com", token, payload, cache);
  if (r.status === 400 && r.reason === "BadDeviceToken") r = await apnsSendOne("api.sandbox.push.apple.com", token, payload, cache);
  return r;
}

const apnsReady = () => !!(APNS_KEY && APNS_KEY_ID && APNS_TEAM_ID);

/* ---------- إشعارات الأندرويد (Firebase Cloud Messaging) ----------
   مش محتاجة أي مفتاح: السيرفر بيبعت بصلاحية حساب Cloud Run نفسه (نفس اللي بيكتب في Firestore) */
const FCM_URL = "https://fcm.googleapis.com/v1/projects/" + (process.env.FIRESTORE_PROJECT || "jta-cloud-daeb1") + "/messages:send";
async function fcmSend(token, payload) {
  const alert = ((payload && payload.aps) || {}).alert || {};
  const data = {};
  if (payload && payload.tab) data.tab = String(payload.tab);
  const message = {
    token,
    notification: { title: String(alert.title || "OS OS"), body: String(alert.body || "") },
    data,
    android: { priority: "HIGH", notification: { channel_id: "osos_alerts", sound: "default" } }
  };
  try {
    const r = await fetch(FCM_URL, {
      method: "POST",
      headers: { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" },
      body: JSON.stringify({ message })
    });
    if (r.ok) return { status: 200, reason: "" };
    const t = await r.text().catch(() => "");
    const gone = r.status === 404 || /UNREGISTERED|registration-token-not-registered|not a valid FCM registration token/i.test(t);
    return { status: r.status, reason: gone ? "Unregistered" : t.slice(0, 160) };
  } catch (e) {
    return { status: 0, reason: String((e && e.message) || e).slice(0, 160) };
  }
}
// في حاجة نقدر نبعت بيها؟ (الأندرويد دايمًا، والآيفون لما مفتاح Apple يتحط)
const pushReady = () => true;

// يبعت لقايمة أجهزة [{uid, token}] -- 20 مع بعض -- ويشيل الأرقام اللي Apple قالت إنها مبقتش شغالة
async function pushToDevices(list, payload) {
  const seen = new Set();
  list = list.filter((x) => x && x.token && !seen.has(x.token) && seen.add(x.token));
  if (!list.length) return { sent: 0, devices: 0 };
  const cache = {};
  let sent = 0, failed = 0, removed = 0;
  try {
    for (let i = 0; i < list.length; i += 20) {
      const part = list.slice(i, i + 20);
      const rs = await Promise.all(part.map((it) => it.p === "android"
        ? fcmSend(it.token, payload)
        : (apnsReady() ? apnsSend(it.token, payload, cache) : Promise.resolve({ status: -1, reason: "no apns key" }))));
      for (let k = 0; k < part.length; k++) {
        const r = rs[k], it = part[k];
        if (r.status === 200) { sent++; continue; }
        if (r.status === -1) continue;   // آيفون ومفتاح Apple لسه مش متحط
        failed++;
        if (r.status === 410 || r.reason === "Unregistered" || r.reason === "BadDeviceToken" || r.reason === "DeviceTokenNotForTopic") {
          await removePushToken(it.uid, it.token);
          removed++;
        } else {
          console.log("[push] fail " + r.status + " " + r.reason);
        }
      }
    }
  } finally {
    for (const h of Object.keys(cache)) { try { cache[h].close(); } catch (_) {} }
  }
  return { sent, failed, removed, devices: list.length };
}

function tokensOfDoc(doc) {
  const uid = String((doc && doc.name) || "").split("/").pop();
  const toks = ((((doc && doc.fields) || {}).pushTokens || {}).mapValue || {}).fields || {};
  const out = [];
  for (const tok of Object.keys(toks)) {
    const f = ((toks[tok] || {}).mapValue || {}).fields || {};
    const p = (f.p && f.p.stringValue) || "ios";
    if (p === "ios" && /^[0-9a-f]{32,200}$/i.test(tok)) out.push({ uid, token: tok, p });
    else if (p === "android" && /^[A-Za-z0-9_:\-]{32,400}$/.test(tok)) out.push({ uid, token: tok, p });
  }
  return out;
}

async function fsRunQuery(structuredQuery) {
  const r = await fetch(FS_DOCS + ":runQuery", {
    method: "POST",
    headers: { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" },
    body: JSON.stringify({ structuredQuery })
  });
  if (!r.ok) throw new Error("firestore query HTTP " + r.status + " " + (await r.text()).slice(0, 150));
  const rows = await r.json();
  return (Array.isArray(rows) ? rows : []).map((x) => x && x.document).filter(Boolean);
}

async function fsGetDoc(path) {
  const r = await fetch(FS_DOCS + "/" + path, { headers: { Authorization: "Bearer " + (await gcpToken()) } });
  if (r.status === 404) return null;
  if (!r.ok) throw new Error("firestore get HTTP " + r.status);
  return r.json();
}

const fv = (doc, k) => {
  const f = ((doc && doc.fields) || {})[k];
  if (!f) return undefined;
  if ("stringValue" in f) return f.stringValue;
  if ("booleanValue" in f) return f.booleanValue;
  if ("integerValue" in f) return Number(f.integerValue);
  if ("arrayValue" in f) return ((f.arrayValue || {}).values || []).map((v) => v.stringValue || "");
  if ("timestampValue" in f) return f.timestampValue;
  return undefined;
};

// أجهزة الأدمن: [{ uid, token }]
async function adminPushTokens() {
  const docs = await fsRunQuery({
    from: [{ collectionId: "users" }],
    where: { fieldFilter: { field: { fieldPath: "isAdmin" }, op: "EQUAL", value: { booleanValue: true } } }
  });
  return docs.flatMap(tokensOfDoc);
}

// رقم جهاز Apple قالت إنه مبقاش شغال (التطبيق اتمسح مثلاً) -> نشيله من الحساب
async function removePushToken(uid, tok) {
  const mask = "updateMask.fieldPaths=" + encodeURIComponent("pushTokens.`" + tok + "`");
  await fetch(FS_DOCS + "/users/" + encodeURIComponent(uid) + "?" + mask + "&currentDocument.exists=true", {
    method: "PATCH",
    headers: { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" },
    body: JSON.stringify({ fields: {} })
  }).catch(() => {});
}

async function pushNewCertsToAdmins(n) {
  if (!n) return { sent: 0 };
  if (!pushReady()) return { sent: 0, skipped: "no push" };
  return pushToDevices(await adminPushTokens(), {
    aps: { alert: { title: "📄 لوحات تثبيت جديدة (" + n + ")" }, sound: "default" },
    tab: "cert"
  });
}

/* ---------- حساب اللي بيكلّم السيرفر (من التطبيق) ----------
   التطبيق بيبعت Firebase ID token في Authorization، وإحنا بنتأكد منه عند Google */
const FB_API_KEY = String(process.env.FIREBASE_API_KEY || "AIzaSyBdV7HnjXHJfnvRCFVOcE1MMetCBov7-L8").trim();
async function uidFromReq(req) {
  const m = /^Bearer\s+(.+)$/i.exec(String(req.headers.authorization || ""));
  if (!m) return "";
  const r = await fetch("https://identitytoolkit.googleapis.com/v1/accounts:lookup?key=" + encodeURIComponent(FB_API_KEY), {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ idToken: m[1] })
  });
  if (!r.ok) return "";
  const d = await r.json().catch(() => null);
  return (d && Array.isArray(d.users) && d.users[0] && d.users[0].localId) || "";
}

// تسجيل/شيل رقم جهاز الآيفون للحساب (أي مشترك)
// POST /api/push/register  { token, on: true|false, label }
app.post("/api/push/register", async (req, res) => {
  try {
    const uid = await uidFromReq(req);
    if (!uid) return res.status(401).json({ ok: false, error: "auth" });
    const plat = String((req.body && req.body.platform) || "ios") === "android" ? "android" : "ios";
    const tok = plat === "android" ? String((req.body && req.body.token) || "") : String((req.body && req.body.token) || "").toLowerCase();
    if (plat === "ios" ? !/^[0-9a-f]{32,200}$/.test(tok) : !/^[A-Za-z0-9_:\-]{32,400}$/.test(tok)) return res.status(400).json({ ok: false, error: "token" });
    const on = !(req.body && req.body.on === false);
    const mask = "updateMask.fieldPaths=" + encodeURIComponent("pushTokens.`" + tok + "`") + "&currentDocument.exists=true";
    const body = on ? { fields: { pushTokens: { mapValue: { fields: { [tok]: { mapValue: { fields: {
      p: { stringValue: plat },
      at: { stringValue: new Date().toISOString() },
      label: { stringValue: String((req.body && req.body.label) || "").slice(0, 80) }
    } } } } } } } } : { fields: {} };
    const r = await fetch(FS_DOCS + "/users/" + encodeURIComponent(uid) + "?" + mask, {
      method: "PATCH",
      headers: { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" },
      body: JSON.stringify(body)
    });
    if (!r.ok) return res.status(500).json({ ok: false, error: "save HTTP " + r.status });
    res.json({ ok: true, push: plat === "android" ? true : apnsReady() });
  } catch (e) {
    res.status(500).json({ ok: false, error: String((e && e.message) || e).slice(0, 200) });
  }
});

// إشعار الإدارة الجديد -> ستارة الآيفون للمشتركين اللي اتحددوا (أو للكل)
// POST /api/push/post  { id }   (الأدمن بس)
app.post("/api/push/post", async (req, res) => {
  try {
    const uid = await uidFromReq(req);
    if (!uid) return res.status(401).json({ ok: false, error: "auth" });
    const me = await fsGetDoc("users/" + encodeURIComponent(uid));
    if (!me || fv(me, "isAdmin") !== true) return res.status(403).json({ ok: false, error: "admin only" });
    const id = String((req.body && req.body.id) || "");
    if (!/^[\w-]{1,80}$/.test(id)) return res.status(400).json({ ok: false, error: "id" });
    const post = await fsGetDoc("announcements/" + id);
    if (!post) return res.status(404).json({ ok: false, error: "post not found" });
    if (fv(post, "pushedAt")) return res.json({ ok: true, skipped: "already sent" });
    if (!pushReady()) return res.json({ ok: true, sent: 0, skipped: "no push" });

    // نعلّم الإشعار إنه اتبعت الأول (عشان مايتبعتش مرتين لو الطلب اتكرر)
    await fetch(FS_DOCS + "/announcements/" + id + "?updateMask.fieldPaths=pushedAt&currentDocument.exists=true", {
      method: "PATCH",
      headers: { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" },
      body: JSON.stringify({ fields: { pushedAt: { stringValue: new Date().toISOString() } } })
    });

    const report = fv(post, "report") === true;
    const masked = fv(post, "masked") === true;
    const text = String(fv(post, "text") || "");
    const companies = fv(post, "companies") || [];
    const payload = report
      ? { aps: { alert: { title: "📊 تقرير يومي جديد: " + companies.join("، "), body: "افتح شاشة الشهادات ← التقارير اليومية" }, sound: "default" }, tab: "reports" }
      : { aps: { alert: { title: "📢 إشعار من الإدارة", body: masked ? "وصل إشعار جديد من الإدارة — افتح التطبيق لعرضه" : text.slice(0, 400) }, sound: "default" } };

    // المستلمين: الكل، أو الحسابات اللي الأدمن اختارها (+ الأدمن بيشوف كل الإشعارات)
    let docs;
    if (fv(post, "audience") === "some") {
      const targets = (fv(post, "targets") || []).filter(Boolean).slice(0, 500);
      docs = [];
      for (let i = 0; i < targets.length; i += 10) {
        const part = await Promise.all(targets.slice(i, i + 10).map((t) => fsGetDoc("users/" + encodeURIComponent(t)).catch(() => null)));
        docs.push(...part.filter(Boolean));
      }
    } else {
      docs = await fsRunQuery({ from: [{ collectionId: "users" }], select: { fields: [{ fieldPath: "pushTokens" }, { fieldPath: "status" }] } });
    }
    docs = docs.filter((d) => fv(d, "status") !== "paused");
    const out = await pushToDevices(docs.flatMap(tokensOfDoc), payload);
    res.json(Object.assign({ ok: true }, out));
  } catch (e) {
    res.status(500).json({ ok: false, error: String((e && e.message) || e).slice(0, 200) });
  }
});

/* ============================================================
   التقرير اليومي التلقائي
   كل شهادة جديدة اتقرا رقم لوحتها واسم الشركة المؤجرة بتاعتها، بتنضاف لوحتها لتقرير الشركة دي
   في «التقارير اليومية» للمشتركين على طول (من غير ما الأدمن يعمل حاجة).
   - الشركة اللي اسمها في قايمة شركات التقارير بتنضاف لنفس كارتها (مع تقارير الأدمن).
   - أي شركة تانية ليها كارت باسمها.
   - الشهادة اللي اسم شركتها مااتقراش: مابتدخلش تقرير (بتفضل في شاشة الشهادات بس).
   AUTO_REPORTS=0 في Cloud Run بيقفل الخاصية دي.
   ============================================================ */
const AUTO_REPORTS = String(process.env.AUTO_REPORTS || "1") !== "0";
// نفس قايمة التطبيق (index.html: REPORT_COMPANIES)
const REPORT_COMPANIES = ["البنك الأهلي السعودي", "شركة الجبر للتمويل", "شركة راية للتمويل", "مصرف الراجحي", "شركة عبداللطيف جميل المتحدة", "شركة التيسير العربية للتمويل", "الفرنسي للتأجير", "شركة إيجارة للتمويل", "بنك البلاد", "الإمارات", "تأجير تمويلي", "جبر تمويلي", "بنك الرياض", "مصرف الإنماء", "بنك الجزيرة", "البنك العربي الوطني", "شركة امكان للتمويل"];

// الاسم الرسمي في الشهادة -> كارت الشركة في التقارير
const REPORT_ALIASES = [
  ["الراجحي", "مصرف الراجحي"],   // "شركة الراجحي المصرفية للاستثمار" = مصرف الراجحي
  // «تمويل الأولى»: الـ PDF بيطلّع «لا» مقلوبة والـ «ى» بتضيع -> «تمويل االول»
  ["تمويل االول", "تمويل الأولى"],
  ["تمويل االوىل", "تمويل الأولى"],   // ده اللي السيرفر بيقراه فعلًا (certMetaDay 9/11)
  ["تمويل الاول", "تمويل الأولى"]
];

function coNorm(s) {
  return String(s || "")
    .replace(/[ً-ٰٟـ]/g, "")
    .replace(/[أإآ]/g, "ا").replace(/ة/g, "ه").replace(/ى/g, "ي")
    .replace(/(^|\s)شركه(?=\s|$)/g, " ")
    .replace(/\s+/g, "");
}

// اسم الشركة في التقرير: لو الاسم المقروء هو واحدة من شركات القايمة -> اسمها في القايمة (عشان كارت واحد)
function reportCompanyOf(lessor) {
  const raw = String(lessor || "").replace(/\s+/g, " ").trim();
  if (!raw) return "";
  const n = coNorm(raw);
  if (n.length < 3) return "";
  // أسماء رسمية مختلفة عن اسم الكارت (متأكدين منها)
  for (const [k, co] of REPORT_ALIASES) if (n.includes(coNorm(k))) return co;
  let best = "", bestLen = 0;
  for (const c of REPORT_COMPANIES) {
    const cn = coNorm(c);
    if (cn.length < 4) continue;
    if (n === cn || n.includes(cn) || (cn.includes(n) && n.length >= 6)) {
      if (cn.length > bestLen) { best = c; bestLen = cn.length; }
    }
  }
  return best || raw;
}

// اللوحات اللي موجودة فعلاً في التقارير اليومية (آخر 24 ساعة) -> مانعملش بيها تقرير ولا إشعار تاني
async function recentReportPlateKeys() {
  const have = new Set();
  const since = Date.now() - AUTO_REPORT_MAX_AGE_MS;
  const docs = await fsRunQuery({
    from: [{ collectionId: "announcements" }],
    where: { fieldFilter: { field: { fieldPath: "report" }, op: "EQUAL", value: { booleanValue: true } } }
  });
  for (const d of docs) {
    const idN = Number(fv(d, "id"));
    const t = isFinite(idN) && idN > 1e12 ? idN : (Date.parse(fv(d, "createdAt") || "") || 0);
    if (t && t < since) continue;
    String(fv(d, "text") || "").split(/\r?\n/).forEach((l) => { const k = plateKeyLoose(l.trim()); if (k) have.add(k); });
  }
  return have;
}

// 21/12 (جان): certAtByCo = الشركة -> وقت نزول أقدم شهادة في الإضافة دي (ms). التطبيق بيعدّ الـ 24 ساعة منه
// (مش من وقت عمل التقرير) عشان التقرير اليومي يختفي مع شهاداته في نفس الميعاد.
async function createAutoReports(byCompany, certAtByCo) {
  const cosIn = Object.keys(byCompany);
  if (!cosIn.length) return { reports: 0, handled: true };
  // نشيل اللوحات اللي اتكتبت قبل كده (نسخة تانية من نفس الشهادة «(1).pdf» أو اترفعت تاني)
  const have = await recentReportPlateKeys();
  // اللوحات اللي نزلت في إحالة الأدمن (آخر 30 يوم) مابتدخلش التقارير خالص -- إلا اللي الأدمن رجّعها بإيده
  let refMem = new Map(), refExempt = new Set();
  try { refMem = await refMemLoad(false); refExempt = await refExemptKeys(); } catch (e) {}
  let inRef = 0;
  const fresh = {};   // الشركة -> اللوحات الجديدة بس
  let dup = 0;
  for (const co of cosIn) {
    const seenHere = new Set();
    for (const p of byCompany[co] || []) {
      if (!p) continue;
      const k = plateKeyLoose(p) || String(p).replace(/\s+/g, "");
      if (seenHere.has(k)) continue;
      seenHere.add(k);
      if (have.has(k)) { dup++; continue; }
      if (refMem.has(k) && !refExempt.has(k)) { inRef++; continue; }
      have.add(k);
      (fresh[co] = fresh[co] || []).push(p);
    }
  }
  const cos = Object.keys(fresh);
  if (inRef) console.log("[auto-report] skipped (in referral memory): " + inRef);
  if (!cos.length) return { reports: 0, dup, inRef, handled: true };   // مفيش جديد -> لا تقرير ولا إشعار
  const base = Date.now();
  let made = 0;
  const madeCos = [];
  for (let i = 0; i < cos.length; i++) {
    const co = cos[i];
    const plates = fresh[co];
    const id = String(base + i);
    const fields = {
      text: { stringValue: plates.join("\n") },
      id: { stringValue: id },
      showClose: { booleanValue: true },
      showSort: { booleanValue: true },
      masked: { booleanValue: false },
      showNote: { booleanValue: true },
      report: { booleanValue: true },
      auto: { booleanValue: true },
      companies: { arrayValue: { values: [{ stringValue: co }] } },
      audience: { stringValue: "all" },
      targets: { arrayValue: { values: [] } },
      targetNames: { arrayValue: { values: [] } },
      pushPending: { booleanValue: true },   // الإشعار بيطلع بعد ما السيرفر يخلّص كل الشهادات (pushPendingReports)
      createdAt: { timestampValue: new Date().toISOString() }
    };
    const ca = certAtByCo && Number(certAtByCo[co]);
    if (ca && isFinite(ca) && ca > 1e12 && ca <= Date.now()) fields.certAt = { integerValue: String(Math.round(ca)) };
    const r = await fetch(FS_DOCS + "/announcements/" + id + "?currentDocument.exists=false", {
      method: "PATCH",
      headers: { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" },
      body: JSON.stringify({ fields })
    });
    if (r.ok) { made++; madeCos.push(co); }
    else console.log("[auto-report] save HTTP " + r.status + " " + (await r.text()).slice(0, 150));
  }
  return { reports: made, companies: cos.length, dup, handled: made === cos.length };
}

// بعد ما السيرفر يخلّص كل الشهادات اللي عنده: إشعار واحد بكل اللي اتضاف من آخر إشعار
// (التقارير اللي لسه pushPending=true)، وبعدها بتتعلّم إنها اتبلّغت. لو شغالين على 500 شهادة مايطلعش إشعار كل شوية.
async function pushPendingReports() {
  const docs = await fsRunQuery({
    from: [{ collectionId: "announcements" }],
    where: { fieldFilter: { field: { fieldPath: "pushPending" }, op: "EQUAL", value: { booleanValue: true } } }
  });
  if (!docs.length) return { pending: 0 };
  const byCo = {}, seenK = new Set();
  docs.sort((x, y) => String(fv(x, "id") || "").localeCompare(String(fv(y, "id") || ""), undefined, { numeric: true }));
  for (const d of docs) {
    const co = (fv(d, "companies") || [])[0] || "";
    String(fv(d, "text") || "").split(/\r?\n/).map((l) => l.trim()).filter(Boolean).forEach((pl) => {
      const k = co + "|" + (plateKeyLoose(pl) || pl.replace(/\s+/g, ""));
      if (seenK.has(k)) return;
      seenK.add(k);
      (byCo[co] = byCo[co] || []).push(pl);
    });
  }
  let push = null;
  const groups = Object.keys(byCo).map((co) => ({ co, plates: byCo[co] })).filter((g) => g.plates.length);
  if (groups.length && pushReady()) {
    try {
      const msg = reportPushText(groups);
      let users = await fsRunQuery({ from: [{ collectionId: "users" }], select: { fields: [{ fieldPath: "pushTokens" }, { fieldPath: "status" }] } });
      users = users.filter((d) => fv(d, "status") !== "paused");
      push = await pushToDevices(users.flatMap(tokensOfDoc), {
        aps: { alert: { title: msg.title, body: msg.body }, sound: "default" },
        tab: "reports"   // الضغط على الإشعار بيفتح «التقارير اليومية» على طول
      });
    } catch (e) { push = { error: String((e && e.message) || e).slice(0, 150) }; }
  }
  // نعلّمهم «اتبلّغوا» (حتى لو الإشعار مااتبعتش، علشان التقارير تظهر في التطبيق ومانفضلش نحاول)
  const now = new Date().toISOString();
  for (const d of docs) {
    try {
      await fetch("https://firestore.googleapis.com/v1/" + d.name + "?updateMask.fieldPaths=pushPending&updateMask.fieldPaths=pushedAt&currentDocument.exists=true", {
        method: "PATCH",
        headers: { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" },
        body: JSON.stringify({ fields: { pushPending: { booleanValue: false }, pushedAt: { stringValue: now } } })
      });
    } catch (e) {}
  }
  return { pending: docs.length, companies: groups.length, plates: groups.reduce((n, g) => n + g.plates.length, 0), push };
}

// نص الإشعار: «📊 جديد في التقارير اليومية: 5 لوحات» + «تمويل +3، إجارة +2» + أول اللوحات
function reportPushText(groups) {
  const total = groups.reduce((n, g) => n + g.plates.length, 0);
  const per = groups.map((g) => g.co + ": " + g.plates.length).join("، ");
  const all = groups.flatMap((g) => g.plates);
  const show = all.slice(0, 6).join(" ، ");
  const more = all.length > 6 ? " … و" + (all.length - 6) + " كمان" : "";
  return {
    title: "📊 جديد في التقارير اليومية: " + total + (total === 1 ? " لوحة" : total <= 10 ? " لوحات" : " لوحة"),
    body: per + "\n" + show + more
  };
}

function needsOpenName(name) { return /^\s*(repo|crn|arn)/i.test(String(name || "")); }

// ملف اسمه رقم لوحة ("ابح 1234.pdf" أو "ABC 1234.pdf") -> اللوحة بالعربي، وإلا ""
function plateFromFileName(name) {
  // «د ص ط 5508 (1).pdf»: الـ (1) اللي بيضيفها الموبايل لما الملف يتنزل مرتين بنشيلها
  let n = String(name || "").replace(/\.pdf$/i, "").replace(/\s*\(\d{1,3}\)\s*$/, "").replace(/[_\-]+/g, " ").replace(/\s+/g, " ").trim();
  n = englishPlateToArabic(n);
  let m = n.match(/^([\u0621-\u064A])\s?([\u0621-\u064A])\s?([\u0621-\u064A])\s?(\d{1,4})$/);
  if (m) return m[1] + m[2] + m[3] + " " + m[4];
  // «9272 د ه أ.pdf»: الرقم الأول (زي ما التطبيق بيقراه بالظبط)
  m = n.match(/^(\d{1,4})\s?([\u0621-\u064A])\s?([\u0621-\u064A])\s?([\u0621-\u064A])$/);
  return m ? (m[2] + m[3] + m[4] + " " + m[1]) : "";
}

const AUTO_REPORT_MAX_AGE_MS = 24 * 3600 * 1000;   // التقرير اليومي: شهادات آخر 24 ساعة بس

/* ============================================================
   «الشهادات اللي منزلتش في الإحالات»: الأدمن الرئيسي محمّل ملف إحالة ولقى فيه لوحات من التقرير،
   التطبيق بيبعتها هنا والسيرفر بيشيلها من التقارير نهائي (عند كل الناس).
   - الأدمن الرئيسي بس (isAdmin)
   - بيشيل بس اللوحات اللي اتبعتت، من التقرير اليومي و«الشهادات اللي منزلتش» الاتنين
   - الإحالة = ملفات الإحالة + اللوحات الملصوقة في كارت البحث (زرار الفرز)
   - بيتسجّل مين شال إيه في reportRefPurgeLog
   ============================================================ */
function plateKeyLoose(s) {
  let n = String(s || "")
    .replace(/[٠-٩]/g, (d) => String(d.charCodeAt(0) - 0x0660))
    .replace(/[۰-۹]/g, (d) => String(d.charCodeAt(0) - 0x06F0))
    .replace(/[ً-ٰٟـ]/g, "")
    .replace(/[أإآ]/g, "ا").replace(/ة/g, "ه").replace(/ى/g, "ي")
    .replace(/[\s,،\-_.]+/g, "");
  const m = n.match(/^([^\d]+)(\d{1,4})$/);
  if (!m) return "";
  return m[1] + m[2].padStart(4, "0");
}

app.post("/api/reports/referral-hit", async (req, res) => {
  try {
    const uid = await uidFromReq(req);
    if (!uid) return res.status(401).json({ ok: false, error: "auth" });
    const me = await fsGetDoc("users/" + encodeURIComponent(uid));
    // الأدمن الرئيسي بس هو اللي إحالته بتمسح من التقارير عند الكل
    if (!me || fv(me, "isAdmin") !== true) return res.status(403).json({ ok: false, error: "admin only" });
    const sent = Array.isArray(req.body && req.body.plates) ? req.body.plates.slice(0, 3000) : [];
    const keys = new Set(sent.map(plateKeyLoose).filter(Boolean));
    // اللوحات اللي الأدمن رجّعها (restore-purged) ماتتمسحش تاني بالإحالة لحد ما مدتها تخلص
    (await refExemptKeys()).forEach((k) => keys.delete(k));
    if (!keys.size) return res.json({ ok: true, removed: 0 });

    const docs = await fsRunQuery({
      from: [{ collectionId: "announcements" }],
      where: { fieldFilter: { field: { fieldPath: "report" }, op: "EQUAL", value: { booleanValue: true } } }
    });
    let removed = 0, touched = 0;
    const removedPlates = [];
    for (const d of docs) {
      const id = String(d.name || "").split("/").pop();
      const t = Number(fv(d, "id") || id);
      if (!(isFinite(t) && t > 1e12)) continue;   // اليومي و«الشهادات اللي منزلتش» الاتنين
      const text = String(fv(d, "text") || "");
      const lines = text.split(/\r?\n/);
      const keep = lines.filter((l) => {
        const k = plateKeyLoose(l.trim());
        if (k && keys.has(k)) { removedPlates.push(l.trim()); return false; }
        return true;
      });
      if (keep.length === lines.length) continue;
      removed += lines.length - keep.length;
      touched++;
      const hdr = { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" };
      const docUrl = FS_DOCS + "/announcements/" + encodeURIComponent(id);
      if (keep.some((l) => /\d/.test(l))) {
        await fetch(docUrl + "?updateMask.fieldPaths=text&currentDocument.exists=true", {
          method: "PATCH", headers: hdr, body: JSON.stringify({ fields: { text: { stringValue: keep.join("\n").trim() } } })
        });
      } else {
        await fetch(docUrl, { method: "DELETE", headers: hdr });
      }
    }
    if (removed) {
      const logId = Date.now() + "-" + uid.slice(0, 8);
      await fetch(FS_DOCS + "/reportRefPurgeLog/" + logId, {
        method: "PATCH",
        headers: { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" },
        body: JSON.stringify({ fields: {
          uid: { stringValue: uid },
          email: { stringValue: String(fv(me, "email") || "") },
          plates: { arrayValue: { values: removedPlates.slice(0, 500).map((x) => ({ stringValue: x })) } },
          at: { timestampValue: new Date().toISOString() }
        } })
      }).catch(() => {});
    }
    res.json({ ok: true, removed, reports: touched });
  } catch (e) {
    res.status(500).json({ ok: false, error: String((e && e.message) || e).slice(0, 200) });
  }
});

/* ============================================================
   استرجاع اللوحات اللي اتشالت من التقارير بالإحالة/الفرز بالغلط: POST /api/reports/restore-purged {hours}
   - الأدمن الرئيسي بس
   - بيقرا reportRefPurgeLog آخر N ساعة (الافتراضي 12، أقصى 48) ويرجّع السطور في تقرير يومي جديد لكل شركة
   - الشركة بتتعرف من بيانات الشهادة (certMetaDay)، واللي مالهاش بيانات بتنزل تحت «مسترجعة»
   - مابيكررش لوحة موجودة في تقرير دلوقتي، ومن غير إشعار
   - اللوحات المسترجعة بتتسجّل في reportRefExempt/current عشان الإحالة ماتمسحهاش تاني (48 ساعة)
   ============================================================ */
const REF_EXEMPT_MS = 48 * 3600 * 1000;
/* ============================================================
   «ذاكرة الإحالة» على السيرفر: كل لوحات الإحالة اللي الأدمن الرئيسي حمّلها (آخر 30 يوم)
   - التطبيق بيرفعها لما الأدمن يحمّل إحالة (أرقام اللوحات بس)
   - الاستخراج التلقائي (كل 5 دقايق) مابيحطش في التقارير أي لوحة موجودة فيها
     -> الشهادة اللي تنزل بعد الإحالة بساعة أو يومين بتتشال لوحدها، حتى لو التطبيق مقفول أو الإحالة اتغيّرت
   - كل لوحة بتفضل 30 يوم من آخر مرة ظهرت في إحالة
   - ومعاها لوحات ملف التشيك بتاع الأدمن (شهادة لوحتها في التشيك = مش جديدة -> ماتدخلش التقرير)
   - متقسمة على 64 مستند (refMemory/b0..b63) عشان حجم المستند الواحد
   ============================================================ */
const REF_MEM_DAYS = 30;
const REF_MEM_BUCKETS = 64;   // الإحالة + ملف التشيك ممكن يبقوا مئات الآلاف
let refMemCache = { map: null, at: 0 };
function refMemBucket(k) { let h = 0; for (let i = 0; i < k.length; i++) h = (h * 31 + k.charCodeAt(i)) >>> 0; return h % REF_MEM_BUCKETS; }
async function refMemReadBucket(b) {
  try {
    const d = await fsGetDoc("refMemory/b" + b);
    const raw = d ? fv(d, "d") : "";
    const o = raw ? JSON.parse(raw) : {};
    return o && typeof o === "object" ? o : {};
  } catch (e) { return null; }   // null = ماقدرناش نقرا (مانكتبش فوقه)
}
async function refMemLoad(force) {
  if (!force && refMemCache.map && Date.now() - refMemCache.at < 10 * 60 * 1000) return refMemCache.map;
  const minT = Date.now() - REF_MEM_DAYS * 86400000;
  const map = new Map();
  const parts = await Promise.all(Array.from({ length: REF_MEM_BUCKETS }, (_, b) => refMemReadBucket(b)));
  parts.forEach((o) => { if (o) Object.keys(o).forEach((k) => { if (o[k] >= minT) map.set(k, o[k]); }); });
  refMemCache = { map, at: Date.now() };
  return map;
}
async function refMemAdd(keys) {
  const now = Date.now(), minT = now - REF_MEM_DAYS * 86400000;
  const by = {};
  keys.forEach((k) => { const b = refMemBucket(k); (by[b] = by[b] || []).push(k); });
  let added = 0;
  for (const b of Object.keys(by)) {
    const o = await refMemReadBucket(b);
    if (o === null) throw new Error("refMemory read failed");
    Object.keys(o).forEach((k) => { if (!(o[k] >= minT)) delete o[k]; });   // اللي عدّى عليه 30 يوم يتشال
    by[b].forEach((k) => { if (!o[k]) added++; o[k] = now; });
    const r = await fetch(FS_DOCS + "/refMemory/b" + b, {
      method: "PATCH",
      headers: { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" },
      body: JSON.stringify({ fields: { d: { stringValue: JSON.stringify(o) }, at: { timestampValue: new Date().toISOString() } } })
    });
    if (!r.ok) throw new Error("refMemory write HTTP " + r.status);
  }
  refMemCache = { map: null, at: 0 };
  return added;
}
// الأدمن الرئيسي بيرفع لوحات الإحالة + ملف التشيك: POST /api/reports/ref-memory { keys: [...] } (لحد 20000 في الطلب)
app.post("/api/reports/ref-memory", async (req, res) => {
  try {
    const uid = await uidFromReq(req);
    if (!uid) return res.status(401).json({ ok: false, error: "auth" });
    const me = await fsGetDoc("users/" + encodeURIComponent(uid));
    if (!me || fv(me, "isAdmin") !== true) return res.status(403).json({ ok: false, error: "admin only" });
    const sent = Array.isArray(req.body && req.body.keys) ? req.body.keys.slice(0, 20000) : [];
    const keys = Array.from(new Set(sent.map(plateKeyLoose).filter(Boolean)));
    if (!keys.length) return res.json({ ok: true, added: 0 });
    const added = await refMemAdd(keys);
    res.json({ ok: true, added, received: keys.length });
  } catch (e) {
    res.status(500).json({ ok: false, error: String((e && e.message) || e).slice(0, 200) });
  }
});

async function refExemptKeys() {
  try {
    const d = await fsGetDoc("reportRefExempt/current");
    if (!d) return new Set();
    const until = Date.parse(fv(d, "until") || "") || 0;
    if (until < Date.now()) return new Set();
    return new Set((fv(d, "keys") || []).filter(Boolean));
  } catch (e) { return new Set(); }
}

app.post("/api/reports/restore-purged", async (req, res) => {
  try {
    const uid = await uidFromReq(req);
    if (!uid) return res.status(401).json({ ok: false, error: "auth" });
    const me = await fsGetDoc("users/" + encodeURIComponent(uid));
    if (!me || fv(me, "isAdmin") !== true) return res.status(403).json({ ok: false, error: "admin only" });
    const hours = Math.max(1, Math.min(48, Number((req.body && req.body.hours) || 12) || 12));
    const dry = !!(req.body && req.body.dry);
    const since = Date.now() - hours * 3600000;

    // 1) السطور اللي اتشالت
    const logs = await fsRunQuery({
      from: [{ collectionId: "reportRefPurgeLog" }],
      where: { fieldFilter: { field: { fieldPath: "at" }, op: "GREATER_THAN_OR_EQUAL", value: { timestampValue: new Date(since).toISOString() } } }
    });
    const lines = new Map();   // key -> السطر زي ما كان
    for (const d of logs) for (const l of (fv(d, "plates") || [])) {
      const t = String(l || "").trim();
      const k = plateKeyLoose(t);
      if (k && !lines.has(k)) lines.set(k, t);
    }
    if (!lines.size) return res.json({ ok: true, logs: logs.length, plates: 0, made: 0, companies: [] });

    // 2) اللي موجود في تقرير دلوقتي -> مانكررهوش
    const have = new Set();
    const rdocs = await fsRunQuery({
      from: [{ collectionId: "announcements" }],
      where: { fieldFilter: { field: { fieldPath: "report" }, op: "EQUAL", value: { booleanValue: true } } }
    });
    for (const d of rdocs) String(fv(d, "text") || "").split(/\r?\n/).forEach((l) => { const k = plateKeyLoose(l.trim()); if (k) have.add(k); });
    let skippedHave = 0;
    for (const k of Array.from(lines.keys())) if (have.has(k)) { lines.delete(k); skippedHave++; }

    // 3) الشركة من بيانات الشهادات (آخر 4 أيام)
    const coOf = new Map();
    try {
      const lr = await fetch(CERT_DOWNLOAD_BASE + "/api/certificates/recent?hours=96&limit=3000", { headers: { "X-Server-Key": SERVER_KEY } });
      const ld = await lr.json().catch(() => null);
      const files = (ld && Array.isArray(ld.files)) ? ld.files.filter((f) => f && f.id) : [];
      const days = {};
      for (const f of files) { const d = dayOf(f); (days[d] = days[d] || []).push(f); }
      for (const d of Object.keys(days)) {
        const st = await fsGetDay(d);
        for (const f of days[d]) {
          const e = st[f.id];
          if (!e || !e.p || !e.l) continue;
          const k = plateKeyLoose(e.p);
          if (k && lines.has(k) && !coOf.has(k)) { const co = reportCompanyOf(e.l); if (co) coOf.set(k, co); }
        }
      }
    } catch (e) { console.log("[restore-purged] meta " + String((e && e.message) || e).slice(0, 120)); }

    const by = {};
    for (const [k, t] of lines) { const co = coOf.get(k) || "مسترجعة"; (by[co] = by[co] || []).push(t); }
    const summary = Object.keys(by).map((co) => ({ company: co, plates: by[co].length }));
    if (dry) return res.json({ ok: true, dry: true, logs: logs.length, plates: lines.size, skippedHave, companies: summary });

    // 4) تقرير يومي جديد لكل شركة (وقته دلوقتي -> يفضل 24 ساعة)، من غير إشعار
    let made = 0;
    const base = Date.now();
    const cos = Object.keys(by);
    for (let i = 0; i < cos.length; i++) {
      const id = String(base + i);
      const fields = {
        text: { stringValue: by[cos[i]].join("\n") },
        id: { stringValue: id },
        showClose: { booleanValue: true }, showSort: { booleanValue: true }, masked: { booleanValue: false }, showNote: { booleanValue: true },
        report: { booleanValue: true }, auto: { booleanValue: true }, restored: { booleanValue: true },
        companies: { arrayValue: { values: [{ stringValue: cos[i] }] } },
        audience: { stringValue: "all" },
        targets: { arrayValue: { values: [] } }, targetNames: { arrayValue: { values: [] } },
        createdAt: { timestampValue: new Date().toISOString() }
      };
      const r = await fetch(FS_DOCS + "/announcements/" + id + "?currentDocument.exists=false", {
        method: "PATCH",
        headers: { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" },
        body: JSON.stringify({ fields })
      });
      if (r.ok) made++;
      else console.log("[restore-purged] save HTTP " + r.status + " " + (await r.text()).slice(0, 150));
    }

    // 5) الإحالة ماتمسحهمش تاني لمدة 48 ساعة
    const ex = await refExemptKeys();
    for (const k of lines.keys()) ex.add(k);
    await fetch(FS_DOCS + "/reportRefExempt/current", {
      method: "PATCH",
      headers: { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" },
      body: JSON.stringify({ fields: {
        keys: { arrayValue: { values: Array.from(ex).slice(-5000).map((x) => ({ stringValue: x })) } },
        until: { timestampValue: new Date(Date.now() + REF_EXEMPT_MS).toISOString() },
        by: { stringValue: uid }
      } })
    }).catch(() => {});
    console.log("[restore-purged] " + JSON.stringify({ hours, logs: logs.length, made, summary, skippedHave }));
    res.json({ ok: true, logs: logs.length, plates: lines.size, made, skippedHave, companies: summary, keys: Array.from(lines.keys()) });
  } catch (e) {
    res.status(500).json({ ok: false, error: String((e && e.message) || e).slice(0, 200) });
  }
});

// استرجاع التقارير التلقائية اللي اتمسحت بالغلط (مرة واحدة): POST /api/reports/rebuild-auto
// بالمفتاح السري. ?dry=1 بيعرض الأعداد بس من غير ما يكتب حاجة. ?since=ISO (الافتراضي بداية التقارير التلقائية)
// بيرجّع لوحات الشهادات (لوحة + شركة) من certMetaDay، ومابيكررش أي لوحة موجودة في تقرير دلوقتي. من غير إشعار.
app.post("/api/reports/rebuild-auto", async (req, res) => {
  if (!SERVER_KEY || !keyEq(req.headers["x-server-key"] || "", SERVER_KEY)) return res.status(403).json({ ok: false, error: "forbidden" });
  try {
    const dry = String(req.query.dry || "") === "1";
    const since = Date.parse(String(req.query.since || "2026-11-07T07:30:00Z"));
    if (!isFinite(since)) return res.status(400).json({ ok: false, error: "bad since" });
    const hours = Math.min(96, Math.ceil((Date.now() - since) / 3600000) + 1);
    const serverHdr = { "X-Server-Key": SERVER_KEY };
    const lr = await fetch(CERT_DOWNLOAD_BASE + "/api/certificates/recent?hours=" + hours + "&limit=3000", { headers: serverHdr });
    const ld = await lr.json().catch(() => null);
    if (!lr.ok || !ld || ld.ok === false) throw new Error("list failed: HTTP " + lr.status);
    const files = (Array.isArray(ld.files) ? ld.files : []).filter((f) => {
      const t = Date.parse(f && (f.createdTime || f.modifiedTime) || "");
      return f && f.id && isFinite(t) && t >= since;
    });
    const days = {};
    for (const f of files) { const d = dayOf(f); (days[d] = days[d] || []).push(f); }
    // اللوحات الموجودة في أي تقرير دلوقتي (يومي أو اللي منزلتش) -> مانكررهاش
    const have = new Set();
    const docs = await fsRunQuery({
      from: [{ collectionId: "announcements" }],
      where: { fieldFilter: { field: { fieldPath: "report" }, op: "EQUAL", value: { booleanValue: true } } }
    });
    for (const d of docs) String(fv(d, "text") || "").split(/\r?\n/).forEach((l) => { const k = plateKeyLoose(l.trim()); if (k) have.add(k); });
    const by = {};   // الشركة -> { plates: Map(key->plate), newest }
    let withMeta = 0, skippedHave = 0;
    for (const d of Object.keys(days)) {
      const st = await fsGetDay(d);
      for (const f of days[d]) {
        const e = st[f.id];
        if (!e || !e.p || !e.l) continue;
        withMeta++;
        const k = plateKeyLoose(e.p);
        if (!k) continue;
        if (have.has(k)) { skippedHave++; continue; }
        const co = reportCompanyOf(e.l);
        if (!co) continue;
        const g = by[co] = by[co] || { plates: new Map(), newest: 0 };
        g.plates.set(k, e.p);
        g.newest = Math.max(g.newest, Date.parse(f.createdTime || f.modifiedTime || "") || 0);
      }
    }
    const summary = Object.keys(by).map((co) => ({ company: co, plates: by[co].plates.size }));
    if (dry) return res.json({ ok: true, dry: true, files: files.length, withMeta, skippedHave, companies: summary });
    let made = 0;
    const base = Date.now();
    const cos = Object.keys(by);
    for (let i = 0; i < cos.length; i++) {
      const co = cos[i];
      const plates = Array.from(by[co].plates.values());
      if (!plates.length) continue;
      // وقت التقرير = وقت أحدث شهادة فيه (عشان مدة الـ24 ساعة تتحسب صح)، ومايزيدش عن دلوقتي
      const id = String(Math.min(base, Math.max(since, by[co].newest || base)) + i);
      const fields = {
        text: { stringValue: plates.join("\n") },
        id: { stringValue: id },
        showClose: { booleanValue: true }, showSort: { booleanValue: true }, masked: { booleanValue: false }, showNote: { booleanValue: true },
        report: { booleanValue: true }, auto: { booleanValue: true }, restored: { booleanValue: true },
        companies: { arrayValue: { values: [{ stringValue: co }] } },
        audience: { stringValue: "all" },
        targets: { arrayValue: { values: [] } }, targetNames: { arrayValue: { values: [] } },
        createdAt: { timestampValue: new Date().toISOString() }
      };
      const r = await fetch(FS_DOCS + "/announcements/" + id + "?currentDocument.exists=false", {
        method: "PATCH",
        headers: { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" },
        body: JSON.stringify({ fields })
      });
      if (r.ok) made++;
      else console.log("[rebuild-auto] save HTTP " + r.status + " " + (await r.text()).slice(0, 150));
    }
    console.log("[rebuild-auto] " + JSON.stringify({ made, summary }));
    res.json({ ok: true, made, companies: summary, skippedHave });
  } catch (e) {
    res.status(500).json({ ok: false, error: String((e && e.message) || e).slice(0, 200) });
  }
});

// قفل بسيط في Firestore: جولة واحدة بس في نفس الوقت (حتى لو Cloud Run فتح نسختين)
async function autoLock(ms) {
  const url = FS_DOCS + "/serverState/autoRun";
  const hdr = { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" };
  try {
    const g = await fetch(url, { headers: hdr });
    // القفل بيتجدد كل شوية (AUTO_LOCK_MS)، فلو قيمته أبعد من كده يبقى من النسخة القديمة (قفل ساعة) أو جولة ماتت مع التحديث -> نتجاهله
    if (g.ok) { const d = await g.json(); const until = Number((((d.fields || {}).until || {}).integerValue) || 0); if (until > Date.now() && until - Date.now() <= AUTO_LOCK_MS + 60000) return false; }
  } catch (e) {}
  const r = await fetch(url + "?updateMask.fieldPaths=until", { method: "PATCH", headers: hdr, body: JSON.stringify({ fields: { until: { integerValue: String(Date.now() + ms) } } }) });
  return r.ok;
}
async function autoUnlock() {
  try {
    await fetch(FS_DOCS + "/serverState/autoRun?updateMask.fieldPaths=until", { method: "PATCH", headers: { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" }, body: JSON.stringify({ fields: { until: { integerValue: "0" } } }) });
  } catch (e) {}
}

// قفل الجولة: 6 دقايق وبيتجدد مع كل دفعة شهادات. لو السيرفر اتحدّث أو الجولة ماتت في النص، القفل بيفك لوحده بعد 6 دقايق
// (كان ساعة كاملة: أي رفع للسيرفر في نص جولة كان بيوقف الجولات والتقارير ساعة)
const AUTO_LOCK_MS = 6 * 60 * 1000;
async function autoLockRenew() {
  try {
    await fetch(FS_DOCS + "/serverState/autoRun?updateMask.fieldPaths=until", { method: "PATCH", headers: { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" }, body: JSON.stringify({ fields: { until: { integerValue: String(Date.now() + AUTO_LOCK_MS) } } }) });
  } catch (e) {}
}
async function autoRunOnce() {
  if (!(await autoLock(AUTO_LOCK_MS))) return { skipped: "locked" };
  try { return await autoRunBody(); } finally { await autoUnlock(); }
}

// 21/12: التقارير التلقائية اللي اتعملت قبل خانة certAt (أو اتعملت من غيرها) -> نكمّلها من أوقات نزول شهاداتها
// (من نفس قايمة آخر 72 ساعة وبيانات الأيام اللي الجولة جابتها أصلًا). بيلمس التقارير اللي لسه في أول 24 ساعة بس.
async function backfillReportCertAt(files, state) {
  const since = Date.now() - AUTO_REPORT_MAX_AGE_MS - 3600 * 1000;
  const byPlate = new Map();
  for (const f of files) {
    const e = (state[dayOf(f)] || {})[f.id];
    if (!e || !e.p) continue;
    const t = Date.parse(f.createdTime || f.modifiedTime || "");
    if (!isFinite(t)) continue;
    const k = plateKeyLoose(e.p) || String(e.p).replace(/\s+/g, "");
    if (!byPlate.has(k) || t < byPlate.get(k)) byPlate.set(k, t);
  }
  if (!byPlate.size) return 0;
  const docs = await fsRunQuery({
    from: [{ collectionId: "announcements" }],
    where: { fieldFilter: { field: { fieldPath: "report" }, op: "EQUAL", value: { booleanValue: true } } }
  });
  let n = 0;
  for (const d of docs) {
    if (fv(d, "auto") !== true || fv(d, "certAt")) continue;
    const idN = Number(fv(d, "id"));
    if (!(isFinite(idN) && idN > 1e12) || idN < since) continue;
    let ca = 0;
    String(fv(d, "text") || "").split(/\r?\n/).forEach((l) => {
      const k = plateKeyLoose(l.trim()); const t = k ? byPlate.get(k) : 0;
      if (t && (!ca || t < ca)) ca = t;
    });
    if (!ca || ca >= idN) continue;
    const docId = String(d.name || "").split("/").pop();
    if (!docId) continue;
    const r = await fetch(FS_DOCS + "/announcements/" + encodeURIComponent(docId) + "?updateMask.fieldPaths=certAt&currentDocument.exists=true", {
      method: "PATCH",
      headers: { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" },
      body: JSON.stringify({ fields: { certAt: { integerValue: String(Math.round(ca)) } } })
    });
    if (r.ok) n++;
  }
  if (n) console.log("[auto-report] certAt backfilled: " + n);
  return n;
}

async function autoRunBody() {
  const t0 = Date.now();
  const serverHdr = { "X-Server-Key": SERVER_KEY };
  const lr = await fetch(CERT_DOWNLOAD_BASE + "/api/certificates/recent?hours=" + AUTO_HOURS + "&limit=3000", { headers: serverHdr });
  const ld = await lr.json().catch(() => null);
  if (!lr.ok || !ld || ld.ok === false) throw new Error("list failed: HTTP " + lr.status + " " + String((ld && ld.error) || ""));
  // كل ملفات PDF (زي زرار «استخراج» في التطبيق بالظبط):
  //  - REPO/CRN/ARN: اللوحة + اسم الشركة من جوه الشهادة
  //  - أي اسم تاني: الاسم نفسه هو رقم اللوحة، والشركة بتتقرا من جوه الشهادة
  const files = (Array.isArray(ld.files) ? ld.files : []).filter((f) => f && f.id && (needsOpenName(f.name) || /\.pdf$/i.test(String(f.name || ""))));

  const days = {};
  for (const f of files) { const d = dayOf(f); (days[d] = days[d] || []).push(f); }
  const state = {};
  for (const d of Object.keys(days)) state[d] = await fsGetDay(d);
  if (AUTO_REPORTS) { try { await backfillReportCertAt(files, state); } catch (e) { console.log("[auto-report] certAt backfill error: " + String((e && e.message) || e).slice(0, 150)); } }

  const todo = [];
  for (const d of Object.keys(days)) {
    for (const f of days[d]) {
      const e = state[d][f.id];
      // لوحة من اسم الملف (من غير ما نفتحه): لو اتقرت دلوقتي ومكانتش متسجلة -> ترجع تتعالج حتى لو المحاولات خلصت
      // (شهادات «9272 د ه أ.pdf» و«... (1).pdf» كانت بتتساب من غير لوحة)
      const fp = needsOpenName(f.name) ? "" : plateFromFileName(f.name);
      // اتقرت (لوحة + شركة) بس لسه ماتضافتش للتقرير (الجولة اللي فاتت اتقطعت قبل ما تضيفها)
      const fAge = Date.now() - (Date.parse(f.createdTime || f.modifiedTime || "") || Date.now());
      const pendingRep = !!(e && e.p && e.l && e.r === 0 && fAge <= AUTO_REPORT_MAX_AGE_MS);
      // بيانات العربية (للإكسل) لسه مااتقرتش -> الشهادة تتفتح تاني (لحد محاولتين)
      const needVeh = !!(e && !e.v && !e.mk && (e.va || 0) < AUTO_VEH_ATTEMPTS);
      // رقم الشهادة (REPO / رقم السند) لسه مااتقراش واسم الملف مش REPO -> تتفتح تاني (لحد محاولتين)
      const needRp = !!(e && certNeedRp(e, f.name));
      const needVer = certNeedVer(e);
      // pri 0 = شهادة جديدة / لوحة أو شركة ناقصة / مستنية التقرير (دي اللي التقارير اليومية مستنياها)
      // pri 1 = إعادة قراية بيانات العربية/رقم الشهادة/الاسم بس (للإكسيل) -> بعدهم، ومابتأخرش التقارير
      const pri0 = !e || ((!e.p || !e.l) && e.a < AUTO_MAX_ATTEMPTS) || (!e.p && fp) || pendingRep;
      if (pri0 || needVeh || needRp || needVer) todo.push({ f, d, prev: e || null, fp, pendingRep, pri: pri0 ? 0 : 1 });
    }
  }
  todo.sort((x, y) => (x.pri - y.pri) || ((Date.parse(y.f.createdTime || y.f.modifiedTime || "") || 0) - (Date.parse(x.f.createdTime || x.f.modifiedTime || "") || 0)));
  const priTotal = todo.filter((x) => x.pri === 0).length;
  let priDone = 0;
  const queue = isFinite(AUTO_MAX_PER_RUN) ? todo.slice(0, AUTO_MAX_PER_RUN) : todo;

  let processed = 0, plates = 0, lessors = 0, fresh = 0, freshHidden = 0;
  let repAdd = {};     // الشركة -> لوحات جديدة للتقرير اليومي (من آخر إضافة)
  let repIds = [];     // الشهادات اللي في repAdd: [{ d, id, e }] -> بعد ما تتضاف بنعلّمها r=1
  let repAt = {};      // الشركة -> وقت نزول أقدم شهادة في repAdd
  const reportsOut = [];
  let lastFlush = Date.now();
  async function flushReports() {
    if (!Object.keys(repAdd).length) return;
    const add = repAdd, ids = repIds, at = repAt;
    repAdd = {}; repIds = []; repAt = {};
    let rr = null;
    try { rr = await createAutoReports(add, at); } catch (e) { rr = { error: String((e && e.message) || e).slice(0, 200) }; }
    reportsOut.push(rr);
    if (rr && (rr.reports || rr.handled)) {
      const byDay = {};
      ids.forEach((x) => { (byDay[x.d] = byDay[x.d] || {})[x.id] = Object.assign({}, x.e, { r: 1 }); });
      for (const d of Object.keys(byDay)) { try { await fsSaveDay(d, byDay[d]); } catch (e) {} }
    }
    lastFlush = Date.now();
  }
  const CHUNK = AUTO_CONCURRENCY * 3;
  for (let i = 0; i < queue.length; i += CHUNK) {
    if (Date.now() - t0 > AUTO_BUDGET_MS) break;
    await autoLockRenew();
    const chunk = queue.slice(i, i + CHUNK);
    const outs = await mapWithConcurrency(chunk, AUTO_CONCURRENCY, async (it) => {
      const haveVeh = !!(it.prev && (it.prev.v || it.prev.mk));
      const rpNeed = !!(it.prev && certNeedRp(it.prev, it.f.name));
      const verNeed = certNeedVer(it.prev);
      // شهادة جديدة (أو لوحتها/شركتها لسه ناقصة): اللوحة والشركة بس دلوقتي، والباقي الجولة الجاية
      const fastFirst = AUTO_FAST_FIRST && it.pri === 0 && !it.pendingRep && !(it.prev && it.prev.p && it.prev.l);
      const vehDone = fastFirst || ((haveVeh || !!(it.prev && (it.prev.va || 0) >= AUTO_VEH_ATTEMPTS)) && !rpNeed && !verNeed);
      let r;
      if (it.pendingRep) r = { plate: it.prev.p, lessor: { name: it.prev.l, cr: it.prev.c || null } };
      else if (needsOpenName(it.f.name)) r = await resolveOnePlate(it.f.id, vehDone ? "both" : "both+veh", serverHdr);
      // اسم الشركة متقري قبل كده واللوحة من الاسم -> مش محتاجين نفتح الملف (غير لو بيانات العربية ناقصة)
      else if (it.prev && it.prev.l && it.fp) r = { plate: it.fp, lessor: { name: it.prev.l, cr: it.prev.c || null } };
      else {
        // اسم الملف هو اللوحة: نقرا اسم الشركة بس (أسرع) + بيانات العربية
        const rr = await resolveOnePlate(it.f.id, vehDone ? "lessor" : "lessor+veh", serverHdr);
        r = Object.assign({}, rr || {}, { plate: plateFromFileName(it.f.name) || (rr && rr.plate) || null });
      }
      if (fastFirst) return r;
      if (!vehDone && !(r && r.veh)) {
        const rv = await resolveOnePlate(it.f.id, "veh", serverHdr);
        r = Object.assign({}, r || {}, { veh: (rv && rv.veh) || null, vehTried: true });
      } else if (!vehDone) r = Object.assign({}, r, { vehTried: true });
      if (r && r.vehTried && rpNeed) r.rpTried = true;
      if (r && r.vehTried && verNeed) r.verTried = true;
      return r;
    });
    const save = {};
    chunk.forEach((it, k) => {
      const r = outs[k];
      const prev = it.prev || { p: "", l: "", c: "", a: 0 };
      const p = (r && r.plate) || prev.p || "";
      const l = (r && r.lessor && r.lessor.name) || prev.l || "";
      const c = (r && r.lessor && r.lessor.cr) || prev.c || "";
      if (p) plates++;
      if (l) lessors++;
      if (!it.prev) fresh++;   // أول مرة تتشاف = شهادة جديدة
      if (!it.prev && !(p && l)) freshHidden++;   // جديدة ومادخلتش التقارير -> إشعار للأدمن
      // اللوحة والشركة اتقروا الاتنين ومادخلوش تقرير قبل كده -> التقرير اليومي (مرة واحدة بس)
      const fAge = Date.now() - (Date.parse(it.f.createdTime || it.f.modifiedTime || "") || Date.now());
      const reportedBefore = !!(it.prev && prev.p && prev.l && prev.r !== 0);
      let added = false;
      if (AUTO_REPORTS && p && l && !reportedBefore && fAge <= AUTO_REPORT_MAX_AGE_MS) {
        const co = reportCompanyOf(l);
        if (co) {
          (repAdd[co] = repAdd[co] || []).push(p); added = true;
          const ft = Date.parse(it.f.createdTime || it.f.modifiedTime || "");
          if (isFinite(ft) && (!repAt[co] || ft < repAt[co])) repAt[co] = ft;
        }
      }
      // r: 0 = مستنية تتضاف (بتتعلّم 1 بعد ما التقرير يتحفظ)، غير كده 1 (خلصت أو مش هتدخل تقرير)
      const rf = added ? 0 : (reportedBefore ? prev.r : (p && l ? 1 : 0));
      const vh = (r && r.veh) || {};
      const entry = { p, l, c, a: it.pendingRep ? prev.a : prev.a + 1, r: rf,
        v: vh.v || prev.v || "", mk: vh.mk || prev.mk || "", nm: vh.nm || prev.nm || "", md: vh.md || prev.md || "", co: vh.co || prev.co || "",
        va: (prev.va || 0) + (r && r.vehTried ? 1 : 0),
        rp: vh.rp || prev.rp || "", ra: (prev.ra || 0) + (r && (r.rpTried || (r.vehTried && !it.prev)) ? 1 : 0),
        vv: (r && r.veh && (r.veh.v || r.veh.mk)) ? VEH_VER : (prev.vv || 0), vr: (r && r.verTried) ? VEH_VER : (prev.vr || 0) };
      (save[it.d] = save[it.d] || {})[it.f.id] = entry;
      if (added) repIds.push({ d: it.d, id: it.f.id, e: entry });
      processed++;
      if (it.pri === 0) priDone++;
    });
    for (const d of Object.keys(save)) await fsSaveDay(d, save[d]);
    if (Date.now() - lastFlush >= AUTO_FLUSH_MS) await flushReports();
  }
  await flushReports();
  // خلّصنا كل الشهادات اللي كانت مستنية؟ -> دلوقتي بس إشعار التقارير اليومية (مرة واحدة بكل الجديد)
  let repPush = null;
  // التقارير بتظهر/الإشعار بيطلع لما الشهادات الجديدة تخلص -- مش مستنيين إعادة قراية بيانات العربية
  if (AUTO_REPORTS && priDone >= priTotal) {
    try { repPush = await pushPendingReports(); } catch (e) { repPush = { error: String((e && e.message) || e).slice(0, 200) }; }
  }
  let push = null;
  try { push = await pushNewCertsToAdmins(freshHidden); } catch (e) { push = { error: String((e && e.message) || e).slice(0, 200) }; }
  const reports = reportsOut.length ? { flushes: reportsOut.length, reports: reportsOut.reduce((n, x) => n + ((x && x.reports) || 0), 0), last: reportsOut[reportsOut.length - 1] } : { reports: 0 };
  const out = { listed: files.length, todo: todo.length, processed, left: Math.max(0, todo.length - processed), fresh, plates, lessors, push, reports, repPush, ms: Date.now() - t0 };
  console.log("[auto-run] " + JSON.stringify(out));
  return out;
}

/* ---------- قراية رقم الشاصي من صورة (تشيك الشاصي بالكاميرا) ----------
   التطبيق بيبعت صورة الملصق (JPEG base64) + Firebase token -> السيرفر بيبعتها لقارئ الصور
   ويرجّع رقم الشاصي (17 خانة) ومعاه هل خانة التأكيد (الخانة 9) مظبوطة.
   المفتاح في المتغير VISION_API_KEY على السيرفر بس -- عمره ما بيروح للتطبيق.
   الصورة مش بتتحفظ ولا بتتكتب في اللوج. */
const VISION_API_KEY = String(process.env.VISION_API_KEY || "").trim();
// الموديلات بالترتيب من الأرخص للأقوى: بنبدأ بالأول، ولو مالقاش رقم سليم بنطلع للي بعده
const VIN_MODELS = String(process.env.VIN_MODELS || "claude-haiku-5-5,claude-sonnet-5-5,claude-opus-5-5")
  .split(",").map((x) => x.trim()).filter(Boolean);
const VIN_PER_HOUR = Math.max(10, Number(process.env.VIN_PER_HOUR || 300));         // حد لكل حساب في الساعة
const vinUse = new Map();                                                           // uid -> [أوقات]
const VIN_MAP = { A:1,B:2,C:3,D:4,E:5,F:6,G:7,H:8,J:1,K:2,L:3,M:4,N:5,P:7,R:9,S:2,T:3,U:4,V:5,W:6,X:7,Y:8,Z:9 };
const VIN_W = [8,7,6,5,4,3,2,10,0,9,8,7,6,5,4,3,2];
function vinCheckOk(v) {
  if (!/^[A-HJ-NPR-Z0-9]{17}$/.test(v)) return false;
  let s = 0;
  for (let i = 0; i < 17; i++) { const c = v[i]; s += (/\d/.test(c) ? +c : VIN_MAP[c]) * VIN_W[i]; }
  const r = s % 11;
  return (r === 10 ? "X" : String(r)) === v[8];
}
function vinClean(t) {
  return String(t || "").toUpperCase().replace(/O/g, "0").replace(/Q/g, "0").replace(/I/g, "1").replace(/[^A-HJ-NPR-Z0-9]/g, "");
}
const vinNoThink = {};                                                              // موديل رفض إعداد التفكير -> مانبعتهوش تاني
async function visionReadVin(model, b64, mime) {
  // الموديلات الجديدة بتفكر قبل ما ترد، والتفكير بياكل من max_tokens (كانت 200 فالرد كان بيطلع فاضي
  // stop_reason=max_tokens). بنقفل التفكير ونسيب مساحة كفاية للرد.
  const think = !vinNoThink[model];
  const r = await fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    headers: { "x-api-key": VISION_API_KEY, "anthropic-version": "2023-06-01", "content-type": "application/json" },
    body: JSON.stringify(Object.assign({
      model,
      max_tokens: 1500,
      messages: [{ role: "user", content: [
        { type: "image", source: { type: "base64", media_type: mime, data: b64 } },
        { type: "text", text:
          "The photo shows a vehicle VIN (chassis number) label, usually seen through a dusty or reflective windshield; it may be rotated or upside down. " +
          "Read the VIN exactly, character by character (17 characters; VINs never contain I, O or Q). Ignore other numbers (glass codes, dates, barcodes, short codes under the VIN). " +
          "If a character is unreadable put ? in its place. If there are two different VINs, give both. " +
          "Reply with JSON only, no other text: {\"vins\":[\"...\"]}  -- or {\"vins\":[]} if there is no VIN in the photo." }
      ] }]
    }, think ? { thinking: { type: "disabled" } } : {}))
  });
  const txt = await r.text();
  if (!r.ok && r.status === 400 && think && /thinking/i.test(txt)) { vinNoThink[model] = true; return visionReadVin(model, b64, mime); }
  if (!r.ok) throw new Error("vision HTTP " + r.status + " " + txt.slice(0, 160));
  let d = null; try { d = JSON.parse(txt); } catch (e) {}
  const out = String(((d && d.content) || []).map((c) => c.text || "").join(" "));
  const m = /\{[\s\S]*\}/.exec(out);
  let j = null; try { j = m ? JSON.parse(m[0]) : null; } catch (e) {}
  const raw = (j && Array.isArray(j.vins)) ? j.vins : (out.match(/[A-Z0-9?]{11,17}/gi) || []);
  // لو مالقاش رقم: نكتب رد القارئ في اللوج (من غير الصورة) عشان نعرف ليه
  if (!raw.length) console.log("🔎 vin رد فاضي (" + model + ", " + ((d && d.stop_reason) || "") + "): " + out.replace(/\s+/g, " ").slice(0, 300));
  return raw.map((x) => String(x || ""));
}

// POST /api/vin/read  { image: "<base64 jpeg>", mime?: "image/jpeg" }  (أي مشترك اشتراكه شغال)
app.post("/api/vin/read", async (req, res) => {
  try {
    if (!VISION_API_KEY) return res.status(503).json({ ok: false, error: "off" });
    const uid = await uidFromReq(req);
    if (!uid) return res.status(401).json({ ok: false, error: "auth" });
    const me = await fsGetDoc("users/" + encodeURIComponent(uid));
    if (!me) return res.status(403).json({ ok: false, error: "user" });
    const isAdmin = fv(me, "isAdmin") === true;
    const exp = Date.parse(String(fv(me, "expiresAt") || ""));
    if (!isAdmin && !isNaN(exp) && exp < Date.now()) return res.status(403).json({ ok: false, error: "expired" });
    const now = Date.now();
    const used = (vinUse.get(uid) || []).filter((t) => now - t < 3600000);
    if (!isAdmin && used.length >= VIN_PER_HOUR) return res.status(429).json({ ok: false, error: "limit" });
    used.push(now); vinUse.set(uid, used);
    const b64 = String((req.body && req.body.image) || "").replace(/^data:[^,]*,/, "");
    const mime = /^image\/(jpeg|png|webp)$/.test(String(req.body && req.body.mime)) ? req.body.mime : "image/jpeg";
    if (b64.length < 1000 || b64.length > 7_500_000 || !/^[A-Za-z0-9+/=\s]+$/.test(b64.slice(0, 2000))) return res.status(400).json({ ok: false, error: "image" });
    const t0 = Date.now();
    // من الأرخص للأقوى: أول ما موديل يلاقي رقم سليم (17 خانة وخانة التأكيد صح) بنقف
    const goodIn = (arr) => arr.some((x) => { const v = vinClean(String(x || "").replace(/\?/g, "")); return v.length === 17 && vinCheckOk(v); });
    let raw = [], model = "", lastErr = null;
    for (const m of VIN_MODELS) {
      try { raw = (await visionReadVin(m, b64, mime)).concat(raw); model = m; }
      catch (e) { lastErr = e; console.log("⚠️ vin " + m + ": " + String((e && e.message) || e).slice(0, 160)); }
      if (goodIn(raw)) break;
    }
    if (!model && lastErr) throw lastErr;
    const seen = new Set();
    const vins = [];
    for (const x of raw) {
      const unk = /\?/.test(x);
      const v = vinClean(x.replace(/\?/g, ""));
      if (!v || v.length < 6 || seen.has(v)) continue;
      seen.add(v);
      vins.push({ v, ok: v.length === 17 && vinCheckOk(v), unk });
    }
    vins.sort((a, b) => (b.ok - a.ok) || (b.v.length - a.v.length));
    // من غير الرقم نفسه في اللوج -- بس النتيجة والوقت
    console.log("🔎 vin [" + uid.slice(0, 6) + "] " + model + ": " + vins.length + " رقم" + (vins[0] ? (vins[0].ok ? " ✓" : " ✗") : "") + " في " + (Date.now() - t0) + "ms");
    res.json({ ok: true, vins });
  } catch (e) {
    console.log("⚠️ vin: " + String((e && e.message) || e).slice(0, 200));
    res.status(502).json({ ok: false, error: "read" });
  }
});

/* ---------- قراية كل اللوحات من صورة (جدول / استمارة / صورة شاشة) ----------
   POST /api/plates/read { image, mime }  -- نفس شروط /api/vin/read (مشترك شغال، حد في الساعة)
   بيرجّع كل اللوحات اللي في الصورة بالترتيب: [{ ar:"رمع", digits:"8929", latin:"A B S"|"" }]
   الصورة مش بتتحفظ ولا بتتكتب في اللوج. */
const PLATE_MODELS = String(process.env.PLATE_MODELS || "claude-opus-5-5,claude-sonnet-5-5").split(",").map((x) => x.trim()).filter(Boolean);
const PL_EN_AR = { A: "ا", B: "ب", J: "ح", D: "د", R: "ر", S: "س", X: "ص", T: "ط", E: "ع", G: "ق", K: "ك", L: "ل", Z: "م", N: "ن", H: "ه", U: "و", V: "ي" };
const PL_AR_OK = new Set(Object.values(PL_EN_AR));
function plNormAr(t) {
  return String(t || "").replace(/[أإآ]/g, "ا").replace(/ة/g, "ه").replace(/ى/g, "ي").replace(/[^ء-ي]/g, "");
}
function plDigits(t) {
  return String(t || "").replace(/[٠-٩]/g, (d) => String(d.charCodeAt(0) - 0x660)).replace(/[۰-۹]/g, (d) => String(d.charCodeAt(0) - 0x6F0)).replace(/\D/g, "");
}
const plNoThink = {};
async function visionReadPlates(model, b64, mime) {
  const think = !plNoThink[model];
  const r = await fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    headers: { "x-api-key": VISION_API_KEY, "anthropic-version": "2023-06-01", "content-type": "application/json" },
    body: JSON.stringify(Object.assign({
      model,
      max_tokens: 8000,
      messages: [{ role: "user", content: [
        { type: "image", source: { type: "base64", media_type: mime, data: b64 } },
        { type: "text", text:
          "The image contains Saudi vehicle license plate numbers (for example a table/spreadsheet column, a registration form, or a screenshot). " +
          "List EVERY plate number in the image, in order from top to bottom, including repeated ones. Do not skip rows. " +
          "A plate has 3 letters and 1 to 4 digits. Letters are written in Arabic (e.g. \"ر م ع 8929\"), in English (e.g. \"7228 ABS\"), or BOTH. " +
          "If the same plate appears in Arabic AND in English (for example two columns in the same table row, or the two lines of a registration form), return it ONCE with both \"ar\" and \"en\" filled. " +
          "The English letters are the most important: copy them exactly, left to right. " +
          "Saudi plate Arabic letters are ONLY these 17: ا ب ح د ر س ص ط ع ق ك ل م ن ه و ى -- look closely at each letter, they are small and spaced; " +
          "do not confuse ه with م, ح with ج, ى with ي/ب, ر with د/و, ص with ض, ع with غ, ط with ظ. " +
          "Copy the digits exactly. For Arabic letters give them in reading order: the FIRST letter is the RIGHTMOST letter in the image " +
          "(e.g. if the cell shows \"ب ط و ٨٩٣٥\" with ب at the right end, answer \"بطو\", NOT \"وطب\"). " +
          "For English letters give them left to right exactly as written. Ignore other numbers (contract numbers, phone numbers, years, dates, chassis numbers). " +
          "If a character is unreadable put ? in its place. " +
          "If a row clearly has a plate but part of it is hidden (covered by something, cut off, blurred), STILL include it with ? for each hidden letter/digit " +
          "(e.g. {\"ar\":\"\",\"en\":\"S?S\",\"digits\":\"93?3\"}). If the whole plate in that row is hidden, include {\"ar\":\"\",\"en\":\"\",\"digits\":\"\",\"hidden\":true}. " +
          "Reply with JSON only, no other text: {\"plates\":[{\"ar\":\"رمع\",\"en\":\"\",\"digits\":\"8929\"},{\"ar\":\"\",\"en\":\"ABS\",\"digits\":\"7228\"}]}  -- or {\"plates\":[]} if there are none." }
      ] }]
    }, think ? { thinking: { type: "disabled" } } : {}))
  });
  const txt = await r.text();
  if (!r.ok && r.status === 400 && think && /thinking/i.test(txt)) { plNoThink[model] = true; return visionReadPlates(model, b64, mime); }
  if (!r.ok) throw new Error("vision HTTP " + r.status + " " + txt.slice(0, 160));
  let d = null; try { d = JSON.parse(txt); } catch (e) {}
  const out = String(((d && d.content) || []).map((c) => c.text || "").join(" "));
  const m = /\{[\s\S]*\}/.exec(out);
  let j = null; try { j = m ? JSON.parse(m[0]) : null; } catch (e) {}
  if (!j || !Array.isArray(j.plates)) console.log("🔎 plates رد مش مفهوم (" + model + ", " + ((d && d.stop_reason) || "") + ")");
  const res = [];
  res.unreadable = 0;   // صفوف فيها لوحة بس مش باينة خالص (متغطية) -- بتتعد عشان الظابط يعرف إن فيه لوحات ماتقراتش
  for (const p of (j && Array.isArray(j.plates)) ? j.plates : []) {
    // الأرقام: علامة ? = رقم مش باين (بتفضل في اللوحة عشان الظابط يكمّلها بإيده)
    const digits = String((p && p.digits) || "").replace(/[٠-٩]/g, (d) => String(d.charCodeAt(0) - 0x660)).replace(/[۰-۹]/g, (d) => String(d.charCodeAt(0) - 0x6F0)).replace(/[؟]/g, "?").replace(/[^0-9?]/g, "");
    if (!/[0-9]/.test(digits) || digits.length > 4) {
      if ((p && p.hidden) || /\?/.test(digits) || /\?/.test(String((p && p.en) || "") + String((p && p.ar) || ""))) res.unreadable++;
      continue;
    }
    const en = String((p && p.en) || "").toUpperCase().replace(/[^A-Z?]/g, "");
    let ar = plNormAr(p && p.ar), latin = "", fromEn = false;
    // الحروف الإنجليزي هي المرجع لو موجودة: ترتيبها مش بيتلخبط (دايمًا شمال -> يمين) وكل حرف ليه حرف عربي واحد.
    // العربي = الإنجليزي بالعكس (LRR -> ر ر ل). جربناها على «كشف سحب مباشر» 23/11: الموديل كان قاري العربي بالمقلوب
    // (لرر بدل ررل، همر بدل رمه، وطب بدل بطو) وغلط حرف (طمس بدل سصط) -- والإنجليزي كان صح في الكل.
    const enAr = (en.length === 3 && en.split("").every((c) => PL_EN_AR[c])) ? en.split("").reverse().map((c) => PL_EN_AR[c]).join("") : "";
    if (enAr) {
      if (ar && ar !== enAr) console.log("🔎 plates عربي اتصلّح من الإنجليزي (" + (ar.split("").reverse().join("") === enAr ? "ترتيب" : "حروف") + ")");
      ar = enAr; latin = en.split("").join(" "); fromEn = true;
    } else if (ar.length !== 3 && en.length === 3) {                               // إنجليزي فيه حرف مش مقروء
      ar = en.split("").reverse().map((c) => PL_EN_AR[c] || "؟").join("");
      latin = en.split("").join(" ");
    }
    if (!ar) { if (/\?/.test(digits)) res.unreadable++; continue; }               // أرقام من غير حروف = مش لوحة (إلا لو متغطية)
    const ok = ar.length === 3 && ar.split("").every((c) => PL_AR_OK.has(c)) && !/\?/.test(digits);
    // نفس اللوحة اتكتبت مرتين (عمود عربي + عمود إنجليزي في نفس الصف) -> مرة واحدة
    const prev = res[res.length - 1];
    if (prev && prev.digits === digits && prev.ar === ar) { if (fromEn && !prev.fromEn) { prev.latin = latin; prev.fromEn = true; } continue; }
    res.push({ ar, digits, latin, ok, fromEn });
  }
  return res;
}
app.post("/api/plates/read", async (req, res) => {
  try {
    if (!VISION_API_KEY) return res.status(503).json({ ok: false, error: "off" });
    const uid = await uidFromReq(req);
    if (!uid) return res.status(401).json({ ok: false, error: "auth" });
    const me = await fsGetDoc("users/" + encodeURIComponent(uid));
    if (!me) return res.status(403).json({ ok: false, error: "user" });
    const isAdmin = fv(me, "isAdmin") === true;
    const exp = Date.parse(String(fv(me, "expiresAt") || ""));
    if (!isAdmin && !isNaN(exp) && exp < Date.now()) return res.status(403).json({ ok: false, error: "expired" });
    const now = Date.now();
    const used = (vinUse.get(uid) || []).filter((t) => now - t < 3600000);       // نفس عداد قارئ الهيكل
    if (!isAdmin && used.length >= VIN_PER_HOUR) return res.status(429).json({ ok: false, error: "limit" });
    used.push(now); vinUse.set(uid, used);
    const b64 = String((req.body && req.body.image) || "").replace(/^data:[^,]*,/, "");
    const mime = /^image\/(jpeg|png|webp)$/.test(String(req.body && req.body.mime)) ? req.body.mime : "image/jpeg";
    if (b64.length < 1000 || b64.length > 7_500_000 || !/^[A-Za-z0-9+/=\s]+$/.test(b64.slice(0, 2000))) return res.status(400).json({ ok: false, error: "image" });
    const t0 = Date.now();
    // قرايتين مستقلتين في نفس الوقت (موديلين). الأساسية هي الأولى (الأقوى)، والتانية للمراجعة:
    // أي لوحة الحروف بتاعتها مختلفة بين القرايتين بتتعلّم «راجعها» عشان الظابط يتأكد منها بعينه.
    const okN = (arr) => arr.filter((p) => p.ok).length;
    const runs = await Promise.all(PLATE_MODELS.slice(0, 2).map((m) => visionReadPlates(m, b64, mime).then((r) => ({ m, r }), (e) => {
      console.log("⚠️ plates " + m + ": " + String((e && e.message) || e).slice(0, 160)); return { m, r: null, e };
    })));
    const good = runs.filter((x) => x.r);
    if (!good.length) throw (runs[0] && runs[0].e) || new Error("no model");
    // الأساسية: الأولى، إلا لو التانية فيها لوحات كاملة أكتر
    let main = good[0];
    if (good[1] && okN(good[1].r) > okN(main.r)) main = good[1];
    const other = good.find((x) => x !== main);
    const plates = main.r;
    const model = main.m;
    let diff = 0;
    if (other) {
      // بنقارن اللوحات اللي ليها نفس الأرقام بالترتيب
      const pool = other.r.map((p) => ({ p, used: false }));
      for (const p of plates) {
        const q = pool.find((x) => !x.used && x.p.digits === p.digits);
        if (!q) { p.check = true; diff++; continue; }
        q.used = true;
        if (q.p.ar !== p.ar) {
          // اللي اتاخد من الحروف الإنجليزي هو الصح؛ لو الاتنين من الإنجليزي ومختلفين يبقى «راجعها»
          if (q.p.fromEn && !p.fromEn) { p.ar = q.p.ar; p.latin = q.p.latin; p.fromEn = true; p.ok = q.p.ok; continue; }
          if (p.fromEn && !q.p.fromEn) continue;
          p.check = true; p.alt = q.p.ar; diff++;
        }
      }
    }
    // من غير اللوحات نفسها في اللوج -- بس العدد والوقت
    console.log("🔎 plates [" + uid.slice(0, 6) + "] " + model + ": " + plates.length + " لوحة (" + plates.filter((p) => !p.ok).length + " مش كاملة، " + (main.r.unreadable || 0) + " مش باينة، " + diff + " مختلفة بين القرايتين) في " + (Date.now() - t0) + "ms");
    res.json({ ok: true, plates, unreadable: main.r.unreadable || 0 });
  } catch (e) {
    console.log("⚠️ plates: " + String((e && e.message) || e).slice(0, 200));
    res.status(502).json({ ok: false, error: "read" });
  }
});

/* ---------- سحب مباشر: 5 صور للعربية -> واتساب (رقم سري) ----------
   POST /api/pull/send { plate, gps, images:[{view, b64}] x5 }
   الرقم اللي بيستلم في Cloud Run env بس (WA_PULL_TO) — مش في التطبيق ولا بيرجع لأي حد، ولا بيتكتب في اللوج.
   الإرسال من واتساب الرسمي (WhatsApp Cloud API) برسالة قالب فيها صورة:
     WA_TOKEN        توكن دائم (System User) — سري
     WA_PHONE_ID     Phone number ID بتاع رقم البيزنس
     WA_PULL_TO      الرقم اللي بيستلم (دولي من غير + زي 9665xxxxxxxx)
     WA_PULL_TEMPLATE اسم القالب (افتراضي osos_pull_photo) — Header: Image، Body فيه 5 متغيرات:
                      اللوحة / الصورة / الظابط / الوقت / الموقع
     WA_PULL_LANG    لغة القالب (افتراضي ar)
   كل صورة بتتبعت رسالة لوحدها. الصور مش بتتحفظ على السيرفر. */
const WA_GRAPH = "https://graph.facebook.com/v21.0";
const PULL_VIEWS = ["الأمام", "اليسار", "اليمين", "الخلف", "على السطحة"];
const pullUse = new Map();
function waParam(t, max) {
  // واتساب بيرفض المتغير لو فيه سطر جديد أو tab أو أكتر من 4 مسافات ورا بعض، أو لو فاضي
  const v = String(t == null ? "" : t).replace(/[\r\n\t]+/g, " ").replace(/ {2,}/g, " ").trim().slice(0, max || 200);
  return v || "-";
}
async function waUploadImage(buf) {
  const fd = new FormData();
  fd.append("messaging_product", "whatsapp");
  fd.append("type", "image/jpeg");
  fd.append("file", new Blob([buf], { type: "image/jpeg" }), "pull.jpg");
  const r = await fetch(WA_GRAPH + "/" + process.env.WA_PHONE_ID + "/media", { method: "POST", headers: { Authorization: "Bearer " + process.env.WA_TOKEN }, body: fd });
  const d = await r.json().catch(() => null);
  if (!r.ok || !d || !d.id) throw new Error("media HTTP " + r.status + " " + JSON.stringify((d && d.error && d.error.message) || d).slice(0, 160));
  return d.id;
}
async function waSendPullPhoto(mediaId, params) {
  const r = await fetch(WA_GRAPH + "/" + process.env.WA_PHONE_ID + "/messages", {
    method: "POST",
    headers: { Authorization: "Bearer " + process.env.WA_TOKEN, "Content-Type": "application/json" },
    body: JSON.stringify({
      messaging_product: "whatsapp",
      to: String(process.env.WA_PULL_TO || "").replace(/\D/g, ""),
      type: "template",
      template: {
        name: process.env.WA_PULL_TEMPLATE || "osos_pull_photo",
        language: { code: process.env.WA_PULL_LANG || "ar" },
        components: [
          { type: "header", parameters: [{ type: "image", image: { id: mediaId } }] },
          { type: "body", parameters: params.map((t) => ({ type: "text", text: waParam(t) })) }
        ]
      }
    })
  });
  const d = await r.json().catch(() => null);
  if (!r.ok) throw new Error("send HTTP " + r.status + " " + JSON.stringify((d && d.error && d.error.message) || d).slice(0, 160));
}
async function pullLogWrite(id, uid, plate, gps, status) {
  try {
    await fetch(FS_DOCS + "/pullLog/" + id, {
      method: "PATCH",
      headers: { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" },
      body: JSON.stringify({ fields: { uid: { stringValue: uid }, plate: { stringValue: plate }, gps: { stringValue: gps }, status: { stringValue: status }, at: { timestampValue: new Date().toISOString() } } })
    });
  } catch (e) {}
}

app.post("/api/pull/send", async (req, res) => {
  let logId = "", logUid = "", logPlate = "", logGps = "";
  try {
    if (!process.env.WA_TOKEN || !process.env.WA_PHONE_ID || !process.env.WA_PULL_TO) return res.status(503).json({ ok: false, error: "off" });
    const uid = await uidFromReq(req);
    if (!uid) return res.status(401).json({ ok: false, error: "auth" });
    const me = await fsGetDoc("users/" + encodeURIComponent(uid));
    if (!me) return res.status(403).json({ ok: false, error: "user" });
    const isAdmin = fv(me, "isAdmin") === true;
    if (!isAdmin && fv(me, "paused") === true) return res.status(403).json({ ok: false, error: "paused" });
    const exp = Date.parse(String(fv(me, "expiresAt") || ""));
    if (!isAdmin && !isNaN(exp) && exp < Date.now()) return res.status(403).json({ ok: false, error: "expired" });
    const now = Date.now();
    const used = (pullUse.get(uid) || []).filter((t) => now - t < 3600000);
    if (!isAdmin && used.length >= 20) return res.status(429).json({ ok: false, error: "limit" });
    const b = req.body || {};
    const plate = waParam(b.plate, 20);
    const imgs = Array.isArray(b.images) ? b.images : [];
    if (plate === "-" || imgs.length !== PULL_VIEWS.length) return res.status(400).json({ ok: false, error: "bad" });
    const bufs = imgs.map((x) => Buffer.from(String((x && x.b64) || "").replace(/^data:[^,]*,/, ""), "base64"));
    if (bufs.some((x) => x.length < 2000 || x.length > 2_500_000 || x[0] !== 0xFF || x[1] !== 0xD8)) return res.status(400).json({ ok: false, error: "image" });
    used.push(now); pullUse.set(uid, used);
    const officer = String(fv(me, "name") || fv(me, "displayName") || fv(me, "email") || uid).split("@")[0];
    const when = new Date().toLocaleString("ar-EG", { timeZone: "Asia/Riyadh", hour12: true, year: "numeric", month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit" });
    const g = String(b.gps || "").match(/(-?\d{1,2}\.\d+)\s*,\s*(-?\d{1,3}\.\d+)/);
    const loc = g ? "https://maps.google.com/?q=" + g[1] + "," + g[2] : "-";
    const t0 = Date.now();
    logId = now + "-" + uid.slice(0, 8); logUid = uid; logPlate = plate; logGps = g ? g[1] + "," + g[2] : "";
    // نرفع الصور الخمسة مع بعض، وبعدين نبعتهم بالترتيب
    const ids = await Promise.all(bufs.map(waUploadImage));
    for (let i = 0; i < ids.length; i++) {
      await waSendPullPhoto(ids[i], [plate, PULL_VIEWS[i] + " (" + (i + 1) + "/" + ids.length + ")", officer, when, loc]);
    }
    // سجل من غير الصور ومن غير الرقم
    await pullLogWrite(logId, uid, plate, logGps, "sent");
    console.log("🚚 pull [" + uid.slice(0, 6) + "] اتبعت 5 صور في " + (Date.now() - t0) + "ms");
    res.json({ ok: true });
  } catch (e) {
    console.log("⚠️ pull: " + String((e && e.message) || e).slice(0, 220));
    if (logId) await pullLogWrite(logId, logUid, logPlate, logGps, "fail");
    res.status(502).json({ ok: false, error: "send" });
  }
});

/* GET /api/pull/mine — طلبات السحب المباشر بتاعة الحساب ده بس (آخر 50)
   result/note: لو اتحطت نتيجة للطلب (موافق/مرفوض + ملاحظة) بتظهر، غير كده بتفضل فاضية */
app.get("/api/pull/mine", async (req, res) => {
  try {
    const uid = await uidFromReq(req);
    if (!uid) return res.status(401).json({ ok: false, error: "auth" });
    const docs = await fsRunQuery({
      from: [{ collectionId: "pullLog" }],
      where: { fieldFilter: { field: { fieldPath: "uid" }, op: "EQUAL", value: { stringValue: uid } } },
      limit: 300
    });
    const items = docs.map((d) => ({
      plate: String(fv(d, "plate") || ""),
      at: String(fv(d, "at") || ""),
      status: String(fv(d, "status") || "sent"),
      result: String(fv(d, "result") || ""),
      note: String(fv(d, "note") || "")
    })).sort((a, b) => Date.parse(b.at || 0) - Date.parse(a.at || 0)).slice(0, 50);
    res.json({ ok: true, items });
  } catch (e) {
    console.log("⚠️ pull/mine: " + String((e && e.message) || e).slice(0, 200));
    res.status(500).json({ ok: false, error: "read" });
  }
});

// تجربة إشعار الآيفون: POST /api/push/test بنفس المفتاح السري (SERVER_KEY)
app.post("/api/push/test", async (req, res) => {
  if (!SERVER_KEY || !keyEq(req.headers["x-server-key"] || "", SERVER_KEY)) return res.status(403).json({ ok: false, error: "forbidden" });
  try { res.json(Object.assign({ ok: true }, await pushNewCertsToAdmins(1))); }
  catch (e) { res.status(500).json({ ok: false, error: String((e && e.message) || e).slice(0, 300) }); }
});

// بيانات شهادات اليوم (لوحة/شركة/عربية/رقم الشهادة) للمشتركين: Worker الشهادات بيطلبها بالمفتاح السري
// بدل ما التطبيق يقرا certMetaDay من Firestore مباشرة (قواعد Firestore بتسمح للأدمن بس)
app.post("/api/certificates/day-meta", express.json({ limit: "20kb" }), async (req, res) => {
  if (!SERVER_KEY || !keyEq(req.headers["x-server-key"] || "", SERVER_KEY)) return res.status(403).json({ ok: false, error: "forbidden" });
  const days = ((req.body && req.body.days) || []).filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(String(d))).slice(0, 4);
  if (!days.length) return res.status(400).json({ ok: false, error: "no_days" });
  try {
    const out = {};
    for (const d of days) Object.assign(out, await fsGetDay(d));
    res.json({ ok: true, m: out });
  } catch (e) { res.status(500).json({ ok: false, error: String((e && e.message) || e).slice(0, 200) }); }
});

app.post("/api/certificates/auto-run", async (req, res) => {
  if (!SERVER_KEY || !keyEq(req.headers["x-server-key"] || "", SERVER_KEY)) return res.status(403).json({ ok: false, error: "forbidden" });
  if (autoRunning) { autoRerun = true; return res.json({ ok: true, skipped: "already running", rerun: true }); }
  autoRunning = true;
  try {
    let out = await autoRunOnce();
    // شهادة جديدة وصلت والجولة شغالة -> جولة تانية على طول (لحد 5 ورا بعض)
    for (let k = 0; autoRerun && k < 5; k++) { autoRerun = false; out = await autoRunOnce(); }
    autoRerun = false;
    res.json(Object.assign({ ok: true }, out));
  } catch (e) {
    console.log("[auto-run] error: " + String((e && e.message) || e).slice(0, 300));
    res.status(500).json({ ok: false, error: String((e && e.message) || e).slice(0, 300) });
  } finally {
    autoRunning = false;
  }
});

/* ============================================================
   الشهادات الخاصة: استخراج تلقائي منفصل تمامًا عن الشهادات العادية
   - Worker الشهادات الخاصة (Cron كل 5 دقايق) بينده POST /api/certificates/priv-auto-run بمفتاح PRIV_SERVER_KEY
   - بيقرا من السيرفر الخاص بس، وبيحفظ في collection منفصلة privCertMetaDay
   - مفيش تقارير يومية ولا إشعارات ولا أي حاجة من بتاعة الشهادات العادية
   - لو PRIV_SERVER_KEY مش متضاف: الـ endpoints دي مقفولة تمامًا
   ============================================================ */
const PRIV_SERVER_KEY = process.env.PRIV_SERVER_KEY || "";
const PRIV_FS_BASE = "https://firestore.googleapis.com/v1/projects/" + FS_PROJECT + "/databases/(default)/documents/privCertMetaDay/";
const PRIV_AUTO_HOURS = 72;
const PRIV_AUTO_BUDGET_MS = 4 * 60 * 1000;   // الجولة 4 دقايق بالكتير، والباقي يكمّل في اللي بعدها
const PRIV_AUTO_MAX_ATTEMPTS = 8;   // 21/12: كان 3 -- عشان الـ20 اللي فشلوا يتقروا تاني بالقارئ الجديد
let privAutoRunning = false;
let privAutoRerun = false;   // 24/12: زي autoRerun

function privKeyOk(req) {
  return !!PRIV_SERVER_KEY && keyEq(req.headers["x-server-key"] || "", PRIV_SERVER_KEY);
}

async function privFsGetDay(day) {
  const r = await fetch(PRIV_FS_BASE + day, { headers: { Authorization: "Bearer " + (await gcpToken()) } });
  if (r.status === 404) return {};
  if (!r.ok) throw new Error("firestore get HTTP " + r.status);
  const d = await r.json();
  const m = (((d.fields || {}).m || {}).mapValue || {}).fields || {};
  const out = {};
  for (const id of Object.keys(m)) {
    const f = ((m[id] || {}).mapValue || {}).fields || {};
    const sv = (k) => (f[k] && f[k].stringValue) || "";
    out[id] = { p: sv("p"), l: sv("l"), a: Number((f.a && f.a.integerValue) || 0),
      v: sv("v"), mk: sv("mk"), md: sv("md"), co: sv("co"), nm: sv("nm"), rp: sv("rp"),
      va: Number((f.va && f.va.integerValue) || 0) };
  }
  return out;
}

async function privFsSaveDay(day, entries) {
  const ids = Object.keys(entries);
  if (!ids.length) return;
  const fields = {};
  for (const id of ids) {
    const e = entries[id];
    fields[id] = { mapValue: { fields: {
      p: { stringValue: e.p || "" }, l: { stringValue: e.l || "" }, a: { integerValue: String(e.a || 0) },
      v: { stringValue: e.v || "" }, mk: { stringValue: e.mk || "" }, md: { stringValue: e.md || "" },
      co: { stringValue: e.co || "" }, nm: { stringValue: e.nm || "" }, rp: { stringValue: e.rp || "" },
      va: { integerValue: String(e.va || 0) }
    } } };
  }
  const mask = ids.map((id) => "updateMask.fieldPaths=" + encodeURIComponent("m.`" + id.replace(/`/g, "") + "`")).join("&");
  const r = await fetch(PRIV_FS_BASE + day + "?" + mask, {
    method: "PATCH",
    headers: { Authorization: "Bearer " + (await gcpToken()), "Content-Type": "application/json" },
    body: JSON.stringify({ fields: { m: { mapValue: { fields } } } })
  });
  if (!r.ok) throw new Error("firestore save HTTP " + r.status);
}

// 18/12: إشعار «الشهادات الخاصة» -- للأدمن (isAdmin، نفس اللي بيفتحها في Worker الخاص) + الحسابين المحددين بس
// PRIV_NOTIFY_EMAILS (اختياري) = الإيميلات مفصولة بفاصلة. PRIV_NOTIFY=0 يقفل الإشعار.
const PRIV_NOTIFY_EMAILS = String(process.env.PRIV_NOTIFY_EMAILS || "عصام@osos.com,عتريس2@osos.com")
  .split(",").map((x) => x.trim()).filter(Boolean);
async function privNotifyTokens() {
  const out = await adminPushTokens();
  const forms = [];
  for (const e of PRIV_NOTIFY_EMAILS) for (const v of [e, e.toLowerCase(), e.normalize("NFC")]) if (!forms.includes(v)) forms.push(v);
  if (forms.length) {
    const docs = await fsRunQuery({
      from: [{ collectionId: "users" }],
      where: { fieldFilter: { field: { fieldPath: "email" }, op: "IN", value: { arrayValue: { values: forms.slice(0, 30).map((v) => ({ stringValue: v })) } } } }
    });
    for (const d of docs) out.push(...tokensOfDoc(d));
  }
  return out;
}
async function pushNewPrivCerts(n) {
  if (!n || String(process.env.PRIV_NOTIFY || "1") === "0") return { sent: 0 };
  const toks = await privNotifyTokens();
  const r = await pushToDevices(toks, {
    aps: { alert: { title: "🔒 الشهادات الخاصة", body: "نزلت " + n + " شهادة جديدة" }, sound: "default" },
    tab: "cert"
  });
  console.log("[priv-notify] " + JSON.stringify(Object.assign({ n }, r)));
  return r;
}

async function privAutoRunBody() {
  const t0 = Date.now();
  const hdr = { "X-Server-Key": PRIV_SERVER_KEY };
  const lr = await fetch(PRIVATE_CERT_DOWNLOAD_BASE + "/api/certificates/recent?hours=" + PRIV_AUTO_HOURS + "&limit=5000", { headers: hdr });
  const ld = await lr.json().catch(() => null);
  if (!lr.ok || !ld || ld.ok === false) throw new Error("list failed: HTTP " + lr.status + " " + String((ld && ld.error) || ""));
  const files = (Array.isArray(ld.files) ? ld.files : []).filter((f) => f && f.id && (needsOpenName(f.name) || /\.pdf$/i.test(String(f.name || ""))));
  const days = {};
  for (const f of files) { const d = dayOf(f); (days[d] = days[d] || []).push(f); }
  const state = {};
  for (const d of Object.keys(days)) state[d] = await privFsGetDay(d);
  const todo = [];
  for (const d of Object.keys(days)) {
    for (const f of days[d]) {
      const e = state[d][f.id];
      // زي الدرايفين: اللوحة + الشركة، وبيانات العربية للإكسيل (لحد محاولتين)
      const needVeh = !!(e && !e.v && !e.mk && (e.va || 0) < AUTO_VEH_ATTEMPTS);
      if (!e || ((!e.p || !e.l) && e.a < PRIV_AUTO_MAX_ATTEMPTS) || needVeh) todo.push({ f, d, prev: e || null });
    }
  }
  // 24/12: الجديد (أو اللي لوحته/شركته ناقصة) الأول، وبعدين بيانات العربية -- وكل واحدة بالأحدث
  const privPri = (it) => (it.prev && it.prev.p && it.prev.l ? 1 : 0);
  todo.sort((x, y) => (privPri(x) - privPri(y)) || ((Date.parse(y.f.createdTime || "") || 0) - (Date.parse(x.f.createdTime || "") || 0)));
  let processed = 0, plates = 0, fresh = 0;
  const CHUNK = AUTO_CONCURRENCY * 3;
  for (let i = 0; i < todo.length; i += CHUNK) {
    if (Date.now() - t0 > PRIV_AUTO_BUDGET_MS) break;
    const chunk = todo.slice(i, i + CHUNK);
    const outs = await mapWithConcurrency(chunk, AUTO_CONCURRENCY, async (it) => {
      const prev = it.prev || {};
      const okPL = !!(prev.p && prev.l);
      // اللوحة والشركة متقريين: نقرا بيانات العربية بس
      if (okPL) return Object.assign({ plate: prev.p, lessor: { name: prev.l } }, (await resolveOnePlate(it.f.id, "veh", hdr, PRIVATE_CERT_DOWNLOAD_BASE)) || {}, { vehTried: true });
      // 24/12: الجديدة: اللوحة والشركة بس (بيانات العربية الجولة الجاية) -- AUTO_FAST_FIRST=0 يرجّع القديم
      const vx = AUTO_FAST_FIRST ? "" : "+veh";
      if (needsOpenName(it.f.name)) return Object.assign({}, (await resolveOnePlate(it.f.id, "both" + vx, hdr, PRIVATE_CERT_DOWNLOAD_BASE)) || {}, { vehTried: !AUTO_FAST_FIRST });
      const rr = await resolveOnePlate(it.f.id, "lessor" + vx, hdr, PRIVATE_CERT_DOWNLOAD_BASE);
      return Object.assign({}, rr || {}, { plate: plateFromFileName(it.f.name) || (rr && rr.plate) || null, vehTried: !AUTO_FAST_FIRST });
    });
    const save = {};
    chunk.forEach((it, k) => {
      const r = outs[k] || {};
      const prev = it.prev || { p: "", l: "", a: 0 };
      const p = r.plate || prev.p || "";
      const l = (r.lessor && r.lessor.name) || prev.l || "";
      const vh = r.veh || {};
      if (p) plates++;
      (save[it.d] = save[it.d] || {})[it.f.id] = { p, l, a: (prev.p && prev.l) ? prev.a : prev.a + 1,
        v: vh.v || prev.v || "", mk: vh.mk || prev.mk || "", md: vh.md || prev.md || "", co: vh.co || prev.co || "",
        nm: vh.nm || prev.nm || "", rp: vh.rp || prev.rp || "", va: (prev.va || 0) + (r.vehTried ? 1 : 0) };
      processed++;
      if (!it.prev) fresh++;
    });
    for (const d of Object.keys(save)) await privFsSaveDay(d, save[d]);
  }
  const out = { listed: files.length, todo: todo.length, processed, left: Math.max(0, todo.length - processed), plates, fresh, ms: Date.now() - t0 };
  console.log("[priv-auto-run] " + JSON.stringify(out));
  try { if (fresh) await pushNewPrivCerts(fresh); } catch (e) { console.log("[priv-notify] error: " + String((e && e.message) || e).slice(0, 200)); }
  return out;
}

app.post("/api/certificates/priv-auto-run", async (req, res) => {
  if (!privKeyOk(req)) return res.status(403).json({ ok: false, error: "forbidden" });
  if (privAutoRunning) { privAutoRerun = true; return res.json({ ok: true, skipped: "already running", rerun: true }); }
  privAutoRunning = true;
  try {
    let out = await privAutoRunBody();
    for (let k = 0; privAutoRerun && k < 5; k++) { privAutoRerun = false; out = await privAutoRunBody(); }
    privAutoRerun = false;
    res.json(Object.assign({ ok: true }, out));
  }
  catch (e) {
    console.log("[priv-auto-run] error: " + String((e && e.message) || e).slice(0, 300));
    res.status(500).json({ ok: false, error: String((e && e.message) || e).slice(0, 300) });
  } finally { privAutoRunning = false; }
});

// اللوحات اللي اتقرت تلقائي (للتطبيق، عن طريق Worker الشهادات الخاصة بالمفتاح)
app.post("/api/certificates/priv-day-meta", express.json({ limit: "20kb" }), async (req, res) => {
  if (!privKeyOk(req)) return res.status(403).json({ ok: false, error: "forbidden" });
  const days = ((req.body && req.body.days) || []).filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(String(d))).slice(0, 4);
  if (!days.length) return res.status(400).json({ ok: false, error: "no_days" });
  try {
    const out = {};
    for (const d of days) Object.assign(out, await privFsGetDay(d));
    res.json({ ok: true, m: out });
  } catch (e) { res.status(500).json({ ok: false, error: String((e && e.message) || e).slice(0, 200) }); }
});

// تشخيص: افتح الرابط ده في المتصفح (حط id شهادة) وابعتلي الناتج لو أسماء الشركات مش طالعة
// GET /api/certificates/debug-lessor?id=DRIVE_FILE_ID
app.get("/api/certificates/debug-lessor", async (req, res) => {
  try {
    const id = String(req.query.id || "").trim();
    if (!id) return res.status(400).json({ ok: false, error: "id مطلوب" });
    const authHeader = req.headers.authorization || "";
    const r = await fetch(CERT_DOWNLOAD_BASE + "/api/certificates/" + encodeURIComponent(id) + "/download", {
      headers: authHeader ? { Authorization: authHeader } : {}
    });
    if (!r.ok) return res.status(502).json({ ok: false, error: "HTTP " + r.status });
    const pdf = await getDocumentProxy(new Uint8Array(await r.arrayBuffer()));
    const { text } = await extractText(pdf, { mergePages: true });
    const loc = await locateLessor(pdf);
    const bandItems = loc.band
      ? loc.items.filter((it) => it.transform[5] <= loc.band.yTop + 6 && it.transform[5] >= loc.band.yBottom - 6)
          .map((it) => ({ str: it.str, x: Math.round(it.transform[4]), y: Math.round(it.transform[5]) }))
      : [];
    const lessor = await resolveLessor(pdf, text || "", id);
    res.json({ ok: true, kind: loc.kind, cr: loc.cr, band: loc.band, bandItems, lessor });
  } catch (e) {
    res.status(500).json({ ok: false, error: String((e && e.message) || e) });
  }
});

app.post("/convert", upload.single("file"), async (req, res) => {
  let buffer = req.file ? req.file.buffer : null;
  try {
    if (!buffer) return res.status(400).json({ error: "لا يوجد ملف مرفق" });

    const kind = String((req.body && req.body.kind) || "xlsx").toLowerCase();

    let wb;
    if (kind === "csv" || kind === "txt") {
      const text = buffer.toString("utf-8");
      wb = XLSX.read(text, { type: "string", raw: true });
    } else {
      wb = XLSX.read(buffer, {
        type: "buffer",
        raw: true,
        dense: true,
        cellDates: false,
        cellStyles: false,
        cellNF: false,
        cellHTML: false,
        cellFormula: true,
        bookVBA: kind === "xlsm",
        bookDeps: false,
        sheetStubs: false
      });
    }

    if (!wb || !wb.SheetNames || !wb.SheetNames.length) {
      return res.status(400).json({ error: "الملف فاضي أو غير مدعوم" });
    }

    wb.Workbook = wb.Workbook || { Views: [{ RTL: true }] };
    const out = XLSX.write(wb, {
      bookType: "xlsb",
      type: "buffer",
      compression: true,
      cellStyles: false,
      bookSST: false,
      bookVBA: kind === "xlsm"
    });

    res.setHeader("Content-Type", "application/vnd.ms-excel.sheet.binary.macroEnabled.12");
    res.setHeader("Content-Disposition", 'attachment; filename="converted.xlsb"');
    res.send(out);
  } catch (e) {
    res.status(500).json({ error: String((e && e.message) || e) });
  } finally {
    // نفضّي المرجع الوحيد لمحتوى الملف فور انتهاء الطلب.
    buffer = null;
    if (req.file) req.file.buffer = null;
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log("OSOS XLSB converter listening on port " + PORT);
});
