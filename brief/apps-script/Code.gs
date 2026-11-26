/**
 * השרת של שאלון האתר. רץ ב-Google Apps Script, בחשבון של דולב.
 *
 * doPost: מקבל שאלון מהעמוד, שומר אותו בגיליון, ושולח מייל ללקוח (ועותק לדולב) עם ה-PDF.
 * doGet:  מחזיר את התשובות של שאלון לפי המזהה שלו, כדי שקישור התיקון שבמייל יפתח אותן.
 *
 * נוסח המייל נבנה כאן ולא בעמוד: אחרת כל אחד היה יכול לשלוח מה-Gmail של דולב כל טקסט שירצה.
 */

const PAGE_URL = "https://dolev2.github.io/brief/";
const DAILY_LIMIT = 40;          // מעצור נגד שימוש לרעה. Gmail מרשה 100 נמענים ביום
const SHEET_NAME = "שאלונים";
const HEADERS = ["מזהה", "נוצר", "עודכן", "נשלח (פעמים)", "שם העסק", "שם", "אימייל", "טלפון", "תשובות (JSON)"];
const MAX_PDF_BYTES = 8 * 1024 * 1024;

/** מריצים פעם אחת מהעורך: יוצר את הגיליון ומבקש את ההרשאות. */
function setup() {
  const sh = sheet_();
  Logger.log("הגיליון מוכן: " + sh.getParent().getUrl());
}

function doGet(e) {
  const id = String((e && e.parameter && e.parameter.id) || "");
  if (!validId_(id)) return json_({ ok: false, error: "bad_id" });
  const sh = sheet_();
  const row = findRow_(sh, id);
  if (!row) return json_({ ok: false, error: "not_found" });
  const raw = sh.getRange(row, 9).getValue();
  let d = {};
  try { d = JSON.parse(raw || "{}"); } catch (err) {}
  return json_({ ok: true, d: d });
}

function doPost(e) {
  let p;
  try { p = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: "bad_request" }); }
  const id = String(p.id || "");
  if (!validId_(id)) return json_({ ok: false, error: "bad_id" });
  const draft = p.draft && typeof p.draft === "object" ? p.draft : {};
  const draftJson = JSON.stringify(draft);
  if (draftJson.length > 45000) return json_({ ok: false, error: "too_big" });
  const sections = cleanSections_(p.sections);

  let pdf = null;
  if (p.pdf) {
    const bytes = Utilities.base64Decode(String(p.pdf));
    const isPdf = bytes.length > 4 && String.fromCharCode(bytes[0], bytes[1], bytes[2], bytes[3]) === "%PDF";
    if (isPdf && bytes.length <= MAX_PDF_BYTES) pdf = Utilities.newBlob(bytes, "application/pdf", pdfName_(sections));
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (!takeDailySlot_()) return json_({ ok: false, error: "daily_limit" });
    const sh = sheet_();
    const row = findRow_(sh, id);
    const sent = row ? Number(sh.getRange(row, 4).getValue()) || 0 : 0;
    const isUpdate = sent > 0;

    const a = (q) => answerOf_(sections, q);
    const owner = Session.getEffectiveUser().getEmail();
    const client = /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(a("אימייל")) ? a("אימייל") : "";
    const mail = buildMail_(sections, { isUpdate: isUpdate, withPdf: !!pdf, edit: PAGE_URL + "?edit=" + id });
    const msg = { to: client || owner, subject: mail.subject, body: mail.text, htmlBody: mail.html, name: "דולב שירותי תוכנה" };
    if (client && client.toLowerCase() !== owner.toLowerCase()) { msg.cc = owner; msg.replyTo = owner; }
    if (pdf) msg.attachments = [pdf];
    MailApp.sendEmail(msg);

    const now = new Date();
    const values = [id, row ? sh.getRange(row, 2).getValue() : now, now, sent + 1, a("שם העסק"), a("שם מלא") || a("מי מילא את השאלון"), a("אימייל"), a("טלפון"), draftJson];
    if (row) sh.getRange(row, 1, 1, values.length).setValues([values]);
    else sh.appendRow(values);

    return json_({ ok: true, update: isUpdate, client: client, withPdf: !!pdf });
  } catch (err) {
    return json_({ ok: false, error: "server", message: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- המייל ---------- */

function buildMail_(sections, o) {
  const a = (q) => answerOf_(sections, q);
  const first = (a("שם מלא") || a("מי מילא את השאלון")).split(/\s+/)[0] || "";
  const biz = a("שם העסק");
  const hello = "שלום" + (first ? " " + first : "") + ",";
  const lines = o.isUpdate ? [
    hello,
    "קיבלתי את העדכון שלכם לשאלון ההיכרות, תודה.",
    o.withPdf ? "מצורף קובץ PDF מעודכן עם האפיון הראשוני. הוא מחליף את הקובץ הקודם." : "השאלון המעודכן מופיע כאן למטה, ומחליף את מה ששלחתם קודם.",
    "אעבור על השינויים, ואתייחס אליהם כשנדבר.",
  ] : [
    hello,
    "תודה שמילאתם את שאלון ההיכרות. זה הצעד הראשון בבניית " + (biz ? "האתר של " + biz : "האתר שלכם") + ", ואני שמח שבחרתם לעשות אותו איתי.",
    o.withPdf ? "לנוחיותכם, מצורף קובץ PDF עם האפיון הראשוני: כל מה שסיפרתם לי בשאלון." : "כל מה שסיפרתם לי בשאלון מופיע כאן למטה.",
    "אעבור עליו בעיון, ואחזור אליכם בקרוב כדי לקבוע פגישה.",
  ];
  const subject = "שאלון היכרות לבניית אתר" + (o.isUpdate ? " (עדכון)" : "") + (biz ? ": " + biz : "");
  const newUrl = PAGE_URL + "?new";
  const filled = sections.map((s) => ({ title: s.title, items: s.items.filter((i) => i.a) })).filter((s) => s.items.length);

  // התשובות נכנסות לגוף המייל רק כשה-PDF לא צורף
  const textAnswers = o.withPdf ? "" : "\n\n" + filled.map((s) => s.title + "\n" + s.items.map((i) => "- " + i.q + ": " + i.a).join("\n")).join("\n\n");
  const text = lines.join("\n\n") + textAnswers +
    "\n\nרוצים לתקן או להוסיף משהו? השאלון שלכם, עם כל התשובות:\n" + o.edit +
    "\n\nרוצים למלא שאלון חדש, למשל לעסק נוסף? שאלון ריק:\n" + newUrl +
    "\n\nבברכה,\nדולב\nדולב שירותי תוכנה";

  const p = (t, extra) => '<p style="margin:0 0 12px;' + (extra || "") + '">' + t + "</p>";
  const link = (href, t) => '<a href="' + esc_(href) + '" style="color:#1f4f8f;font-weight:bold">' + t + "</a>";
  const htmlAnswers = o.withPdf ? "" : filled.map((s) => '<h2 style="color:#1f4f8f;font-size:16px;margin:18px 0 6px">' + esc_(s.title) + '</h2><table style="border-collapse:collapse;width:100%">' +
    s.items.map((i) => '<tr><td style="padding:4px 8px;border-bottom:1px solid #d9e3ee;width:42%;vertical-align:top;font-weight:bold">' + esc_(i.q) +
      '</td><td style="padding:4px 8px;border-bottom:1px solid #d9e3ee;white-space:pre-wrap">' + esc_(i.a) + "</td></tr>").join("") + "</table>").join("");
  const html = '<div dir="rtl" style="font-family:Assistant,Arial,sans-serif;font-size:15px;line-height:1.6;color:#0e2444;max-width:600px">' +
    lines.map((t) => p(esc_(t))).join("") + htmlAnswers +
    p("רוצים לתקן או להוסיף משהו? " + link(o.edit, "לשאלון שלכם, עם כל התשובות"), htmlAnswers ? "margin-top:20px" : "") +
    p("רוצים למלא שאלון חדש, למשל לעסק נוסף? " + link(newUrl, "לשאלון ריק")) +
    p('בברכה,<br>דולב<br><span style="color:#5a6a80">דולב שירותי תוכנה</span>', "margin-top:20px") + "</div>";
  return { subject: subject, text: text, html: html };
}

/* ---------- עזרים ---------- */

function cleanSections_(raw) {
  const str = (v, max) => String(v == null ? "" : v).slice(0, max);
  return (Array.isArray(raw) ? raw : []).slice(0, 30).map((s) => ({
    title: str(s && s.title, 200),
    items: (Array.isArray(s && s.items) ? s.items : []).slice(0, 60).map((i) => ({ q: str(i && i.q, 300), a: str(i && i.a, 5000).trim() })),
  }));
}

function answerOf_(sections, q) {
  for (const s of sections) for (const i of s.items) if (i.q === q && i.a) return i.a;
  return "";
}

function pdfName_(sections) {
  const biz = answerOf_(sections, "שם העסק");
  return ["שאלון-אתר"].concat(biz ? [biz] : []).join("-").replace(/[\\/:*?"<>|]+/g, "").trim().replace(/\s+/g, "-") + ".pdf";
}

function sheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty("SHEET_ID");
  if (id) return SpreadsheetApp.openById(id).getSheetByName(SHEET_NAME);
  const ss = SpreadsheetApp.create("שאלוני אתר: תשובות");
  props.setProperty("SHEET_ID", ss.getId());
  const sh = ss.getSheets()[0];
  sh.setName(SHEET_NAME);
  sh.appendRow(HEADERS);
  sh.setFrozenRows(1);
  sh.setRightToLeft(true);
  return sh;
}

function findRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let r = 0; r < ids.length; r++) if (ids[r][0] === id) return r + 2;
  return 0;
}

function takeDailySlot_() {
  const props = PropertiesService.getScriptProperties();
  const key = "sent-" + Utilities.formatDate(new Date(), "Asia/Jerusalem", "yyyy-MM-dd");
  const n = Number(props.getProperty(key) || 0);
  if (n >= DAILY_LIMIT) return false;
  props.setProperty(key, String(n + 1));
  return true;
}

const validId_ = (id) => /^[A-Za-z0-9]{20}$/.test(id);
const esc_ = (s) => String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const json_ = (o) => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
