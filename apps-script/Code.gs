/**
 * TV360 – יצירת עותק חתום של ההסכם ב-Google Docs בכל מילוי של הטופס.
 *
 * מקבל POST (text/plain עם JSON) מ-index.html, מעתיק את מסמך ההסכם המקורי
 * לתיקייה, ממלא את הפרטים, מוסיף את תמונת החתימה ונספח אישור דיגיטלי.
 */

// ===== הגדרות =====
const TEMPLATE_ID = '14fINh_lnpF5UmjilV8ctQPBqT7WJ5Vmv1ZKVC_ByyMw'; // ההסכם המקורי
const FOLDER_ID   = '1nAL3HSufGWwZ_GfCoy2R7vJGAJdmgxr7';                            // התיקייה שבה יישמרו העותקים
const SAVE_PDF    = false;                                           // לשמור גם PDF לצד ה-Docs
const SCRIPT_VERSION = 'v9-signatures-table';
const SAVE_SIGNATURE_PNG = false;                                    // לשמור גם את החתימה כקובץ תמונה נפרד
const NOTIFY_EMAIL = '';                                             // אופציונלי: מייל להתראה על כל הסכם חדש
const MAX_SIGNATURE_CHARS = 800000;                                  // הגנה מפני בקשות ענקיות

function doPost(e) {
  console.log('script version: ' + SCRIPT_VERSION);
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = parseAndValidate_(e);
    const result = createSignedCopy_(d);
    if (NOTIFY_EMAIL) notify_(d, result);
    return json_({ ok: true });
  } catch (err) {
    console.error(err && err.stack || err);
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

// בדיקה ידנית בדפדפן: מציג שהסקריפט חי (לא יוצר כלום)
function doGet() { return json_({ ok: true, service: 'tv360-agreements', version: SCRIPT_VERSION, savePdf: SAVE_PDF }); }

// ===== ולידציה =====
function parseAndValidate_(e) {
  if (!e || !e.postData || !e.postData.contents) throw new Error('empty request');
  if (e.postData.contents.length > MAX_SIGNATURE_CHARS + 5000) throw new Error('request too large');
  const d = JSON.parse(e.postData.contents);

  const clean = (s, max) => String(s == null ? '' : s).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
  const out = {
    fullName: clean(d.fullName, 80),
    business: clean(d.business, 100),
    taxId: String(d.taxId || '').replace(/\D/g, ''),
    phone: clean(d.phone, 20),
    email: clean(d.email, 120).toLowerCase(),
    signature: String(d.signature || ''),
    agreementVersion: clean(d.agreementVersion, 40),
    submittedAt: clean(d.submittedAt, 40),
    userAgent: clean(d.userAgent, 300),
    pageUrl: clean(d.pageUrl, 200)
  };
  if (d.confirmedRead !== true) throw new Error('agreement not confirmed');
  if (out.fullName.length < 2) throw new Error('missing name');
  if (out.business.length < 1) throw new Error('missing business');
  if (!/^\d{9}$/.test(out.taxId)) throw new Error('bad tax id');
  if (!/^[\d\-+\s()]{9,20}$/.test(out.phone)) throw new Error('bad phone');
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(out.email)) throw new Error('bad email');
  if (!/^data:image\/png;base64,/.test(out.signature)) throw new Error('bad signature');
  if (out.signature.length > MAX_SIGNATURE_CHARS) throw new Error('signature too large');
  return out;
}

// ===== יצירת המסמך =====
function createSignedCopy_(d) {
  const tz = 'Asia/Jerusalem';
  const now = new Date();
  const dateStr = Utilities.formatDate(now, tz, 'dd/MM/yyyy');
  const stamp = Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm:ss');
  const fileDate = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH-mm');

  const safe = s => s.replace(/[\\\/:*?"<>|]/g, '').slice(0, 60);
  const name = 'הסכם TV360 - ' + safe(d.fullName) + ' - ' + safe(d.business) + ' - ' + fileDate;

  const folder = DriveApp.getFolderById(FOLDER_ID);
  const copy = DriveApp.getFileById(TEMPLATE_ID).makeCopy(name, folder);
  try {
  const doc = DocumentApp.openById(copy.getId());
  const body = doc.getBody();

  // 1) מילוי השדות שבתבנית (ההסכם המקורי לא משתנה)
  replace_(body, '[תאריך החתימה]', dateStr);
  replace_(body, '[שם הלקוח/החברה]', d.business + ' (' + d.fullName + ')');
  replace_(body, '[מספר]', d.taxId);

  // 2) בלוק החתימות בסוף ההסכם: טל, גל והלקוח (טבלה עם תמונות החתימה ושם מתחת לכל אחת)
  const clientSig = Utilities.newBlob(
    Utilities.base64Decode(d.signature.split(',')[1]), 'image/png', 'signature-client.png');
  const talSig = Utilities.newBlob(Utilities.base64Decode(SIGNATURE_TAL_B64), 'image/png', 'signature-tal.png');
  const galSig = Utilities.newBlob(Utilities.base64Decode(SIGNATURE_GAL_B64), 'image/png', 'signature-gal.png');

  const hit = body.findText('שם הלקוח \\+ שם העסק');
  if (!hit) throw new Error('client signature line not found in template');
  let par = hit.getElement();
  while (par.getType() !== DocumentApp.ElementType.PARAGRAPH && par.getParent()) par = par.getParent();
  par = par.asParagraph();

  // שורות החתימה המקוריות: ה-"(חתימה וחותמת)" מוחלף בהפניה לטבלה שמתחת
  par.replaceText('\\(חתימה וחותמת\\)', '(החתימות להלן)');

  const idx = body.getChildIndex(par);
  const table = body.insertTable(idx + 1, [
    ['', '', ''],
    ['טל וייסמן', 'גל אורן', d.fullName + '\n' + d.business]
  ]);
  table.setBorderWidth(0);
  const put = (col, blob, maxW) => {
    const cellPar = table.getCell(0, col).getChild(0).asParagraph();
    cellPar.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    const img = cellPar.appendInlineImage(blob);
    const w = img.getWidth(), h = img.getHeight();
    if (w > maxW) { img.setWidth(maxW); img.setHeight(Math.round(h * maxW / w)); }
  };
  put(0, talSig, 130);
  put(1, galSig, 130);
  put(2, clientSig, 160);
  for (let c = 0; c < 3; c++) {
    table.getCell(1, c).getChild(0).asParagraph().setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  }

  // 3) נספח אישור דיגיטלי (עותק של פסקה קיימת כדי לשמור על כיווניות RTL)
  const proto = findParagraph_(body, 'ולראיה');
  const add = text => {
    const p = proto ? body.appendParagraph(proto.copy()) : body.appendParagraph('');
    p.setText(text);
    p.setBold(false);
    return p;
  };
  body.appendPageBreak();
  add('נספח – אישור דיגיטלי של הלקוח').setBold(true);
  add('שם מלא: ' + d.fullName);
  add('שם העסק: ' + d.business);
  add('ת.ז / ח.פ: ' + d.taxId);
  add('טלפון: ' + d.phone);
  add('מייל: ' + d.email);
  add('הלקוח אישר שקרא והבין את ההסכם עד סופו, וחתם עליו באמצעות חתימה דיגיטלית.');
  add('מועד האישור: ' + stamp + ' (שעון ישראל)');
  add('גרסת הסכם: ' + d.agreementVersion);
  add('מקור: ' + d.pageUrl);
  add('מכשיר/דפדפן: ' + d.userAgent);

  doc.saveAndClose();

  let pdfId = null;
  if (SAVE_PDF) {
    const pdf = DriveApp.getFileById(copy.getId()).getAs('application/pdf').setName(name + '.pdf');
    pdfId = folder.createFile(pdf).getId();
  }
  if (SAVE_SIGNATURE_PNG) {
    folder.createFile(clientSig.copyBlob().setName(name + ' - חתימה.png'));
  }
  return { docId: copy.getId(), pdfId: pdfId, name: name };
  } catch (err) {
    try { copy.setTrashed(true); } catch (x) {}   // לא משאירים עותק חלקי בתיקייה
    throw err;
  }
}

// ===== עזרים =====
// replaceText עובד עם regex: מבצעים escape לטקסט החיפוש ולטקסט ההחלפה
function replace_(body, find, value) {
  body.replaceText(find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), esc_(value));
}
function esc_(s) { return String(s).replace(/\\/g, '\\\\').replace(/\$/g, '\\$'); }

function findParagraph_(body, text) {
  const r = body.findText(text);
  if (!r) return null;
  let el = r.getElement();
  while (el.getType() !== DocumentApp.ElementType.PARAGRAPH && el.getParent()) el = el.getParent();
  return el.getType() === DocumentApp.ElementType.PARAGRAPH ? el.asParagraph() : null;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function notify_(d, r) {
  MailApp.sendEmail(NOTIFY_EMAIL, 'הסכם TV360 חדש נחתם – ' + d.fullName + ' (' + d.business + ')',
    'נוצר מסמך חדש:\nhttps://docs.google.com/document/d/' + r.docId + '/edit\n\n' +
    'טלפון: ' + d.phone + '\nמייל: ' + d.email);
}

// הרצה ידנית אחת (מתוך העורך) כדי לאשר הרשאות ולבדוק שהכול עובד – ללא טופס
function testRun() {
  const tinyPng = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAZAAAACMCAYAAABS3P+YAAAFg0lEQVR42u3dSY7VShBAUeqpZiyCdbIC1skiGJtRSWDZz112kXHOrPgS/LLTvg77NR/LsnwDgKteNgEAAgKAgAAgIAAICAAICAACAoCAACAgAAgIAAgIAAICgIAAICAACAgACAgAAgKAgAAgIAAICAAICAACAoCAACAgAAgIAAgIAAICgIAAICAACAgACAgAAgKAgAAgIAAICAAICABNfNoE/Xz/8XNZ/9mf378+bBkggo9lWWyFAcKxR1AAAeFyPIQEGJlnIIHCczc+ADV4BtLZerI4isTXfzeRAALCraAICdCbZyANrWNw5eT/bjIREaAHz0ACTSZ7ofBsBBAQbodERAAB4XRIRAToyUP04BFZR+Pfnz0bmc+T52hgAuFwEjGRzBmOrf3p/UGYQCg+iWAysVWozct4JzvAfUBjjvVTYkKFp9zCgqBT55k4uMWFgPDoitMJZN7pVUjoyS2shgf+0Ym+9r/tdsZ8ARlx7THm2qmx300glXZa7wPYJGIS9ckFzkG1/x0BCbjTRISnIXFLCwEZ+DbD1avC1hFx8sgXkggXPQiIeKyC0SMcZ08e9p6IWAu5972AdAzH3sPq0R5UenDK0doUkTkvaGse+wJSYeqIdBXipJHzZODZCAIiHlBlMhURzvA+kIThEMCx98OdE741Qe2pVUAcYE4YwYLRev94A6qAXOEWVtKTrZNC2/UTIR57/4bbWZhAXJG54gw0afSOvnVh+jjD94E4iDZ/byeL+uEY/RV7W992+eT/2bqqd8HRa7uaQMTj9u/qhHDtBBBxWz29fetZW99bgLW3s4CYPC79zm5t5AhHqQhk+lTgEZ8VuYUlHiG2mSvKedfL3lcmZ72lFeVFBS22rQlEPC5daWb+nols4ShxjKy/jyLqMVYzGiV+/17bVUDE43REstyyEY4yx8reK4IiHWuRH3C3ICDicXp7bJ0QZn5IKhzPjpl3LymNsm6uBCTjekgfEPG4f+BEvKIUjnbHztF7EiJExPnhvVfmxW9xlDHLu5fPfBWx9VFuv0f8IEf7/38pX4XltennDpTZP8Ii6zOd2uvkyqur9qbYr597bvvW7+o2gUx2NWWbnN8mkaaQs59NZeIot++PtqOv3BWQsFedThLXD+ytPx89IsIx9gXY0cuBhURAmPQKc/SICEeciAhJHKmegZg+2pwsanwQ36gnPLa36dOT/NHfM8IzEhK9jFc8ymzDK9tspG3ugej46+XJBFljf1ozx15ZFrJ4tL9i9+VE1kvJv8utLRNI93CIR76Au5LMc2yXWmfWTPIJRDzGvhJ1tUjNiWQ9mZhQTCDiYRIxgfBoIil5EcSEE8jeScoCGHcScWVIq4kEE8hwV7iMPSGaQKw100cdnzMvEjt+3KvFGt9wB0fnANOuCUQ8TCMmEBAQ8aDu1+SKB9QT9iG6h+Xz3mZY72e3HWBM03wWlnDMsf+OPvvI/gYBgVsheTeBAm35OHeGDUnpKcPUAgLidoaQAANwC4swIXl3EWHygEkC4g1htA4K0F7xW1hfV4YecgIIyOV47P0MgIBs8r0PAAIiIgC0DYiIAAjIkBHxHhCAyQNiEgEQEBGBi5MxZNDs+0CODrAzt6J8ZS2ZYmBtIyAVD0wHGCYDxwtJAlL6gHZAiMGsJ9sI4XP80e0rbZ8cIBauIFgvgkTigNxZ4BaYE5Q1IEjWioDg5OAgR5AEBAemAwxByni8CIiDQgxAkG7xjYRiADQ+hmZ5ebmAiAEgSLe4hdVxZ4gBYAIRAzEABEQMBAFg6ICIAYCANCUGAAIiBgCBeRUWALe8bAIABAQAAQFAQAAQEAAQEAAEBAABAUBAABAQABAQAAQEAAEBQEAAEBAAEBAABAQAAQFAQADI4i8DRtgNDLiNlQAAAABJRU5ErkJggg==';  // חתימה לדוגמה (גרפיטי) כדי שתראה במסמך
  const fake = { postData: { contents: JSON.stringify({
    fullName: 'ישראל בדיקה', business: 'עסק לבדיקה', taxId: '123456789', phone: '050-0000000',
    email: 'test@example.com', signature: tinyPng, agreementVersion: 'TV360-v1', confirmedRead: true,
    submittedAt: new Date().toISOString(), userAgent: 'testRun', pageUrl: 'manual-test' }) } };
  console.log(doPost(fake).getContent());
}
