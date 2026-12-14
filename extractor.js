/**
 * govil-extractor.js
 * -------------------
 * חילוץ תוכן מדפי gov.il לקובץ Word, לצורך העלאה לסוכן התרגום.
 * רץ כ-bookmarklet עצמאי: כל הקוד בתוך הסימנייה (ראו bookmarklet.txt, נבנה
 * מהקובץ הזה ע"י build-bookmarklet.js).
 *
 * [13.12.2026] gov.il הוסיפו Content-Security-Policy לכל דפי /pages/
 * (script-src-elem מתיר רק 'self', *.gov.il וכמה דומיינים של גוגל). לכן
 * הגרסה הקודמת, שטענה את הקובץ הזה מ-Netlify ואת html-docx-js מ-jsdelivr,
 * נחסמה בכל דפי /pages/ (נתפס ב-/he/pages/gov38). דפי /service/ עדיין בלי
 * CSP. התיקון: אין יותר שום טעינה חיצונית. הקוד כולו בתוך הסימנייה (inline
 * מותר ב-CSP שלהם), ויצירת ה-docx נכתבה כאן מחדש (buildDocxBlob למטה) כך
 * שהיא מייצרת בדיוק את אותם קבצים ש-html-docx-js 0.3.1 ייצרה.
 *
 * תומך בשני "משפחות" תבניות:
 *   1. Angular (guide + info)  -> div[id^="htmlContent_"], ואופציונלית טאבים ב-nav[aria-label*="Guide chapters"]
 *   2. Service (תבנית ישנה)    -> div.ServiceContainer
 *   3. Unit (תבנית ישנה, /Departments/units/) -> div#UnitLogoTitle  [14.12.2026]
 *
 * מבוסס על ניתוח DOM בפועל של שלוש דוגמאות (08/2026):
 *   - /he/service/car_licence_renewal              (Service)
 *   - /he/pages/drivers-car-license-fee-boards      (Angular, עם טאבים)
 *   - /he/pages/topics_appointments_schedul_video   (Angular, בלי טאבים)
 *
 * הערה חשובה: קובץ ה-Word שנוצר משתמש בטכניקת altchunks (html-docx-js).
 * זה נפתח כמו שצריך ב-Microsoft Word, אבל לא ב-LibreOffice/Google Docs/Pages ישנים.
 * מספיק לצורך העלאה לסוכן התרגום, אבל שווה לדעת.
 */
(function () {
  'use strict';

  // ---------- עזרים כלליים ----------

  function sleep(ms) {
    return new Promise((resolve) => setTimeout(resolve, ms));
  }

  function escapeHtml(str) {
    return (str || '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  }

  function sanitizeFilename(name) {
    return (name || 'govil-content').replace(/[\\/:*?"<>|]/g, '').trim().slice(0, 80) || 'govil-content';
  }

  // ---------- יצירת docx בלי ספרייה חיצונית ----------
  // [13.12.2026] מחליף את html-docx-js (שנחסם ע"י ה-CSP של gov.il).
  // אותם ארבעה קבצי תבנית ואותו afchunk.mht כמו html-docx-js 0.3.1,
  // ארוזים ב-ZIP בלי דחיסה (STORE), כמו ברירת המחדל של JSZip 2 שהיא השתמשה בה.

  const DOCX_FILES_STATIC = {
    "[Content_Types].xml":
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\n  <Default Extension=\"rels\" ContentType=\n    \"application/vnd.openxmlformats-package.relationships+xml\" />\n  <Override PartName=\"/word/document.xml\" ContentType=\n    \"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>\n  <Override PartName=\"/word/afchunk.mht\" ContentType=\"message/rfc822\"/>\n</Types>\n",
    "_rels/.rels":
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n  <Relationship\n      Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\"\n      Target=\"/word/document.xml\" Id=\"R09c83fafc067488e\" />\n</Relationships>\n",
    "word/document.xml":
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<w:document\n  xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"\n  xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"\n  xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"\n  xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"\n  xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"\n  xmlns:ns6=\"http://schemas.openxmlformats.org/schemaLibrary/2006/main\"\n  xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"\n  xmlns:ns8=\"http://schemas.openxmlformats.org/drawingml/2006/chartDrawing\"\n  xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\"\n  xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"\n  xmlns:ns11=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\"\n  xmlns:dsp=\"http://schemas.microsoft.com/office/drawing/2008/diagram\"\n  xmlns:ns13=\"urn:schemas-microsoft-com:office:excel\"\n  xmlns:o=\"urn:schemas-microsoft-com:office:office\"\n  xmlns:v=\"urn:schemas-microsoft-com:vml\"\n  xmlns:w10=\"urn:schemas-microsoft-com:office:word\"\n  xmlns:ns17=\"urn:schemas-microsoft-com:office:powerpoint\"\n  xmlns:odx=\"http://opendope.org/xpaths\"\n  xmlns:odc=\"http://opendope.org/conditions\"\n  xmlns:odq=\"http://opendope.org/questions\"\n  xmlns:odi=\"http://opendope.org/components\"\n  xmlns:odgm=\"http://opendope.org/SmartArt/DataHierarchy\"\n  xmlns:ns24=\"http://schemas.openxmlformats.org/officeDocument/2006/bibliography\"\n  xmlns:ns25=\"http://schemas.openxmlformats.org/drawingml/2006/compatibility\"\n  xmlns:ns26=\"http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas\">\n  <w:body>\n    <w:altChunk r:id=\"htmlChunk\" />\n    <w:sectPr>\n      <w:pgSz w:w=\"12240\" w:h=\"15840\" w:orient=\"portrait\" />\n      <w:pgMar w:top=\"1440\"\n               w:right=\"1440\"\n               w:bottom=\"1440\"\n               w:left=\"1440\"\n               w:header=\"720\"\n               w:footer=\"720\"\n               w:gutter=\"0\"/>\n    </w:sectPr>\n  </w:body>\n</w:document>\n",
    "word/_rels/document.xml.rels":
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n  <Relationship Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk\"\n    Target=\"/word/afchunk.mht\" Id=\"htmlChunk\" />\n</Relationships>\n",
  };

  // זהה ל-getMHTdocument של html-docx-js (בלי חלקי תמונות: cleanHtml כבר מסירה את כל ה-img)
  function buildMht(html) {
    return (
      'MIME-Version: 1.0\n' +
      'Content-Type: multipart/related;\n' +
      '    type="text/html";\n' +
      '    boundary="----=mhtDocumentPart"\n' +
      '\n\n' +
      '------=mhtDocumentPart\n' +
      'Content-Type: text/html;\n' +
      '    charset="utf-8"\n' +
      'Content-Transfer-Encoding: quoted-printable\n' +
      'Content-Location: file:///C:/fake/document.html\n' +
      '\n' +
      html.replace(/=/g, '=3D') +
      '\n\n\n\n' +
      '------=mhtDocumentPart--\n'
    );
  }

  let crcTable = null;
  function crc32(bytes) {
    if (!crcTable) {
      crcTable = new Uint32Array(256);
      for (let n = 0; n < 256; n++) {
        let c = n;
        for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
        crcTable[n] = c >>> 0;
      }
    }
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) crc = crcTable[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
  }

  // ZIP מינימלי: STORE בלבד, שמות ASCII, בלי ZIP64 (קבצים קטנים בהרבה מ-4GB)
  function buildZip(files) {
    const enc = new TextEncoder();
    const d = new Date();
    const dosTime = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1);
    const dosDate = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
    const chunks = [];
    const central = [];
    let offset = 0;

    for (const [name, content] of files) {
      const nameBytes = enc.encode(name);
      const data = enc.encode(content);
      const crc = crc32(data);

      const local = new DataView(new ArrayBuffer(30));
      local.setUint32(0, 0x04034b50, true);
      local.setUint16(4, 10, true); // version needed
      local.setUint16(6, 0, true); // flags
      local.setUint16(8, 0, true); // STORE
      local.setUint16(10, dosTime, true);
      local.setUint16(12, dosDate, true);
      local.setUint32(14, crc, true);
      local.setUint32(18, data.length, true);
      local.setUint32(22, data.length, true);
      local.setUint16(26, nameBytes.length, true);
      local.setUint16(28, 0, true);
      chunks.push(new Uint8Array(local.buffer), nameBytes, data);

      const cen = new DataView(new ArrayBuffer(46));
      cen.setUint32(0, 0x02014b50, true);
      cen.setUint16(4, 20, true); // version made by
      cen.setUint16(6, 10, true);
      cen.setUint16(8, 0, true);
      cen.setUint16(10, 0, true);
      cen.setUint16(12, dosTime, true);
      cen.setUint16(14, dosDate, true);
      cen.setUint32(16, crc, true);
      cen.setUint32(20, data.length, true);
      cen.setUint32(24, data.length, true);
      cen.setUint16(28, nameBytes.length, true);
      cen.setUint32(42, offset, true);
      central.push(new Uint8Array(cen.buffer), nameBytes);

      offset += 30 + nameBytes.length + data.length;
    }

    const centralSize = central.reduce((n, a) => n + a.length, 0);
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true);
    end.setUint16(8, files.length, true);
    end.setUint16(10, files.length, true);
    end.setUint32(12, centralSize, true);
    end.setUint32(16, offset, true);

    return new Blob([...chunks, ...central, new Uint8Array(end.buffer)], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
  }

  function buildDocxBlob(html) {
    return buildZip([
      ['[Content_Types].xml', DOCX_FILES_STATIC['[Content_Types].xml']],
      ['_rels/.rels', DOCX_FILES_STATIC['_rels/.rels']],
      ['word/document.xml', DOCX_FILES_STATIC['word/document.xml']],
      ['word/afchunk.mht', buildMht(html)],
      ['word/_rels/document.xml.rels', DOCX_FILES_STATIC['word/_rels/document.xml.rels']],
    ]);
  }

  // ---------- Toast UI פשוט (מצב התקדמות) ----------

  function toast(msg) {
    let el = document.getElementById('__govil_extract_toast');
    if (!el) {
      el = document.createElement('div');
      el.id = '__govil_extract_toast';
      el.style.cssText =
        'position:fixed;bottom:20px;left:20px;z-index:2147483647;background:#1a73e8;color:#fff;' +
        'padding:10px 16px;border-radius:8px;font-family:Arial,sans-serif;font-size:14px;' +
        'box-shadow:0 2px 10px rgba(0,0,0,.35);direction:rtl;max-width:320px;';
      document.body.appendChild(el);
    }
    el.textContent = msg;
    clearTimeout(el._hideTimer);
    el._hideTimer = setTimeout(() => el.remove(), 4000);
    return el;
  }

  // ---------- זיהוי סוג עמוד ----------

  function detectPageType() {
    if (document.querySelector('div.ServiceContainer')) return 'service';
    if (document.querySelector('div[id^="htmlContent_"]')) return 'angular';
    // [17.8.2026] דף "שאלות ותשובות" טהור — למשל gov.il/he/pages/10052018_2
    // — בלי htmlContent_/ServiceContainer בכלל, רק רשימת קבוצות faqs_N
    // ישירות על העמוד. אותה קומפוננטת accordion שכבר מטופלת בתוך extractAngular
    // (findAdjacentFaqBlock/unwrapFaqQuestionButtons), רק בלי guide/info עוטף.
    // הבדיקה הזו אחרונה בכוונה: אם htmlContent_ כבר נמצא למעלה (עמוד guide
    // עם FAQ צמוד, כמו subsidy-faq), חוזרים 'angular' ולא מגיעים לכאן בכלל.
    // [14.12.2026] דף יחידה, למשל /he/Departments/units/freedom_of__information_law.
    // תבנית צד-שרת ישנה בלי htmlContent_/ServiceContainer. שאר סוגי /Departments/
    // שנבדקו (about, faq, General) מפנים היום ל-/pages/, ורק units נשאר בתבנית הזו.
    if (document.querySelector('#UnitLogoTitle')) return 'unit';
    if (document.querySelector('[id^="faqs_"]')) return 'faqOnly';
    return 'unknown';
  }

  // ---------- ניקוי HTML שחולץ (הסרת כפתורים/אייקונים/תמונות לא רלוונטיים לתרגום) ----------

  function cleanHtml(html) {
    const wrapper = document.createElement('div');
    wrapper.innerHTML = html || '';

    // הסרת אלמנטים לא רלוונטיים לתרגום, כולל widget השיתוף (שתפו:) של gov.il
    // הערה: לא מסירים h2[name="ServiceDescription"] כאן לפי selector עיוור —
    // בחלק מהדפים (למשל car_licence_renewal) הוא ריק לגמרי (זבל תבנית),
    // אבל בדפים אחרים (למשל digital-tachograph-card) ה-CMS שם בו את תקציר
    // השירות בפועל. ההסרה הגנרית של כותרות ריקות למטה מספיקה ובטוחה יותר —
    // מסירה אותו רק כשהוא באמת ריק, בלי לאבד תוכן אמיתי (נתפס ותוקן 9.8.2026).
    wrapper
      .querySelectorAll(
        'script, style, button, svg, img, iframe, nav, [aria-hidden="true"], .hidden-print, [name="AllSocialURLs"]'
      )
      .forEach((el) => el.remove());

    // שאריות ידועות של widget השיתוף שלא נתפסות ע"י ההסרות הכלליות (label בודד "שתפו:")
    wrapper.querySelectorAll('div, span, p').forEach((el) => {
      const t = el.textContent.trim();
      if (t === 'שתפו:' || t === 'שתפו') el.remove();
    });

    // הסרת קישורים ריקים (icon-only, למשל שאריות של כפתורי שיתוף) + ה-li/ul/ol שנשארים ריקים אחריהם
    let changed = true;
    while (changed) {
      changed = false;
      wrapper.querySelectorAll('a').forEach((a) => {
        if (!a.textContent.trim()) {
          a.remove();
          changed = true;
        }
      });
      wrapper.querySelectorAll('li, ul, ol, div, span').forEach((el) => {
        if (!el.textContent.trim() && el.children.length === 0) {
          el.remove();
          changed = true;
        }
      });
    }

    // הסרת כותרות ריקות (קיימות לפעמים כבר בדף המקור, למשל h2[name="ServiceDescription"])
    wrapper.querySelectorAll('h1, h2, h3, h4, h5, h6').forEach((h) => {
      if (!h.textContent.trim()) h.remove();
    });

    // הסרת attributes שגורמים לרעש (class/style עם hash-ים של Angular, onclick וכו')
    wrapper.querySelectorAll('*').forEach((el) => {
      el.removeAttribute('class');
      el.removeAttribute('style');
      el.removeAttribute('id');
      el.removeAttribute('onclick');
      el.removeAttribute('target');
    });

    return wrapper.innerHTML.trim();
  }

  // בעמודי Service, הכותרת (h1) כבר נמצאת בתוך אזור התוכן עצמו (בשונה מעמודי Angular,
  // שם היא חיה מחוץ ל-htmlContent). בודקים את זה כדי לא להזריק כותרת כפולה.
  function contentAlreadyStartsWithTitle(rawHtml, title) {
    const wrapper = document.createElement('div');
    wrapper.innerHTML = rawHtml || '';
    const firstHeading = wrapper.querySelector('h1, h2, h3');
    if (!firstHeading) return false;
    const normalize = (s) => (s || '').replace(/\s+/g, ' ').trim();
    return normalize(firstHeading.textContent) === normalize(title);
  }

  // [17.8.2026] פותחת אקורדיונים מקופלים בתוך container (בלולאה, לכיסוי
  // אקורדיונים מקוננים). נשמר כרשת ביטחון כללית לעמודים שבהם תוכן מקופל
  // באמת lazy — אבל ראו ההערה למטה: זה *לא* היה שורש הבאג ב-subsidy-faq.
  async function expandAllCollapsedSections(container) {
    if (!container) return 0;
    let totalOpened = 0;
    for (let round = 0; round < 5; round++) {
      const collapsed = Array.from(container.querySelectorAll('[aria-expanded="false"]'));
      if (collapsed.length === 0) break;
      collapsed.forEach((el) => el.click());
      totalOpened += collapsed.length;
      await sleep(200); // מרווח לרינדור התוכן שנחשף
    }
    return totalOpened;
  }

  // [17.8.2026, גרסה 2 — אחרי בדיקת קובץ MHTML אמיתי של הדף החי] האבחון
  // המדויק: בלוק "שאלות ותשובות" (id="faqs_N") הוא *לא* צאצא של
  // htmlContent_N בכלל — הוא אח שלו, div נפרד תחת אותו הורה (לצד
  // h3#content_title). לכן:
  //   1. חיפוש [aria-expanded="false"] בתוך htmlContent עצמו (גרסה 1 של
  //      התיקון) תמיד מצא אפס תוצאות — לא הייתה טעות במנגנון עצמו, רק
  //      בקונטיינר שחיפשנו בו.
  //   2. תוכן התשובות כבר קיים ב-DOM גם כשהפריט מקופל (רק גובה מוסתר
  //      ב-CSS, לא lazy-render אמיתי) — אומת על כמה שאלות שונות. לא היינו
  //      חייבים בכלל ללחוץ, רק לאסוף את הבלוק הנכון.
  //   3. כותרת כל שאלה עטופה ב-<button aria-expanded=...>, ו-cleanHtml
  //      הכללית (למטה) כבר מוחקת כל תגית button — בלי טיפול נפרד זה מוחק
  //      גם את טקסט השאלה עצמו, לא רק את מנגנון הקיפול.
  function findAdjacentFaqBlock(contentEl) {
    if (!contentEl || !contentEl.parentElement) return null;
    return contentEl.parentElement.querySelector('[id^="faqs_"]');
  }

  function unwrapFaqQuestionButtons(container) {
    if (!container) return;
    container.querySelectorAll('button[aria-expanded]').forEach((btn) => {
      while (btn.firstChild) btn.parentNode.insertBefore(btn.firstChild, btn);
      btn.remove();
    });
  }

  // [14.12.2026] בדף בעל תפקיד (למשל /he/pages/kobi-haber-ceo) יש כמה בלוקי
  // htmlContent_N אחים באותו קונטיינר: הראשון מכיל רק את התמונה
  // (htmlContent_0), והטקסט נמצא בבלוק הבא (htmlContent_2). querySelector לקח
  // רק את הראשון, ו-cleanHtml מסירה את התמונה, ולכן בקובץ נשארה רק הכותרת.
  // עכשיו אוספים את כל בלוקי htmlContent_ האחים, לפי סדר הופעתם בדף.
  function getContentBlocks(contentEl) {
    if (!contentEl) return [];
    if (!contentEl.parentElement) return [contentEl];
    return Array.from(contentEl.parentElement.children).filter((el) => /^htmlContent_/.test(el.id));
  }

  async function collectContentHtml(contentEl) {
    const blocks = getContentBlocks(contentEl);
    for (const block of blocks) await expandAllCollapsedSections(block);
    return blocks.map((block) => block.innerHTML).join('\n');
  }

  // ---------- חילוץ: תבנית Angular (guide + info) ----------

  async function waitForContentSwap(prevHtml, timeoutMs = 4000, intervalMs = 100) {
    const start = Date.now();
    while (Date.now() - start < timeoutMs) {
      const el = document.querySelector('div[id^="htmlContent_"]');
      if (el && el.innerHTML !== prevHtml) return el;
      await sleep(intervalMs);
    }
    return document.querySelector('div[id^="htmlContent_"]'); // best effort
  }

  async function extractAngular() {
    const sections = [];
    const tabsNav = document.querySelector(
      'nav[aria-label*="Guide chapters"], nav[aria-label*="פרקי המדריך"]'
    );
    const tabButtons = tabsNav ? Array.from(tabsNav.querySelectorAll('button[id^="sideNav_"]')) : [];

    if (tabButtons.length === 0) {
      // עמוד מידע ללא טאבים - פרק יחיד
      const contentEl = document.querySelector('div[id^="htmlContent_"]');
      const titleEl =
        document.getElementById('content_title') ||
        document.getElementById('contentPageHeadTitle') ||
        document.querySelector('h1');
      const contentHtml = await collectContentHtml(contentEl); // [14.12.2026]
      const faqEl = findAdjacentFaqBlock(contentEl); // [17.8.2026]
      await expandAllCollapsedSections(faqEl);
      unwrapFaqQuestionButtons(faqEl);
      sections.push({
        title: titleEl ? titleEl.textContent.trim() : document.title,
        html: contentHtml + (faqEl ? faqEl.innerHTML : ''),
      });
      return sections;
    }

    // עמוד מדריך עם כמה טאבים - לעבור על כולם
    for (let i = 0; i < tabButtons.length; i++) {
      const btn = tabButtons[i];
      const label = (btn.querySelector('span') || btn).textContent.trim();
      toast(`סורק לשונית ${i + 1} מתוך ${tabButtons.length}: ${label}`);

      const before = document.querySelector('div[id^="htmlContent_"]');
      const prevHtml = before ? before.innerHTML : null;

      btn.click();
      const contentEl = await waitForContentSwap(prevHtml);
      await sleep(150); // מרווח ביטחון קטן לרינדור מלא
      const contentHtml = await collectContentHtml(contentEl); // [14.12.2026]
      const faqEl = findAdjacentFaqBlock(contentEl); // [17.8.2026] — כאן נתפס הבאג בפועל
      await expandAllCollapsedSections(faqEl);
      unwrapFaqQuestionButtons(faqEl);

      const titleEl = document.getElementById('content_title');
      sections.push({
        title: (titleEl ? titleEl.textContent.trim() : '') || label,
        html: contentHtml + (faqEl ? faqEl.innerHTML : ''),
      });
    }
    return sections;
  }

  // ---------- חילוץ: תבנית "שאלות ותשובות" טהורה (בלי guide/info עוטף) ----------
  // [17.8.2026] דוגמה: gov.il/he/pages/10052018_2. כל העמוד בנוי מרשימת
  // קבוצות faqs_N ישירות (בלי htmlContent_/ServiceContainer בכלל). כל קבוצה
  // הופכת לפרק נפרד בקובץ הסופי — המקבילה הכי טבעית ל"טאב" בתבנית Angular
  // guide. כותרת הקבוצה (faqs_N_head_title, תג h3) כבר חלק מה-innerHTML
  // באופן טבעי, אז contentAlreadyStartsWithTitle הקיימת מזהה את זה נכון
  // ולא מזריקה כותרת כפולה — בלי שום שינוי שם.
  async function extractFaqOnlyPage() {
    const sections = [];
    const groups = Array.from(document.querySelectorAll('[id^="faqs_"]')).filter((el) =>
      /^faqs_\d+$/.test(el.id)
    );

    for (let i = 0; i < groups.length; i++) {
      const group = groups[i];
      const headEl = document.getElementById(`${group.id}_head_title`);
      const title = headEl ? headEl.textContent.trim() : `שאלות ותשובות ${i + 1}`;
      toast(`סורק קבוצה ${i + 1} מתוך ${groups.length}: ${title}`);

      await expandAllCollapsedSections(group);
      unwrapFaqQuestionButtons(group);

      sections.push({ title, html: group.innerHTML });
    }
    return sections;
  }

  // ---------- חילוץ: תבנית Service (ישנה) ----------

  async function extractService() {
    const contentEl = document.querySelector('div.ServiceContainer');
    const titleEl = document.querySelector('.PageTitle') || document.querySelector('h1');
    await expandAllCollapsedSections(contentEl);
    const faqEl = findAdjacentFaqBlock(contentEl); // [17.8.2026] הגנה זהה, לא נבדק על תבנית Service בפועל
    await expandAllCollapsedSections(faqEl);
    unwrapFaqQuestionButtons(faqEl);
    return [
      {
        title: titleEl ? titleEl.textContent.trim() : document.title,
        html: (contentEl ? contentEl.innerHTML : '') + (faqEl ? faqEl.innerHTML : ''),
      },
    ];
  }

  // ---------- חילוץ: תבנית Unit (ישנה, /Departments/units/) ----------
  // [14.12.2026] כל התוכן יושב בשורה אחת (div.row.row-gov) עם שתי עמודות:
  // הראשית (אודות [name=ContentDescription], UnitContent_N, בעלי תפקידים,
  // קבצים וקישורים) והצדדית (צרו קשר). לוקחים את השורה כולה, בדיוק כמו
  // שבתבנית Service לוקחים את כל ServiceContainer.
  async function extractUnit() {
    const titleEl = document.querySelector('#UnitLogoTitle h1') || document.querySelector('h1');
    const descEl = document.querySelector('[name="ContentDescription"]');
    const contentEl = descEl ? descEl.closest('div.row.row-gov') : null;
    await expandAllCollapsedSections(contentEl);
    return [
      {
        title: titleEl ? titleEl.textContent.trim() : document.title,
        html: contentEl ? contentEl.innerHTML : '',
      },
    ];
  }

  // ---------- בניית ה-Word והורדה ----------

  function buildAndDownloadDocx(pageTitle, sections) {
    const bodyParts = sections.map((sec, idx) => {
      const pageBreak = idx > 0 ? '<br clear="all" style="page-break-before:always">' : '';
      const skipOwnTitle = contentAlreadyStartsWithTitle(sec.html, sec.title);
      const titleHtml = skipOwnTitle ? '' : `<h2>${escapeHtml(sec.title)}</h2>\n`;
      return `${pageBreak}${titleHtml}${cleanHtml(sec.html)}`;
    });

    const fullHtml = `<!DOCTYPE html>
<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
<head><meta charset="utf-8"><title>${escapeHtml(pageTitle)}</title></head>
<body dir="rtl" style="direction:rtl; text-align:right; font-family:Arial, sans-serif;">
${bodyParts.join('\n')}
</body>
</html>`;

    const blob = buildDocxBlob(fullHtml);
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${sanitizeFilename(pageTitle)}.docx`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }

  // ---------- ראשי ----------

  async function main() {
    try {
      toast('מחלץ תוכן...');

      const pageType = detectPageType();
      let sections = [];

      if (pageType === 'service') {
        sections = await extractService();
      } else if (pageType === 'angular') {
        sections = await extractAngular();
      } else if (pageType === 'unit') {
        sections = await extractUnit();
      } else if (pageType === 'faqOnly') {
        sections = await extractFaqOnlyPage();
      } else {
        alert('לא זוהה מבנה עמוד מוכר (לא Service, לא Angular guide/info, לא דף יחידה, ולא דף שאלות-ותשובות טהור). אולי זה סוג עמוד חדש שצריך למפות.');
        return;
      }

      const emptyCount = sections.filter((s) => !s.html || !s.html.trim()).length;
      if (emptyCount > 0) {
        console.warn(`govil-extractor: ${emptyCount} מתוך ${sections.length} פרקים חזרו ריקים`);
      }

      const pageTitle = (document.querySelector('h1') || {}).textContent?.trim() || document.title;
      buildAndDownloadDocx(pageTitle, sections);
      toast(`הקובץ הורד בהצלחה ✓ (${sections.length} פרקים)`);
    } catch (err) {
      console.error('govil-extractor error:', err);
      alert('שגיאה בחילוץ התוכן: ' + err.message);
    }
  }

  main();
})();
