/**
 * build-bookmarklet.js
 * --------------------
 * בונה את bookmarklet.txt ואת דף ההתקנה bookmarklet.html מתוך extractor.js.
 * [13.12.2026] הסימנייה מכילה את כל הקוד (אין טעינה חיצונית), בגלל ה-CSP של gov.il.
 *
 * הרצה (פעם אחת: npm i terser):
 *   node build-bookmarklet.js
 * אחרי כל שינוי ב-extractor.js מריצים שוב ומחליפים את הסימנייה בכרום.
 */
const fs = require('fs');
const path = require('path');
const { minify } = require('terser');

(async () => {
  const src = fs.readFileSync(path.join(__dirname, 'extractor.js'), 'utf8');
  const { code } = await minify(src, { compress: true, mangle: true, format: { comments: false } });
  const bookmarklet = 'javascript:' + encodeURIComponent(code);

  fs.writeFileSync(path.join(__dirname, 'bookmarklet.txt'), bookmarklet + '\n');

  const builtAt = new Date().toISOString().slice(0, 10);
  const html = `<!DOCTYPE html>
<html lang="he" dir="rtl">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>התקנת כפתור חילוץ ל-Word</title>
<style>
  body { font-family: Arial, sans-serif; max-width: 640px; margin: 48px auto; padding: 0 20px; line-height: 1.6; color: #1f2937; }
  h1 { font-size: 22px; }
  .btn { display: inline-block; background: #1a73e8; color: #fff; padding: 10px 18px; border-radius: 8px; text-decoration: none; font-weight: bold; cursor: grab; }
  ol li { margin-bottom: 8px; }
  .note { color: #6b7280; font-size: 13px; }
</style>
</head>
<body>
<h1>כפתור חילוץ דף gov.il ל-Word</h1>
<p>גררו את הכפתור הכחול אל סרגל הסימניות של כרום:</p>
<p><a class="btn" href="${bookmarklet.replace(/"/g, '&quot;')}">חילוץ ל-Word</a></p>
<ol>
  <li>אם סרגל הסימניות מוסתר: Ctrl+Shift+B (במק: Cmd+Shift+B).</li>
  <li>אם יש כבר כפתור חילוץ ישן בסרגל, מחקו אותו (קליק ימני ← מחיקה).</li>
  <li>פותחים דף ב-gov.il, לוחצים על הכפתור, וקובץ ה-Word יורד.</li>
</ol>
<p class="note">גרסה: ${builtAt}. הכפתור לא טוען שום קוד מבחוץ, ולכן עובד גם בדפים שחוסמים סקריפטים חיצוניים.</p>
</body>
</html>
`;
  fs.writeFileSync(path.join(__dirname, 'bookmarklet.html'), html);

  console.log(`bookmarklet.txt: ${bookmarklet.length} chars (minified code: ${code.length})`);
})();
