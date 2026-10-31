# Africa Israel — Worklog

## Contracts — מיגרציה ל-List-Based Storage (2026-10-31)

### רקע
עד עכשיו: Add-in שומר ל-`FieldsUpdateHelper` (POST חדש כל פעם) → Power Automate Flow מעתיק לספריית המסמכים → Add-in טוען מהספרייה.
**בעיות:** Flow נכשל כשהקובץ פתוח, כפילויות ב-FieldsUpdateHelper, תלות ב-Flow.

### ארכיטקטורה חדשה
- **שמירה:** Add-in → upsert ל-FieldsUpdateHelper (חיפוש לפי Title==itemId, PATCH אם קיים / POST אם חדש)
- **טעינה:** Add-in קורא מ-FieldsUpdateHelper (לפי Title==itemId). Fallback לספרייה למסמכים ישנים.
- **ספרייה:** תציג Lookup columns מ-FieldsUpdateHelper (display only)
- **Flow:** יימחק

### מה נעשה (קוד — טרם נבדק)

#### Add-in (`taskpane.ts`):
1. **`saveToHelper` → upsert** — לפני POST, מחפש פריט עם `$filter=fields/Title eq '{itemId}'`. אם נמצא → PATCH fields, אחרת → POST חדש
2. **`loadFromLibraryIntoUI` → `loadFromHelperIntoUI`** — קורא מ-FieldsUpdateHelper לפי Title==itemId. אם אין פריט (מסמך ישן) → fallback ל-`loadFromLibraryIntoUI_legacy` שקורא מהספרייה
3. **הודעת שמירה** — `showSaveSuccessMessage`: "השינויים נשמרו בהצלחה / הנתונים עודכנו במערכת" (במקום "סגור את המסמך")
4. **Build עבר** — `npm run build` ללא שגיאות

#### ContractTemplates (כפתור מיגרציה):
5. **`HelperMigrationService.ts`** — service חדש שעובר על כל פריטי Shared Documents, קורא שדות, ויוצר/מעדכן פריטים ב-FieldsUpdateHelper (Title=itemId)
6. **כפתור "התחל מיגרציה"** — גלוי ב-UI (לא מוסתר). מציג התקדמות: חדשים/עודכנו/דולגו/שגיאות
7. **Build עבר** — `gulp build` ללא שגיאות

### מה נשאר לעשות

#### שלב א — בדיקה והרצה (אנחנו + את):
- [ ] `gulp serve` על ContractTemplates → לחיצה על "התחל מיגרציה" → לוודא שרץ ומעתיק נתונים
- [ ] לפתוח מסמך עם ה-Add-in → לוודא שהטעינה מ-FieldsUpdateHelper עובדת
- [ ] לשמור מסמך → לוודא ש-upsert עובד (PATCH לפריט קיים)
- [ ] לפתוח מסמך **ישן** (שאין לו פריט ב-Helper) → לוודא ש-fallback לספרייה עובד

#### שלב ב — העלאת Add-in:
- [ ] להעלות `dist/taskpane.js` + `dist/taskpane.html` לשרת `m.res.afi-g.com/contracts/`

#### שלב ג — SharePoint (ידני):
- [ ] להפוך את FieldsUpdateHelper לרשימה קבועה עם סוגי עמודות נכונים
- [ ] ליצור Lookup columns בספריית Shared Documents שמצביעים ל-FieldsUpdateHelper
- [ ] למחוק את ה-Power Automate Flow
- [ ] למחוק עמודות ישנות בספרייה (אחרי וידוא שהכל עובד)

#### שלב ד — ניקוי:
- [ ] להסתיר/למחוק כפתור המיגרציה ב-ContractTemplates
- [ ] להסיר את `loadFromLibraryIntoUI_legacy` מה-Add-in (אחרי שכל המסמכים מוגרים)

---

## Contracts Templates — v1.0.0.6 (2026-10-07)

### שינויים
- **החזרת פתיחת תבנית לדפדפן** — שונה מ-`ms-word:ofe|u|` (Word Desktop) חזרה ל-`?web=1` + `window.open` (פתיחה בדפדפן)
- **כפתורי ייבוא ספקים + ערכי מדד** — קוד ייבוא מוסתר (`{false && ...}`) נשאר כדוגמה

### סטטוס: sppkg מוכן להתקנה ב-App Catalog

---

## Contracts — ייבוא ספקים + ערכי מדד (2026-10-05)

### מה נעשה
1. **ייבוא 7,040 ספקים** מאקסל → רשימת "רשימת ספקים" ב-ContractsNEW. הושלם בהצלחה.
2. **ייבוא 5,365 ערכי מדד** מאקסל → רשימת "ערכי מדד" ב-ContractsNEW. הושלם בהצלחה.
3. **שיטת עבודה:** PnP PowerShell לא עבד (tenant חוסם ClientId/DeviceLogin). הפתרון: כפתורי ייבוא זמניים ב-SPFx Web Part (ContractTemplates) — Excel → CSV → TypeScript data array → `list.items.add()` בלולאה.
4. **מיפוי עמודות ספקים:** Title, Address, SupplierType (Lookup → סוגי ספקים, שולחים SupplierTypeId), cmtSplrCode, AfricaVendorCode.
5. **מיפוי עמודות מדד:** Title (=MadadID), MadadDate, MadadValue.

### קבצים זמניים (מוסתרים, לא למחוק עדיין — משמשים כדוגמה להמרה)
- `ContractsAddin/export_suppliers_csv.py` — Excel → CSV
- `ContractTemplates/src/.../data/suppliersData.ts` — 7,040 שורות כ-TS array
- `ContractTemplates/src/.../data/madadData.ts` — 5,365 שורות כ-TS array
- `ContractTemplates/src/.../services/SupplierImportService.ts` — service ספקים
- `ContractTemplates/src/.../services/MadadImportService.ts` — service מדד
- כפתורי ייבוא ב-ContractsTemplates.tsx — מוסתרים (`{false && ...}`), TODO למחיקה עתידית

---

## Contracts — Add-in (2026-10-05)

### שינויים שנעשו (compiled, נשלח לרונן להעלאה 2026-10-06 — ממתין לבדיקה)
1. **שינוי ערכי "אופן התמורה"** — הוחלפו מ-"אופן 1/2/3" ל: למדידה | מחיר קבוע/פאושלי | אחוז מהעלות (hardcoded ב-HTML)
2. **חיבור רשימת "ערכי מדד"** — שדה תאריך מדד הפך מ-input date ל-select שנטען מרשימת SP חדשה (`ערכי מדד`, שדות: `MadadDate` + `MadadValue`). בחירת תאריך ממלאת את שדה נקודות המדד אוטומטית. שדה הנקודות הפך ל-readonly.
3. **תיקון שמירת עיצוב בעדכון מסמך** — `updateDocumentFields` שומר את עיצוב כל Content Control (גופן, גודל, bold, italic, צבע, יישור פסקה) לפני `insertText` ומשחזר אחריו. מונע שיבוש גופנים וכיווניות בלחיצות חוזרות על "עדכון מסמך".

### קבצים להעלאה
- `Contracts/OfficAddin/ContractsAddin/dist/taskpane.js` + `dist/taskpane.html` → `m.res.afi-g.com/contracts/`

### TODO — Contracts Add-in + Templates

1. ~~העלאת קבצי Add-in לשרת~~ ✅ נשלח לרונן (2026-10-06), ממתין לבדיקה אחרי התקנה
2. ~~ייבוא ערכי מדד מאקסל~~ ✅ יובאו 5,365 ערכים (2026-10-05)
3. ~~החזרת פתיחה לאונליין~~ ✅ הוחזר ל-`?web=1` + `window.open` (ב-ContractTemplates)
4. ~~תיקון עיצוב מסמכים~~ ✅ `updateDocumentFields` שומר ומשחזר font + alignment
5. **בעיית Flow + קובץ פתוח** — משתמשים לא סוגרים את הקובץ אחרי שמירה וה-Flow נכשל כי הקובץ נעול. פתרון מוצע: לשמור נתונים לרשימה נפרדת מקושרת ב-ID במקום לעדכן ישירות את המסמך, כך שה-Flow לא צריך לכתוב למסמך הפתוח
6. **109 חוזים לא-מותאמים** (רשימה ב-`unmatched_contracts.csv`)

---

## Contracts — Add-in + Templates (2026-09-17 / 2026-09-22)

### שינויים שנעשו (compiled)
1. **תיקון Pagination** — נוסף `getAllListItems` שעוקב אחרי `@odata.nextLink`. תיקן את רשימת רשויות מקומיות שנחתכה ב-~200 פריטים (נעצר באות ב). כל שליפות הרשימות עכשיו עם pagination.
2. **הסתרת חברות מהדרופדאון** — נוסף שדה `hide` ל-`COMPANIES_FIELDS`. חברות עם `hide=true` מסוננות.
3. **פתיחה ב-Desktop** — שונה מ-`openWebEdit` (`?web=1`) ל-`openInDesktop` עם פרוטוקול `ms-word:ofe|u|`. (ראה TODO #3 — צריך להחזיר)

---

## Expense Report — v1.0.0.2 (2026-09-07)

### שינויים שנעשו (pushed to GitHub)
- הסתרת קטע קבצים מצורפים מה-UI (הקוד קיים, מוסתר)
- חתימת מנהל להדפסה בלבד (קו לחתימה פיזית)
- תצוגת הדפסה קומפקטית (פונט קטן, בלי גבולות, DatePicker כטקסט)
- תיקון פילטר "הדוחות שלי" (ensureUser באתר היעד)
- סכום מיושר לימין

### פתוח
- 19 שגיאות מיגרציה מ-InfoPath לחקור ולתקן
- גישת מנהל לחתימה דיגיטלית — מנהל לא יכול לחתום אם "Only their own items" חוסם גישה לדוח העובד. ממתין להחלטת לקוח.
- UI קבצים מצורפים (קבלות) — מוסתר, להפעיל כשהלקוח יבקש

---

## Handover Management — פופאפ פרטי דירה (2026-10-05)

### מה נעשה (טרם נבדק ב-serve)
- **מודאל פרטי דירה** — לחיצה על דירה פותחת מודאל מעוצב במקום DispForm של SP
- **4 תצוגות בטאבים:** כללי | מכירה ורוכש | מסירה וגמר | ספקים וקבלנים
- **כפתור הוספת עמודות** — dropdown עם כל עמודות הרשימה, מוסיף עמודה לתצוגה הנוכחית
- **כפתור הסרת עמודה** — X ב-hover על כל שורה
- **כפתור עריכה** — פותח EditForm של SP בחלון נפרד
- **קבצים חדשים:** `ApartmentDetailsModal.tsx`
- **קבצים ששונו:** `BuildingService.ts` (3 מתודות חדשות), `HandoverManagment.tsx`, `.module.scss`, `.module.scss.ts`
- ⚠️ העמודות בתצוגות הן placeholder — צריך לעדכן לפי מה שהלקוח יגדיר

### סטטוס: ממתין לבדיקה ב-gulp serve

---

## Handover Management — v1.0.0.2 (2026-09-24)

### שינויים שנעשו (committed, packaged)
- **תצוגת מגדלים** — שני מגדלים (דרומי/צפוני) + עמודה אמצעית
- **נתונים אמיתיים** — 668 דירות מיובאות מאקסל לרשימת `andreius3`
- **4 טאבים** — מגדלים, סיכום מלאי, סטטוס מסירות, פירוט לפי סוג
- **יחידות ציבוריות** — content type נפרד עם SpaceUnits ו-PublicUnitType
- **אייקוני סטטוס מסירה** (v1.0.0.2):
  📅 זומן לטרום | 🔑 טרום מסירה | 📋 טרום מסירה מהנדס | 🏠 מסירת חזקה | ✔️ מסירת חזקה מהנדס

### TODO — Handover Management

1. **🔴 בדיקת פופאפ פרטי דירה ב-serve** — לוודא שהמודאל נפתח ומציג נתונים
2. **הצגת שאר הרשימות** — כרגע רק andreius3. צריך לבדוק מבנה של רשימות אחרות (הפרדה לפי מגדלים). אולי מקרא: מגדל צפוני / מגדל דרומי, וטבלה נפרדת למבנים ציבוריים
3. **תיקון מספר דירות שמוצג למעלה** — המספר לא מדויק (צריך לבדוק מה נספר)
4. **הוספת מסחר בקומות נמוכות** — הגדרה ברשימת SP (לא בקוד)
5. **העברת סטטוסים לבחירה מרשימה** — סטטוסי מכירה/מסירה/גמר יהיו מוגדרים ברשימת lookup ב-SP (לא hardcoded)
6. **עדכון תצוגות המודאל לפי הלקוח** — כרגע placeholder, צריך לדעת אילו עמודות בכל תצוגה
7. ~~קומות תחתונות וחניות~~ ✅ תקין
8. ~~שינוי צבעים ב-Property Pane~~ ✅ תקין
9. (ישן) שדות רוכש (שם, טלפון, תאריכים, חניה, מחסן)
10. (ישן) רענון אוטומטי אחרי סגירת מודאל/עריכה

---

## Inventory — InventoryForm / InventoryMS

### TODO
1. **הוספת סוג תוכן "טאבלטים"** — בקשה ישנה של ודים. צריך לבדוק איך זה משתלב ברכיב ההשאלות ובשאר המערכת.
