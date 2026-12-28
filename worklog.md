# Africa Israel — Worklog

## Handover Management — שדרוגים (2026-12-21)

### v1.0.0.5 — זיהוי שדות דינמי
- `BuildingService.getAvailableFields()` — שולף שדות קיימים מה-SP list, בונה `$select` דינמית
- חישוב קומה אוטומטי (5 דירות לקומה) כש-`Floor` לא קיים ברשימה
- Tooltips וסטטוסים מוצגים רק אם השדה קיים ברשימה
- פונקציית `_escapeTitle()` לשמות רשימות עם גרשיים

### CDN — תיקון למשתמשים חיצוניים
- **בעיה:** משתמשים חיצוניים לא יכלו לטעון JS מ-App Catalog (`/sites/appcatalog/ClientSideAssets/`). SharePoint החזיר HTML במקום JS → `MIME type text/html is not executable`.
- **פתרון:** `includeClientSideAssets: false` + `cdnBasePath` מצביע לספריית `CDN` באתר mesirot שלמשתמשים חיצוניים יש גישה אליה.

### ⚠️ Deploy — ספריית CDN ידנית (עובד, v1.0.0.8)
`includeClientSideAssets: false` + `cdnBasePath` → ספריית CDN ב-mesirot.
כל build מייצר hash חדש. חייב לסנכרן CDN + sppkg ביחד.

**תהליך deploy (חובה בסדר הזה):**
1. `gulp clean && gulp bundle --ship`
2. `gulp package-solution --ship`
3. מחיקת כל הקבצים מספריית CDN
4. העלאת כל הקבצים מ-`dist/` ל-CDN (בלי `.map` ו-`LICENSE`)
5. העלאת sppkg ל-App Catalog
6. **לא לעשות bundle נוסף אחרי העלאת CDN — שובר את הסנכרון**

**סטטוס 2026-12-24:** עובד, v1.0.0.8 מותקנת, CDN מסונכרן.

### 🔜 שדרוג עתידי — Site Collection App Catalog
כשנקבל גישת admin, נעבור ל-site collection app catalog על mesirot:
- `includeClientSideAssets: true` — הכל ארוז ב-sppkg, בלי סנכרון ידני
- deploy = העלאת sppkg אחד בלבד
- דורש: `Add-SPOSiteCollectionAppCatalog -Site https://africaisrael.sharepoint.com/mesirot`

### פרויקט מרובה בניינים (Multi-Building)
- **רעיון:** ברשימת Buildings שדה `Buildings` מכיל שמות רשימות מופרדי `;` (למשל `"סביונים בניין 1;סביונים בניין 2;סביונים בניין 3;"`). כל רשימה = בניין נפרד.
- **BuildingService:** `getSubBuildings()`, `isMultiBuilding()`, `getMultiListApartments()` (טוען מכל הרשימות, מתייג `sourceList`), `getMultiListAvailableFields()` (intersection)
- **IApartment:** שדה חדש `sourceList` — שם הרשימה המקורית
- **תצוגה:** עד 3 בניינים — זה לצד זה. 4+ — קרוסלה עם peek effect (הצצה לבניין הבא), חצים, נקודות אינדיקטור, אנימציות.
- **מודאל:** מעביר `sourceList` כ-listName כדי לשלוף נתונים מהרשימה הנכונה
- **טאבי סיכום:** סיכום מלאי, סטטוס מסירות, פירוט לפי סוג — כולם תומכים בהצגה לפי בניינים

### תרגום שדות לעברית
- מפת `FIELD_HEBREW_LABELS` ב-`ApartmentDetailsModal.tsx` — Floor→קומה, Tower→מגדל, ApartmentType→טיפוס דירה, Rooms→חדרים, וכו'
- `_getFieldDisplayName()` בודק קודם את המפה, אח"כ את ה-SP Title

### תיקון ספירת קומות
- כל מגדל/בניין מציג טווח קומות **שלו** (לא גלובלי)
- ספירת קומות בכותרת מחושבת לפי טווח מוצג (max-min+1), לא לפי קומות עם דירות בלבד
- קומות תמיד מתחילות מ-1 — גם אם אין דירות בקומה 1

### גודל מודאל
- גובה מודאל עלה מ-82vh ל-90vh — מונע גלילה בטאב מסירה וגמר

### טאב "ניהול" (מנהל בניין בלבד)
- טוען `userRole` מ-AccessManagement בטעינת בניין
- מוצג רק למנהל בניין (`role === 'manager'`)
- קישורים: ניהול בניינים, ניהול הרשאות לבניינים, רשימות דירות (כולל כל רשימות המולטי-בניין), מפרטים ותכניות (`/plansDocs/`), ניהול הרשאות אתר SP

### מפרטים ותכניות — עמודת תוקף
- שדה `ValidationDate` נוסף ל-`ISpecFile` ולשאילתת `getSpecFiles()`
- טאב מפרטים מציג כותרות טבלה (קובץ, תוקף) עם תאריך בפורמט עברי

### v1.0.0.9 — קבצי מפקח, אישורים, ביקורת, DatePicker, שדות מסירה (2026-12-28)

**קבצי מפקח — תיקון metadata + פיצול:**
- תיקון: metadata לא נשתל בהעלאה (שינוי ל-`odata=verbose` + fallback לשליפת ID)
- שני כפתורי העלאה: "העלאת ביקורת" + "העלאת פרוטוקול מסירה" עם `docType`
- שדה `buildingDiv` נשתל אוטומטית (sourceList למולטי-בניין, tower ל-DUOTLV)
- `buildingName` prop חדש במודאל — מבטיח Lookup נכון לפרויקט

**אישור פיקוח:**
- כפתור "יש/אין אישור" שומר `msrSprvsrApproval` (DateTime) ל-SP
- ✔ ירוק זוהר על דירה עם אישור בתצוגת הבניין

**ביקורת 1:**
- עיגול ירוק זוהר על דירה עם `msrSprvsr1` (תאריך ביקורת) בתצוגת הבניין

**DatePicker עברי:**
- החלפת `<input type="date">` ב-FluentUI DatePicker עם locale עברי ופורמט DD/MM/YYYY

**שדות מסירה וגמר — סדר חדש:**
סטטוס מכירה, סטטוס גמר, ביקורת 1 מפקח, סטטוס מסירה, תאריך מכירה חוזי, גרייס, אישור מסירה מפקח, אישור יזם, הערות/צפי, תאריך מסירה בפועל

**תיקון הרשאות Owner:**
- `owner` מקבל את כל הרשאות `manager` במודאל (עריכה, ניהול עמודות, העלאה)

**אפיון מפרטים ותכניות v3:**
- `PLAN_SpecsAndPlans_v3.md` — תכניות דינמיות (רשימת programmes), דגמים עם סטים (רשימת models), versioning, חתימה ברמת דירה, alerts
- v2 נשמר להשוואה מול הלקוח

## Contracts — מיגרציה ל-List-Based Storage

### רקע
עד עכשיו: Add-in שומר ל-`FieldsUpdateHelper` (POST חדש כל פעם) → Power Automate Flow מעתיק לספריית המסמכים → Add-in טוען מהספרייה.
**בעיות:** Flow נכשל כשהקובץ פתוח, כפילויות ב-FieldsUpdateHelper, תלות ב-Flow.

### ארכיטקטורה חדשה
- **שמירה:** Add-in → upsert ל-FieldsUpdateHelper (חיפוש לפי Title==itemId, PATCH אם קיים / POST אם חדש)
- **טעינה:** Add-in קורא מ-FieldsUpdateHelper (לפי Title==itemId). Fallback לספרייה למסמכים ישנים.
- **ספרייה:** עמודת Lookup בשם `Data` מצביעה ל-FieldsUpdateHelper (display only)
- **Flow:** יימחק

### מה נעשה

#### Add-in (`taskpane.ts`) — הועלה לשרת (2026-11-02):
1. **`saveToHelper` → upsert** — PATCH אם קיים / POST אם חדש, עם `Prefer: HonorNonIndexedQueriesWarningMayFailRandomly` header
2. **`loadFromHelperIntoUI`** — קורא מ-FieldsUpdateHelper. Fallback ל-`loadFromLibraryIntoUI_legacy` בכל מקרה כשל (catch + itemId ריק + פריט לא נמצא)
3. **Cache ל-siteId** + **parallel itemId/siteId** — שיפור ביצועים
4. **Log** — `[applyLoadedFieldsToUI] all fields:` לדיבוג
5. **pickField fallbacks** — `siteName`/`SiteName` + `0` suffix לשאר השדות

#### Add-in (`taskpane.ts`) — build מוכן להעלאה (2026-11-23):
15. **תיקון: `partyAName` לא נשמר** — שדה "שם צד א'" היה נטען מרשימת העזר אבל לא נשמר חזרה. נוספה שורה `partyAName` ב-`saveToHelper`.
16. **איחוד כפתורים** — "עדכון מסמך" + "שמור שינויים במערכת" אוחדו לכפתור אחד: **"שמירת שינויים ועדכון בקובץ"**. לחיצה מבצעת: upsert לרשימת העזר → עדכון Content Controls במסמך → שמירת המסמך.
17. **הודעת הצלחה inline** — במקום להחליף את כל ה-UI במסך הצלחה, מוצגת הודעה ירוקה: "הנתונים נשמרו והקובץ עודכן. שדות הספרייה יתעדכנו לאחר סגירת המסמך." — ה-Add-in נשאר פתוח להמשך עריכה.

#### Add-in (`taskpane.ts`) VERS 24 — הועלה לשרת (2026-12-01):
18. **תיקון: `tzadAPercent` undefined** — ברפקטור של `runUpdateDoc` נמחקה הגדרת `const tzadAPercent` אבל השימוש נשאר. גרם ל-ReferenceError שהפיל את כל `runSaveSystem`. תוקן ל-`uiState.partyA.namePercent || ""`.
19. **תיקון: שגיאת "index out of range" ב-updateDocumentFields** — `paragraphs.getFirst()` על Content Control ריק זרק שגיאה. הוסר שלב שחזור paragraph alignment. שחזור font עטוף ב-try/catch כדי שלא יפיל שמירה.
20. **תיקון: upsert לא עבד (יצר כפילויות)** — חסר היה `Prefer: HonorNonIndexedQueriesWarningMayFailRandomly` header בשאילתת filter. בלעדיו SP מחזיר 500 על עמודה לא-indexed, ה-catch נפל ל-POST שיצר פריט חדש. נוסף גם fallback: אם filter נכשל → full scan של כל הפריטים + חיפוש ידני לפי Title.
21. **חיווי שמירה בולט** — הודעת הצלחה מוצגת ברקע ירוק עם fade-in, נעלמת אחרי 5 שניות.

#### ContractTemplates — ניקוי כפילויות Helper (2026-12-01):
22. **`deduplicateAndRelink()`** — פונקציה חדשה ב-`HelperMigrationService.ts`. מזהה פריטים כפולים לפי Title, שומר רק את העדכני ביותר (לפי Modified), מוחק את השאר, ואז מקשר מחדש את עמודת Data Lookup בספרייה. הורצה בהצלחה.

#### ContractTemplates v1.0.0.9 — sppkg מוכן (2026-11-21):
10. **תיקון 403 ביצירת מסמך מתבנית** — נתיב targetFolder היה `/ContractsNEW/ContractsDocs` (display name) במקום `/ContractsNEW/Shared Documents` (server-relative URL). תוקן ב-`ContractsTemplates.tsx`.
11. **ניקוי קוד** — הסרת `debugger` statements מ-`TemplateService.ts`, הסרת console.log זמניים.
12. **Property Pane — מצב תצוגה** — dropdown חדש בהגדרות הרכיב: "יצירת תבנית" (ברירת מחדל) או "כפתור רענון בלבד". במצב רענון מוצג רק כפתור שמרענן את הדף.
13. **קישור Lookup מחזורי** — `linkUnlinkedSilently` רץ פעמיים ברצף בטעינת הדף, ואז כל 60 שניות. כולל זיהוי אוטומטי של שם עמודת ה-Lookup + לוגים צבעוניים בקונסול.
14. **תיקון eslint** — `gulpfile.js` מדכא שגיאות lint (Node 14 לא תומך ב-`||=` של eslint חדש).

#### ContractTemplates v1.0.0.7 — (2026-11-02):
6. **מיגרציה: ספרייה → Helper** — `HelperMigrationService.migrate()` — הורץ בהצלחה
7. **קישור Lookup: עמודת Data** — `HelperMigrationService.linkLookup()` — הורץ בהצלחה, קישר מסמכים לפריטי Helper
8. **קישור אוטומטי ברקע** — `linkUnlinkedSilently()` רץ בכל כניסה לדף התבניות, מקשר מסמכים עם `DataId eq null` (מדלג בשקט על קבצים נעולים)
9. **כפתורי מיגרציה מוסתרים** — `{false && ...}`

### מה נשאר לעשות

#### שלב א — בדיקה (בוצע 2026-11-02, upsert תוקן 2026-12-01):
- [x] מיגרציית נתונים מספרייה ל-Helper — הורצה
- [x] קישור עמודת Data Lookup — הורץ
- [x] Add-in טוען נתונים מהספרייה (legacy fallback) — עובד
- [x] לבדוק שמירת upsert ל-Helper (PATCH לפריט קיים) — עובד (תוקן ב-VERS 24)
- [x] לבדוק טעינה מ-Helper (אחרי שמירה ראשונה) — עובד
- [x] ניקוי כפילויות ב-Helper — `deduplicateAndRelink()` הורץ (2026-12-01)

#### שלב ב — SharePoint (ידני):
- [x] נוצרה עמודת Lookup בשם `Data` בספרייה → FieldsUpdateHelper
- [ ] למחוק את ה-Power Automate Flow (אחרי וידוא ש-upsert עובד)
- [ ] למחוק עמודות ישנות בספרייה (אחרי וידוא שהכל עובד)

#### שלב ג — ניקוי (עתידי):
- [ ] להסיר את `loadFromLibraryIntoUI_legacy` מה-Add-in (אחרי שכל המסמכים מוגרים)
- [ ] להסיר את ה-log של fields מ-`applyLoadedFieldsToUI`

#### שלב ד — תבניות חסרות (בוצע 2026-12-07):
- [x] להריץ `MigrateTemplates.bas` על 3 תבניות חדשות: יועץ דלק, יועץ היטלים, מבקר תכנון קונסטרוקציה
- [x] להעלות 4 תבניות מומרות ל-SP (כולל חשב כמויות שכבר מומר)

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

## Handover Management — מסמך אפיון (2026-12-08)

### מה נעשה
- נכתב מסמך אפיון מלא למערכת: `HandoverMangment/Docs/HandoverManagement_Spec.docx`
- המסמך כולל: ארכיטקטורת נתונים, תצוגות, מודאל, הרשאות, תכנית מפרטים v2, משימות פתוחות
- הפרדה ברורה בין מומש (ירוק) / מתוכנן (כחול) / ממתין (אדום)
- נכתבה תכנית פעולה למפרטים ותכניות v2: `HandoverMangment/Docs/PLAN_SpecsAndPlans_v2.md`
  - 4 סוגי מפרטים (1:50, 1:100, 1:200, רביעי TBD) עם שיוכים שונים
  - מנגנון חתימה (SpecSignDate) + alerts על מסמכים שהתעדכנו
  - טאב "מסמכים שהתעדכנו" בתצוגה הראשית

### המשך — מה צריך בסשן הבא
- **להרחיב את האפיון ברמה הטכנית:**
  - איך כל פיצ'ר ממומש מול מנגנוני SharePoint (REST API, Content Types, Lookup columns, event receivers)
  - פירוט API calls — אילו endpoints, payloads, $filter/$select
  - שיקולי ביצועים (batch queries, caching, pagination)
  - מבנה קוד — אילו services ומתודות מטפלים במה
  - תרשים רכיבים / data flow אם רלוונטי

---

## Handover Management — v1.0.0.4 פיתוח (2026-11-22)

### מה נעשה

#### חלוקת בניין — Divide mode
- שדה `Divide` ברשימת Buildings (Choice: Buildings / Directions / none)
- **Buildings** — תצוגה כמו היום: 2 מגדלים לפי Tower
- **Directions** — בניין אחד, דירות ממוינות לפי Direction (ימין, שמאל, פנימי ימני, פנימי שמאלי) עם כותרות כיוונים
- **none** — בניין אחד שטוח
- שדה `Direction` נשלף מהרשימה רק כש-Divide=Directions (מונע שגיאת 400)
- טאבי סיכום (מלאי, מסירות, פירוט) — ב-Directions/none בלי פיצול לבניינים
- שם טאב דינמי: "מגדלים" / "כיוונים" / "בניין"

#### סטטוסים דינמיים לפי בניין — StatusManagement
- שדה `StatusManagement` ברשימת Buildings (טקסט מרובה, פורמט: `מכירה:ערך1,ערך2|גמר:ערך1,ערך2|מסירה:ערך1,ערך2`)
- פירסור + cache ב-BuildingService
- אם השדה ריק — כל הקטגוריות פעילות עם defaults
- אם מוגדרת לפחות קטגוריה אחת — רק מה שמוגדר קיים
- **Legend** — מוצג רק אם הקטגוריה קיימת, עם ערכים מה-config
- **צבע דירה** — רקע מכירה, מסגרת גמר, אייקון מסירה — רק אם הקטגוריה קיימת
- **טאב מסירות** — מוסתר אם אין קטגוריית מסירה
- **טבלאות סיכום** — עמודות דינמיות לפי ערכי הסטטוס
- **עריכה inline** — שדות סטטוס (msrAppStatus, HandoverStatus, FinishStatus) מוצגים כ-dropdown עם ערכי StatusManagement

#### שדות תאריך — בחירת תאריך
- שדות DateTime מזוהים אוטומטית → `<input type="date">` בעריכה
- תאריכים מוצגים בפורמט dd/mm/yyyy
- המרת ISO ↔ date input אוטומטית בשמירה

#### שגיאת שמירה — הודעה ספציפית
- שגיאה מוצגת מתחת לשדה הנערך (לא error גלובלי)
- הודעה: `שגיאה בהזנת נתונים בעמודה "X": פירוט`
- נעלמת בעריכה מחדש או ביטול

#### שדרוג עיצוב מודאל
- Overlay עם backdrop-filter blur + אנימציית fade-in
- Container עם slide-up animation, רקע אפור-בהיר
- Header עם gradient משופר, אייקון בתוך קופסה מעוגלת
- טבלת שדות ככרטיס לבן עם צל, עמודת labels עם רקע מובחן
- Inline edit — inputs מעוגלים יותר, focus ring עדין
- כפתורים, approval toggle, upload — border-radius גדול, צללים עדינים

#### תיקונים
- ספירת דירות בכותרת — רק דירות רגילות (ללא שטחים ציבוריים)
- דיכוי שגיאות ESLint ב-gulpfile.js (Node 14 לא תומך ב-`||=`)

### עמודות SP חדשות שנדרשות ברשימת Buildings
| עמודה | סוג | ערכים |
|---|---|---|
| `Divide` | Choice | Buildings, Directions, none |
| `StatusManagement` | Multiple lines of text (Plain) | פורמט: `מכירה:...\|גמר:...\|מסירה:...` |

### עמודה שנדרשת ברשימות דירות (רק כש-Divide=Directions)
| עמודה | סוג |
|---|---|
| `Direction` | Choice/Text (ימין, שמאל, פנימי ימני, פנימי שמאלי) |

### ממתין
- [ ] מנגנון "יש אישור / אין אישור" — ממתין לשדות + תנאים מליאור
- [ ] שדות חסרים בטאב מכירה (תאריך רכישה, תאריך חוזה, טלפון, כתובת, שטחים) — לא קיימים ברשימת SP
- [ ] בדיקה על בניינים נוספים

---

## Handover Management — פגישה עם ליאור + פיתוח (2026-11-09)

### מה נעשה

#### בחירת בניין — מרשימת Buildings
- ComboBox נטען מרשימת `Buildings` (במקום כל הרשימות באתר)
- `Title` ברשימת Buildings = שם רשימת הדירות ב-SP (למשל `DUO`)
- Cache ל-Building ID לשימוש בכל הרשימות המקושרות

#### מודאל פרטי דירה — 4 טאבים מעודכנים
- **כללי:** msrAppNum, Floor, Tower, ApartmentType, Rooms, msrAppStatus, msrCntrctDlvryDate
- **מכירה ורוכש:** msrNames, msrOwner, msrID_Passport, msPrkngRoof, msrPrkngOpen, msrMahsan, msrPwrAttrny, msrNotarialPOA
- **מסירה וגמר:** HandoverStatus, FinishStatus, msrDlvryDate, msrUpdatedDlvry, msrSprvsrApproval, msrSprvsr1, msrYsmAprvl, msrRemarks1
- **מפרטים ותכניות** (במקום "ספקים וקבלנים") — מציג קבצים מספריית "מפרטים ותכניות" לפי Building+Model
- שדות שלא קיימים ברשימה מסוננים אוטומטית (לא מוצגים)
- גובה מודאל קבוע (80vh) עם גלילה — לא משתנה בין טאבים

#### עריכת שדות inline
- אייקון עט ליד כל שדה (מופיע ב-hover)
- לחיצה → input + שמור/ביטול (או Enter/Escape)
- שמירה ישירות לרשימה דרך SP REST API (MERGE)

#### שמירת תצוגת עמודות — רשימת ViewConfig
- הוספה/הסרת עמודה נשמרת ברשימת `ViewConfig` (Building Lookup + ViewKey + Fields JSON)
- בפתיחת מודאל נטענת קונפיגורציה שמורה, defaults אם אין
- זמין רק למנהל בניין

#### הרשאות — רשימת AccessManagement
- רשימת `AccessManagement` עם Building (Lookup → Buildings), Role (Choice), User (Person)
- **מנהל בניין:** עריכה inline + כפתור EditForm + הוספה/הסרת עמודות
- **מפקח:** עריכה inline רק בטאב מסירה וגמר + העלאת מסמכים
- **צופה:** read only

#### קבצי מפקח
- כפתור "העלאת מסמך" בטאב מסירה וגמר (למנהל ומפקח)
- מעלה לספריית "קבצי מפקח" עם תיוג BuildingId + Appartment (מספר דירה כטקסט)
- רשימת הקבצים המצורפים מוצגת מתחת לכפתור ומתרעננת אחרי העלאה

#### כפתור אישור — toggle
- כפתור "יש אישור / אין אישור" בטאב מסירה וגמר
- כרגע toggle ויזואלי בלבד — ממתין לליאור שישלח שדות + תנאים למנגנון אוטומטי

### רשימות SP חדשות שנוצרו
| רשימה | עמודות | תיאור |
|---|---|---|
| `Buildings` | Title | רשימת בניינים — Title = שם רשימת הדירות ב-SP |
| `ViewConfig` | Building (Lookup→Buildings), ViewKey, Fields | שמירת קונפיגורציית עמודות לכל טאב |
| `AccessManagement` | Building (Lookup→Buildings), Role (Choice), User (Person) | הרשאות לפי בניין |
| `קבצי מפקח` | Building (Lookup→Buildings), Appartment (Text) | ספריית מסמכי מפקח לכל דירה |
| `מפרטים ותכניות` | Building (Lookup→Buildings), Model (Text) | ספריית מפרטים לפי בניין+דגם |

### 🔴 באגים פתוחים
1. **שדות לא קיימים מוצגים** — למרות סינון, עדיין מופיעים שדות כמו BuyerEmail. כנראה ViewConfig שמור עם ערכים ישנים + הסינון לא עובד כמצופה. לבדוק.
2. **כפתור עריכה SP** — תוקן ל-`_layouts/15/listform.aspx` אבל צריך לבדוק שעובד

### TODO — Handover Management (מפגישה עם ליאור 2026-11-09)

#### 🔴 דחוף — תיקוני באגים
- [ ] תיקון הצגת שדות לא קיימים (BuyerEmail וכו') — הסינון לא עובד
- [ ] בדיקת הרשאות מפקח — לוודא שרואה רק מסירה וגמר לעריכה
- [ ] בדיקת כפתור עריכה SP (EditForm)

#### סטטוסים — שיפור תצוגה ועריכה
- [ ] סטטוסים מתוך ערכי הרשימה (לא hardcoded) — אם אין ערכים ברשימה, לא יופיעו
- [ ] סטטוס גמר כ-dropdown (בחירה) — כל הסטטוסים צריכים להיות בחירה
- [ ] אופציה לבחור אם להציג קטגוריית סטטוס או לא
- [ ] צבעי סטטוסים — מתוך הרשימה אם אפשר, אחרת הזנה ידנית בהגדרות

#### מספר דירות
- [ ] ספירת דירות בלבד (ללא שטחים ציבוריים) בכותרת

#### תצוגת פריט (כללי)
- [ ] עיצוב יפה יותר לתצוגת פריט בטאב כללי

#### מנגנון אישור (ממתין לליאור)
- [ ] ליאור ישלח שדות + תנאים למנגנון יש/אין אישור אוטומטי
- [ ] לחבר את כפתור ה-toggle לשדה אמיתי ברשימה

#### מחלקות מקבילות (ממתין לליאור)
- [ ] הרשאות מסוימות למחלקות מקבילות — צריך הגדרה מליאור

#### התאמות לכל פרויקט
- [ ] דגלים: חלוקה לבניינים / כיוונים — נפרדים. עמודות ברשימה או בדיקה אוטומטית
- [ ] סטטוס גמר — אופציה להוריד לפרויקטים שלא צריכים
- [ ] שינוי עמודות בתצוגה — כבר בוצע (ViewConfig)
- [ ] ניסיון על בניין נוסף (אם עובד על כולם — אפשר לחזור לקרוא מתוכן האתר)

#### לוג משתמשים
- [ ] מי שינה מה ומתי — לחשוב על מימוש

#### תצוגת טלוויזיה
- [ ] מצב תצוגה נקי — בלי header/ניווט, רק בניין + לשוניות + סטטוסים למטה
- [ ] מקסימום שטח לבניין

#### הדפסה
- [ ] הדפסת התצוגה כפי שהיא — רצוי כ-PDF

#### שטחים ציבוריים — פוליגונים (עתידי)
- [ ] ליאור בנה מערכת פוליגונים (ג'מיני) — צריך לראות איך להתממשק
- [ ] אופציה: העלאת JSON של פוליגונים + הצגה
- [ ] השראה מ-BIM360 — תצוגת בניין תלת מימדית + פתיחת קומה (צריך הרשאות)

---

## Handover Management — v1.0.0.3 (2026-11-02)

### שינויים שנעשו (committed)
- **מיגרציה לרשימת DUO** — סקריפטי ייבוא, שירות עדכון דירות
- **מודאל פרטי דירה** — 4 טאבים, הוספת/הסרת עמודות, כפתור עריכה

---

## Handover Management — v1.0.0.2 (2026-09-24)

### שינויים שנעשו (committed, packaged)
- **תצוגת מגדלים** — שני מגדלים (דרומי/צפוני) + עמודה אמצעית
- **נתונים אמיתיים** — 668 דירות מיובאות מאקסל לרשימת `andreius3`
- **4 טאבים** — מגדלים, סיכום מלאי, סטטוס מסירות, פירוט לפי סוג
- **יחידות ציבוריות** — content type נפרד עם SpaceUnits ו-PublicUnitType
- **אייקוני סטטוס מסירה** (v1.0.0.2):
  📅 זומן לטרום | 🔑 טרום מסירה | 📋 טרום מסירה מהנדס | 🏠 מסירת חזקה | ✔️ מסירת חזקה מהנדס

---

## Inventory — InventoryForm / InventoryMS

### TODO
1. **הוספת סוג תוכן "טאבלטים"** — בקשה ישנה של ודים. צריך לבדוק איך זה משתלב ברכיב ההשאלות ובשאר המערכת.
