# אפיון טכני — ניהול הרשאות + מפרטים ותכניות

## חלק א': ניהול הרשאות

### מצב קיים — מה ממומש

#### רשימת AccessManagement (SharePoint)
רשימה ידנית באתר mesirot שבה מנהלים תפקידים לכל בניין.

| עמודה | סוג | ערכים | הערה |
|---|---|---|---|
| `BuildingId` | Lookup → Buildings | מזהה בניין | שם פנימי BuildingId |
| `Role` | Text | `מנהל בניין` / `מנהל` / `מפקח` | ערכים hardcoded בקוד |
| `User` | Person | כתובת מייל | SP מרחיב עם `$expand=User` |

#### לוגיקת זיהוי תפקיד (`BuildingService.getUserRole()`)

סדר בדיקה:
1. **Owner** — האם המשתמש חבר בקבוצת הבעלים של האתר (`SiteGroups/GetById(10)`)
   - קריאת REST: `/_api/web/currentuser/Groups?$filter=Id eq 10`
   - אם כן → `owner`
2. **Manager / Inspector** — חיפוש ברשימת AccessManagement
   - קריאת REST: `/_api/web/lists/getbytitle('AccessManagement')/items?$select=Id,Role,User/EMail&$expand=User&$filter=BuildingId eq {buildingId}`
   - השוואת מייל המשתמש הנוכחי מול `User.EMail`
   - `מנהל בניין` או `מנהל` → `manager`
   - `מפקח` → `inspector`
3. **Viewer** — ברירת מחדל אם לא נמצאה התאמה

#### מה כל תפקיד יכול לעשות — מצב נוכחי

| פעולה | Owner | Manager | Inspector | Viewer |
|---|---|---|---|---|
| צפייה בדירות ובטאבים | ✅ | ✅ | ✅ | ✅ |
| עריכת שדות (כל הטאבים) | ✅ | ✅ | ❌ | ❌ |
| עריכת שדות (מסירה וגמר בלבד) | ✅ | ✅ | ✅ | ❌ |
| הוספת/הסרת עמודות מתצוגה | ✅ | ✅ | ❌ | ❌ |
| פתיחת טופס עריכה מלא | ✅ | ✅ | ❌ | ❌ |
| העלאת קבצי מפקח | ✅ | ✅ | ✅ | ❌ |
| טאב "ניהול" — כל הקישורים | ✅ | ❌ | ❌ | ❌ |
| טאב "ניהול" — רשימות דירות בלבד | ❌ | ✅ | ❌ | ❌ |

#### איפה נאכף בקוד

**`ApartmentDetailsModal.tsx`:**
```typescript
canEditFields = userRole === 'manager' || (userRole === 'inspector' && activeView === 'handover')
canManageColumns = userRole === 'manager'
canOpenEditForm = userRole === 'manager'
```

**`HandoverManagment.tsx`:**
- טעינת role בכל החלפת בניין (`_loadApartments`)
- טאב ניהול מוצג רק ל-`owner` או `manager`
- קישורים בטאב ניהול מסוננים לפי `owner` vs `manager`

#### מה מנוהל ב-SharePoint מקורי vs מה שלנו

| רכיב | SharePoint מקורי | קוד מותאם |
|---|---|---|
| קבוצת בעלים (GroupId=10) | ✅ קבוצה מובנית של SP | בדיקת חברות בלבד |
| רשימת AccessManagement | ✅ רשימה רגילה (נוצרה ידנית) | שאילתת REST + לוגיקת השוואה |
| אכיפת הרשאות ב-UI | — | ✅ React conditional rendering |
| הרשאות ברמת רשימה (SP native) | ✅ פועלות במקביל | לא מנוהלות על ידינו |

> **הערה חשובה:** הרשאות ה-UI שלנו הן שכבה **נוספת** מעל הרשאות SP. אם למשתמש אין הרשאת Write ברמת הרשימה ב-SP, העריכה תיכשל גם אם ה-UI מאפשר. ההרשאות שלנו מצמצמות — לא מרחיבות.

---

### מצב עתידי — מה עוד לא ממומש

#### תפקידים נוספים
ממתין ללאור — רשימת תפקידים מלאה וההרשאות לכל תפקיד.

#### מנגנון אישורים (Approval)
ממתין ללאור — אילו שדות, באילו תנאים, מסומנים כ"יש אישור / אין אישור" באופן אוטומטי.

---

## חלק ב': מפרטים ותכניות

### מצב קיים — מה ממומש

#### ספריית "מפרטים ותכניות" (SharePoint Document Library)
- **URL:** `/mesirot/plansDocs/`
- **שם תצוגה:** מפרטים ותכניות

| עמודה | סוג | הערה |
|---|---|---|
| `Building` | Lookup → Buildings | בניין |
| `Model` | Text | דגם דירה (למשל B3, PH5) |
| `ValidationDate` | DateTime | תוקף המפרט — **חדש, נוסף 2026-12-21** |
| `Modified` | DateTime | תאריך עדכון אחרון — **SP אוטומטי** |
| `FileLeafRef` | Text | שם הקובץ — **SP אוטומטי** |
| `FileRef` | Text | נתיב מלא — **SP אוטומטי** |

#### שליפת מפרטים (`BuildingService.getSpecFiles()`)
```
REST: /_api/web/lists/getbytitle('מפרטים ותכניות')/items
  ?$select=Id,Title,FileLeafRef,FileRef,BuildingId,Model,ValidationDate
  &$filter=BuildingId eq {buildingId} and Model eq '{model}'
  &$top=500
```
- **סינון נוכחי:** בניין + דגם
- **מוחזר:** מזהה, שם קובץ, URL, בניין, דגם, תאריך תוקף

#### הצגה בטאב מפרטים ותכניות (במודאל דירה)
- טבלה עם כותרות: קובץ | תוקף
- שם קובץ כקישור שנפתח בלשונית חדשה
- תאריך תוקף בפורמט עברי (dd/mm/yyyy), או "—" אם ריק
- מצב ריק: אייקון + "לא נמצאו מפרטים ותכניות לדגם זה"

#### ספריית "קבצי מפקח" (Document Library נפרדת)
- **שם:** קבצי מפקח
- **שיוך:** לפי בניין + מספר דירה (לא דגם)
- **העלאה:** דרך טאב "מסירה וגמר" במודאל, מנהל+מפקח בלבד
- **תהליך:** POST קובץ → MERGE metadata (BuildingId + Appartment + docType + buildingDiv)

---

### מצב עתידי — אפיון v3

> **אפיון מלא:** ראה `PLAN_SpecsAndPlans_v3.md`
> **גרסה קודמת (להשוואה מול הלקוח):** ראה `PLAN_SpecsAndPlans_v2.md`

#### שדה חדש ברשימות דירות: `SpecSignDate`

| שדה | סוג | תיאור |
|---|---|---|
| `SpecSignDate` | DateTime | תאריך חתימה/הפקה אחרון של סט המפרטים לדירה |

**פעולה נדרשת:** להוסיף ידנית את העמודה לכל רשימת דירות (DUOTLV, סביונים בניין 1, וכו').

#### שדה חדש בספריית מפרטים: `SpecType`

| שדה | סוג | ערכים |
|---|---|---|
| `SpecType` | Choice | `1:50`, `1:100`, `1:200`, `מפרט רביעי` |

**פעולה נדרשת:** להוסיף ידנית את העמודה לספריית "מפרטים ותכניות".

#### 4 סוגי מפרטים — לוגיקת שיוך

| סוג | שיוך | משמעות | סינון REST |
|---|---|---|---|
| **1:50** | Building + Model | כל הדירות מאותו דגם באותו בניין רואות את אותו מסמך | `BuildingId eq X and Model eq 'Y' and SpecType eq '1:50'` |
| **1:100** | Building בלבד | כל הדירות בבניין רואות את אותו מסמך | `BuildingId eq X and SpecType eq '1:100'` |
| **1:200** | Building בלבד | כל הדירות בבניין רואות את אותו מסמך | `BuildingId eq X and SpecType eq '1:200'` |
| **מפרט רביעי** | TBD | ממתין לבירור | TBD |

#### שינוי בשאילתת `getSpecFiles()`

**היום:**
```
filter = BuildingId eq {id} and Model eq '{model}'
```

**עתידי — צריך לשנות ל:**
```typescript
getSpecFiles(buildingName: string, model: string): Promise<ISpecFile[]> {
  // 4 שאילתות נפרדות — אחת לכל סוג מפרט:

  // 1:50 — לפי בניין + דגם
  filter1_50 = "BuildingId eq {id} and Model eq '{model}' and SpecType eq '1:50'"

  // 1:100 — לפי בניין בלבד
  filter1_100 = "BuildingId eq {id} and SpecType eq '1:100'"

  // 1:200 — לפי בניין בלבד
  filter1_200 = "BuildingId eq {id} and SpecType eq '1:200'"

  // מפרט רביעי — TBD
  filter4 = "BuildingId eq {id} and SpecType eq 'מפרט רביעי'"
}
```

**או** שאילתה אחת ללא סינון SpecType, וקיבוץ בצד הלקוח.

#### עיצוב חדש לטאב מפרטים ותכניות

```
┌─────────────────────────────────────────────────┐
│  מפרטים ותכניות                                  │
│                                                   │
│  ┌─ 1:50 (דגם: PH5) ────────────────────────┐   │
│  │  📄 plan_PH5_50.pdf    (12/11/2026)  🔴   │   │
│  │  תוקף: 15/10/2026                         │   │
│  │  [📤 העלאת מסמך 1:50]  ← מנהל בלבד       │   │
│  └────────────────────────────────────────────┘   │
│                                                   │
│  ┌─ 1:100 (בניין) ──────────────────────────┐   │
│  │  📄 plan_100.pdf      (20/11/2026)        │   │
│  │  תוקף: 20/11/2026                         │   │
│  │  [📤 העלאת מסמך 1:100]                    │   │
│  └────────────────────────────────────────────┘   │
│                                                   │
│  ┌─ 1:200 (בניין) ──────────────────────────┐   │
│  │  (אין מסמך)                                │   │
│  │  [📤 העלאת מסמך 1:200]                    │   │
│  └────────────────────────────────────────────┘   │
│                                                   │
│  ┌─ מפרט רביעי (TBD) ──────────────────────┐   │
│  │  (אין מסמך)                                │   │
│  │  [📤 העלאת מסמך]                           │   │
│  └────────────────────────────────────────────┘   │
│                                                   │
│  ───────────────────────────────────────────────  │
│  תאריך חתימה: 01/11/2026                        │
│  [📋 הפקת דו"ח חתימה]                           │
└─────────────────────────────────────────────────┘
```

**כל סקציה מכילה:**
- כותרת: סוג מפרט + מה השיוך (דגם/בניין)
- קבצים: שם קובץ כקישור + תאריך Modified + תאריך תוקף
- 🔴 אינדיקטור אדום: אם `Modified > SpecSignDate` (מסמך התעדכן אחרי חתימה)
- כפתור העלאה: מנהל בלבד. בהעלאה — ה-metadata (Building, Model, SpecType) מתמלאים אוטומטית

#### כפתור "הפקת דו"ח חתימה"
- לחיצה → שומר את התאריך הנוכחי בשדה `SpecSignDate` של הדירה
- קריאת REST:
  ```
  MERGE /_api/web/lists/getbytitle('{listName}')/items({itemId})
  body: { SpecSignDate: new Date().toISOString() }
  ```
- **הרשאות:** לבירור — האם כל המשתמשים או רק מנהלים

#### לוגיקת Alert (🔴)

```
אם SpecSignDate קיים לדירה:
  לכל מפרט ששייך לדירה:
    אם Modified > SpecSignDate:
      הצג 🔴 ליד הקובץ
      (= המפרט התעדכן אחרי שהדו"ח הופק)
אם SpecSignDate לא קיים:
  אין alert (עוד לא הופק דו"ח)
```

#### טאב ראשי חדש: "מסמכים מעודכנים" (ב-HandoverManagment.tsx)

טאב חדש ברמת הבניין (לא במודאל) שמציג טבלה של כל הדירות שיש להן alert:

| מס' דירה | דגם | סוג מפרט | תאריך עדכון מסמך | תאריך חתימה | פעולה |
|---|---|---|---|---|---|
| 337 | PH5 | 1:50 | 15/12/2026 | 01/11/2026 | 🔗 פתח |

**לוגיקה:**
1. שלוף את כל הדירות שיש להן `SpecSignDate`
2. לכל דירה — שלוף מפרטים רלוונטיים (לפי דגם + בניין)
3. סנן: הצג רק שורות שבהן `Modified > SpecSignDate`

**קריאות REST:**
```
1. /_api/web/lists/getbytitle('{listName}')/items
     ?$select=Id,msrAppNum,ApartmentType,SpecSignDate
     &$filter=SpecSignDate ne null
     &$top=5000

2. /_api/web/lists/getbytitle('מפרטים ותכניות')/items
     ?$select=Id,FileLeafRef,FileRef,BuildingId,Model,SpecType,Modified
     &$filter=BuildingId eq {buildingId}
     &$top=500

3. Join בצד הלקוח: השווה Modified vs SpecSignDate
```

#### העלאת מפרט — תהליך טכני

```typescript
uploadSpecFile(buildingTitle: string, model: string, specType: string, file: File): Promise<void> {
  // 1. העלאת הקובץ
  POST /_api/web/lists/getbytitle('מפרטים ותכניות')/RootFolder/Files/add(
    url='{fileName}', overwrite=true
  )
  // body: ArrayBuffer של הקובץ

  // 2. עדכון metadata
  MERGE /_api/web/lists/getbytitle('מפרטים ותכניות')/items({itemId})
  body: {
    BuildingId: {buildingId},      // Lookup ID
    Model: '{model}',              // רק ל-1:50
    SpecType: '{specType}'         // '1:50' / '1:100' / '1:200' / 'מפרט רביעי'
  }
}
```

---

## סיכום — מה צריך לעשות

### שלב 1 — פעולות ידניות ב-SharePoint
- [ ] הוסף עמודת `SpecType` (Choice) לספריית "מפרטים ותכניות"
- [ ] הוסף עמודת `SpecSignDate` (DateTime) לכל רשימת דירות
- [ ] הגדר ערכי Choice: `1:50`, `1:100`, `1:200`, `מפרט רביעי`

### שלב 2 — שינויי קוד ב-BuildingService
- [ ] עדכן `getSpecFiles()` — שלוף גם `SpecType`, `Modified`
- [ ] הוסף `uploadSpecFile()` — העלאה + metadata אוטומטי
- [ ] הוסף `saveSpecSignDate()` — שמירת תאריך חתימה לדירה

### שלב 3 — שינויי UI ב-ApartmentDetailsModal
- [ ] עצב מחדש טאב מפרטים — 4 סקציות מתקפלות לפי SpecType
- [ ] הוסף כפתור העלאה (מנהל בלבד) עם auto-tagging
- [ ] הוסף אינדיקטור 🔴 כש-Modified > SpecSignDate
- [ ] הוסף כפתור "הפקת דו"ח חתימה" + הצגת SpecSignDate

### שלב 4 — טאב ראשי חדש
- [ ] טאב "מסמכים מעודכנים" ב-HandoverManagment.tsx
- [ ] לוגיקת join בין דירות למפרטים
- [ ] טבלה עם סינון alert בלבד

### פתוח — ממתין לבירור
- [ ] סוג שיוך של "מפרט רביעי"
- [ ] הרשאת הפקת דו"ח — כולם או מנהלים בלבד?
- [ ] תפקידים נוספים ב-AccessManagement (מלאור)
- [ ] מנגנון אישורים — שדות ותנאים (מלאור)
