# 📦 מערכת מעקב הזמנות אונליין

אפליקציה מקומית למעקב אחר הזמנות באינטרנט: דף HTML עם backend קטן ב-Node.js. הנתונים עדיין נשמרים ב-`localStorage`, והשרת מוסיף API לסנכרון מיילים ולבדיקת סטטוס מעקב.

## תוכן הפרוייקט

```
.
├── order-tracker.html      # היישום כולו - HTML, CSS, JS בקובץ אחד
├── server.js               # שרת מקומי: static files + API לסנכרון ומעקב
├── orders-extracted.json   # גיבוי של ההזמנות שחולצו אוטומטית מהמיילים
├── .env.example            # דוגמת משתני סביבה לחיבור Gmail / Tracking
├── package.json            # סקריפט להרצת האפליקציה
├── .vscode/                # הגדרות VSCode מומלצות
├── .gitignore
└── README.md
```

## איך מריצים

```bash
npm install
npm start
```

פתח בדפדפן:

```text
http://127.0.0.1:6274/order-tracker.html
```

אפשר עדיין לפתוח את `order-tracker.html` ישירות, אבל סנכרון מיילים ובדיקת מעקב עובדים רק דרך `npm start`.

## מה המערכת עושה

- 📝 הוספה, עריכה ומחיקה של הזמנות
- 🔍 חיפוש וסינון לפי סטטוס / קטגוריה / חנות
- 📊 לוח סטטיסטיקה (סה״כ, החודש, במשלוח, הגיעו, סך הוצאה)
- ↕️ מיון לפי כל עמודה
- 💾 ייצוא/ייבוא JSON לגיבוי
- ✨ כפתור "טען הזמנות שחולצו ממיילים" — טעינה חד-פעמית של 21 הזמנות שחולצו מהמיילים שלך (Gmail + Outlook, 6 חודשים אחרונים)
- 🔄 כפתור "סנכרון מחדש" — קורא לשרת המקומי, בודק מיילים לא-נקראים אם Gmail OAuth מוגדר, ומחזיר הזמנות חדשות
- 📍 מפת מיקומים ופרטי מיקום בלחיצה על הזמנה / סמן במפה
- 🔎 כפתור "בדוק מעקב" — קורא לשרת המקומי, מתחבר לספק tracking אם הוגדר, עם fallback מקומי

## איפה נשמרים הנתונים?

כל הנתונים נשמרים ב-`localStorage` של הדפדפן תחת המפתח `orderTrackerData_v1`. זה אומר:

- הנתונים **לא** מגובים אוטומטית
- הנתונים **לא** מסונכרנים בין דפדפנים / מכשירים
- ניקוי היסטוריית הדפדפן עלול למחוק אותם

**מומלץ לייצא JSON מפעם לפעם** (כפתור "ייצוא JSON" בראש העמוד) ולשמור גיבוי.

## פורמט נתונים

כל הזמנה היא אובייקט JSON בצורה:

```json
{
  "id": "מזהה ייחודי",
  "name": "שם המוצר/הזמנה",
  "store": "Amazon / AliExpress / ...",
  "category": "אלקטרוניקה / בית וגן / ...",
  "date": "2026-04-23",
  "amount": 191.80,
  "currency": "ILS",
  "status": "ordered | processing | shipped | transit | delivered | cancelled | returned",
  "tracking": "מספר מעקב / הזמנה",
  "trackingUrl": "קישור מעקב",
  "currentLocation": "מיקום נוכחי",
  "locationDetails": "פירוט מיקום / אירועי מעקב",
  "trackingCheckedAt": "ISO timestamp",
  "trackingStatusSource": "tracking-link | local-inference | ...",
  "expectedDate": "2026-05-05",
  "notes": "הערות חופשיות",
  "createdAt": "ISO timestamp",
  "updatedAt": "ISO timestamp"
}
```

## חיבור סנכרון אמיתי

השרת המקומי כבר מממש את ה-endpoints שהדף קורא:

```http
POST /api/sync-unread-emails
```

מחזיר:

```json
{
  "orders": [
    {
      "id": "mail-order-123",
      "name": "שם הזמנה",
      "store": "AliExpress",
      "status": "shipped",
      "tracking": "LP123456789IL",
      "trackingUrl": "https://...",
      "currentLocation": "מרכז מיון",
      "locationDetails": "פרטים מהמייל",
      "date": "2026-04-25"
    }
  ]
}
```

בלי הגדרת OAuth, השרת מחזיר את `orders-extracted.json` כ-fallback. כדי לחבר Gmail אמיתי, צור קובץ `.env` לפי `.env.example`:

```bash
cp .env.example .env
```

ומלא:

```env
GMAIL_CLIENT_ID=...
GMAIL_CLIENT_SECRET=...
GMAIL_REFRESH_TOKEN=...
```

ה-scope הדרוש הוא Gmail read-only. השרת מחפש מיילים לא-נקראים עם מילים כמו `order`, `tracking`, `delivery`, `הזמנה`, `משלוח`, ומנסה לחלץ מהם מספר הזמנה, מספר מעקב, קישור מעקב, סכום וסטטוס.

לחיבור Outlook / Microsoft Graph, מלא גם:

```env
OUTLOOK_CLIENT_ID=...
OUTLOOK_CLIENT_SECRET=...
OUTLOOK_REFRESH_TOKEN=...
OUTLOOK_TENANT_ID=common
OUTLOOK_SCOPE=https://graph.microsoft.com/Mail.Read offline_access
```

אם Gmail ו-Outlook מוגדרים יחד, אותו כפתור **סנכרון מחדש** בודק את שניהם.

```http
POST /api/tracking-statuses
```

מקבל `{ "orders": [...] }` ומחזיר:

```json
{
  "updates": [
    {
      "id": "mail-order-123",
      "status": "transit",
      "currentLocation": "בדרך לישראל",
      "locationDetails": "אירוע מעקב אחרון...",
      "expectedDate": "2026-05-02",
      "trackingStatusSource": "carrier-api"
    }
  ]
}
```

בלי ספק tracking מוגדר, השרת מחזיר מיקום משוער לפי מספר המעקב, הסטטוס וקישור המעקב. כדי לחבר ספק חיצוני, מלא ב-`.env`:

```env
TRACKING_API_URL=https://your-tracking-bridge.example/api/statuses
TRACKING_API_KEY=...
```

השרת שולח לספק `{ "orders": [...] }` ומצפה לקבל `{ "updates": [...] }`.

## עריכה וקאסטומיזציה

רוב ה-UI נמצא בקובץ אחד — `order-tracker.html`. הקוד מסודר בשלושה חלקים:

- `<style>` — עיצוב (CSS variables בראש בשביל ערכת צבעים)
- `<body>` — מבנה HTML
- `<script>` — לוגיקת UI (JavaScript וניל, ללא תלויות)
- `server.js` — API מקומי, Gmail OAuth, tracking bridge והגשת הקבצים

אין תהליך בנייה (build) — אחרי שינוי ב-HTML מספיק refresh; אחרי שינוי ב-`server.js` צריך לעצור ולהריץ שוב `npm start`.

## טיפים ל-VSCode

- התקן את ה-extensions המומלצים (VSCode יציע אוטומטית): Live Server + Prettier
- הקובץ מוגדר RTL (`dir="rtl"`) — הטקסט בעברית יוצג נכון ב-preview
- אם אתה רוצה לקמט/לפתוח חלקים בקוד — `Ctrl/Cmd + Shift + P` → `Fold All` / `Unfold All`
