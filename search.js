const express = require("express");
const xlsx = require("xlsx");
const path = require("path");
const jalaali = require("jalaali-js"); // npm install jalaali-js

const app = express();
const PORT = 3000;

// مسیر فایل Excel
const excelPath = path.join(__dirname, "excel", "filteredData.xlsx");

// کالاهای مورد بررسی
const keywords = ["پیراهن", "شلوار", "کت و شلوار", "کلاه", "کفش", "کاپشن", "بادگیر", "مانتو"];

// بارگذاری داده‌ها
let workbook;
try {
  workbook = xlsx.readFile(excelPath);
  console.log("✅ Excel file loaded successfully!");
} catch (error) {
  console.error("❌ Error loading Excel file:", error.message);
  process.exit(1);
}

const sheetName = workbook.SheetNames[0];
const sheet = workbook.Sheets[sheetName];
const data = xlsx.utils.sheet_to_json(sheet);

app.use(express.urlencoded({ extended: true }));

// تبدیل تاریخ شمسی yyyy/mm/dd به Date میلادی
function shamsiToDate(shamsiStr) {
  if (!shamsiStr) return null;
  const parts = shamsiStr.split("/").map(p => parseInt(p, 10));
  if (parts.length !== 3) return null;
  const jYear = parts[0], jMonth = parts[1], jDay = parts[2];
  const gDate = jalaali.toGregorian(jYear, jMonth, jDay);
  return new Date(gDate.gy, gDate.gm - 1, gDate.gd);
}

// صفحه اصلی با input بزرگ و وسط صفحه
app.get("/", (req, res) => {
  res.send(`
  <html lang="fa">
  <head>
    <meta charset="UTF-8">
    <title>جستجوی کارمند</title>
    <style>
      body { font-family: sans-serif; direction: rtl; padding: 0; margin:0; display:flex; justify-content:center; align-items:center; height:100vh; background:#f5f5f5; }
      .container { text-align:center; }
      input { padding: 15px; width: 400px; margin-right: 10px; font-size:16px; }
      button { padding: 15px 25px; cursor: pointer; border-radius: 5px; border: none; background: #2196f3; color: white; font-size:16px; }
      button:hover { background: #1976d2; }
    </style>
  </head>
  <body>
    <div class="container">
      <h2>جستجوی آخرین دریافت کالا</h2>
      <form method="POST" action="/search">
        <input type="text" name="query" placeholder="نام یا کد پرسنلی را وارد کنید" value="" required />
        <button type="submit">جستجو 🔍</button>
      </form>
    </div>
  </body>
  </html>
  `);
});

// مسیر جستجو
app.post("/search", (req, res) => {
  const query = req.body.query.trim();

  // فیلتر داده‌ها
  const filtered = data.filter(row => {
    const name = row["نام کارمند"] || "";
    const code = row["کد پرسنلی"] || "";
    return name.includes(query) || code.includes(query);
  });

  if (filtered.length === 0) {
    return res.send(`<h3>هیچ رکوردی پیدا نشد برای: ${query}</h3><a href="/">بازگشت</a>`);
  }

  // گروه‌بندی بر اساس کد پرسنلی
  const grouped = {};
  filtered.forEach(row => {
    const code = row["کد پرسنلی"];
    if (!grouped[code]) grouped[code] = [];
    grouped[code].push(row);
  });

  const today = new Date();

  // ساخت جدول HTML
  let tableHTML = `<table style="border-collapse: collapse; width: 100%; background: white;">`;

  // ردیف هدر با نام ستون‌ها (ستون اول برای نام + کد)
  tableHTML += `<thead><tr><th>نام و کد پرسنلی</th>${keywords.map(k => `<th>${k}</th>`).join("")}</tr></thead>`;
  tableHTML += `<tbody>`;

  Object.values(grouped).forEach(personRows => {
    const person = personRows[0]; 
    const personTitle = `${person["نام کارمند"]} - ${person["کد پرسنلی"]}`;

    // آخرین تاریخ هر کالا
    const lastDates = {};
    keywords.forEach(k => lastDates[k] = null);
    const originalDates = {}; // تاریخ شمسی اصلی برای نمایش داخل سلول

    personRows.forEach(row => {
      const item = row["نام کالا"] || "";
      const dateStr = row["تاریخ تحویل"] || "";
      const d = shamsiToDate(dateStr);
      if (!d) return;

      keywords.forEach(k => {
        if (item.includes(k)) {
          if (!lastDates[k] || d > lastDates[k]) {
            lastDates[k] = d;
            originalDates[k] = dateStr; // ذخیره تاریخ شمسی برای نمایش
          }
        }
      });
    });

    // ردیف‌ها با رنگ‌ها
    const rowHTML = keywords.map(k => {
      const d = lastDates[k];
      if (!d) return `<td style="background:#eee;">-</td>`;
      const diffDays = (today - d) / (1000*60*60*24);
      const color = diffDays >= 365 ? "rgba(0,255,0,0.3)" : "rgba(255,0,0,0.3)";
      return `<td style="background:${color}">${originalDates[k]}</td>`;
    }).join("");

    tableHTML += `<tr><td style="text-align:right; font-weight:bold; background:#ddd;">${personTitle}</td>${rowHTML}</tr>`;
  });

  tableHTML += `</tbody></table>`;

  res.send(`
  <html lang="fa">
  <head>
    <meta charset="UTF-8">
    <title>نتیجه جستجو</title>
    <style>
      body { font-family: sans-serif; direction: rtl; padding: 30px; background: #f5f5f5; }
      table, th, td { border: 1px solid #ccc; padding: 8px; text-align: center; }
      th { background: #4caf50; color: white; }
      a { display:block; margin-top:15px; text-decoration:none; color:#2196f3; }
    </style>
  </head>
  <body>
    <h2>نتایج جستجو برای: ${query}</h2>
    ${tableHTML}
    <a href="/">🔙 بازگشت</a>
  </body>
  </html>
  `);
});

// اجرای سرور
app.listen(PORT, () => {
  console.log(`Server is running at http://localhost:${PORT}`);
});