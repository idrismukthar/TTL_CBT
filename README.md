
<div align="center">
<img src="public/passports/tlmps_llogo.png" width="120" alt="TTL-CBT Logo">
<h1>V2 Premium School Assessment & Management System</h1>

<p>
<a href="[https://nodejs.org/](https://nodejs.org/)"><img src="[https://img.shields.io/badge/Node.js-339933?style=for-the-badge&logo=nodedotjs&logoColor=white](https://www.google.com/search?q=https://img.shields.io/badge/Node.js-339933%3Fstyle%3Dfor-the-badge%26logo%3Dnodedotjs%26logoColor%3Dwhite)" alt="NodeJS"></a>
<a href="[https://expressjs.com/](https://expressjs.com/)"><img src="[https://img.shields.io/badge/Express.js-000000?style=for-the-badge&logo=express&logoColor=white](https://www.google.com/search?q=https://img.shields.io/badge/Express.js-000000%3Fstyle%3Dfor-the-badge%26logo%3Dexpress%26logoColor%3Dwhite)" alt="ExpressJS"></a>
<a href="[https://www.sqlite.org/](https://www.sqlite.org/)"><img src="[https://img.shields.io/badge/SQLite3-003B57?style=for-the-badge&logo=sqlite&logoColor=white](https://www.google.com/search?q=https://img.shields.io/badge/SQLite3-003B57%3Fstyle%3Dfor-the-badge%26logo%3Dsqlite%26logoColor%3Dwhite)" alt="SQLite"></a>
<a href="[https://ejs.co/](https://ejs.co/)"><img src="[https://img.shields.io/badge/EJS-Templating-B4CA65?style=for-the-badge&logo=ejs&logoColor=black](https://www.google.com/search?q=https://img.shields.io/badge/EJS-Templating-B4CA65%3Fstyle%3Dfor-the-badge%26logo%3Dejs%26logoColor%3Dblack)" alt="EJS"></a>
</p>
<p>
<a href="[https://www.javascript.com/](https://www.javascript.com/)"><img src="[https://img.shields.io/badge/JavaScript-F7DF1E?style=for-the-badge&logo=javascript&logoColor=black](https://www.google.com/search?q=https://img.shields.io/badge/JavaScript-F7DF1E%3Fstyle%3Dfor-the-badge%26logo%3Djavascript%26logoColor%3Dblack)" alt="JavaScript"></a>
<a href="[https://www.microsoft.com/en-us/microsoft-365/excel](https://www.microsoft.com/en-us/microsoft-365/excel)"><img src="[https://img.shields.io/badge/MS_Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white](https://www.google.com/search?q=https://img.shields.io/badge/MS_Excel-217346%3Fstyle%3Dfor-the-badge%26logo%3Dmicrosoftexcel%26logoColor%3Dwhite)" alt="MS Excel"></a>
<a href="[https://www.latex-project.org/](https://www.latex-project.org/)"><img src="[https://img.shields.io/badge/LaTeX-Support-008080?style=for-the-badge&logo=latex&logoColor=white](https://www.google.com/search?q=https://img.shields.io/badge/LaTeX-Support-008080%3Fstyle%3Dfor-the-badge%26logo%3Dlatex%26logoColor%3Dwhite)" alt="LaTeX"></a>
</p>

<h4>The "Big Five" of local school network testing.</h4>
</div>

---

## 🚀 Overview

**TTL-CBT V2** is a high-performance, LAN-based examination platform designed for modern secondary schools. It transforms any local network into a secure, professional testing center—supporting everything from daily quizzes to official terminal examinations and JAMB preparation.

## 🛠 The Tech Stack (Engine Room)

| Technology | Purpose |
| --- | --- |
| **[Express.js](https://expressjs.com/)** | Handles all system routing and back-end middle-ware. |
| **[EJS](https://ejs.co/)** | Templating engine for rendering dynamic student dashboards. |
| **[SQLite3](https://www.sqlite.org/)** | Zero-config, serverless database for blazing-fast local queries. |
| **[XLSX (SheetJS)](https://sheetjs.com/)** | The heavy lifter that parses JSS1-SSS3 Excel student records. |
| **[MathJax](https://www.mathjax.org/)** | LaTeX renderer for textbook-quality mathematical equations. |
| **[Express-Session](https://www.npmjs.com/package/express-session)** | Managing secure student login sessions and state. |

---

## 🌟 Why Choose TTL-CBT V2?

* **Offline First:** Run full-scale exams without an internet connection. No data costs, no downtime.
* **Advanced Math Engine:** Full **LaTeX & MathJax** support. Render complex equations beautifully.
* **Live Invigilation:** Watch student progress, time remaining, and status in real-time.
* **Smart Automation:** Import 1,000+ students from Excel and export results with one click.
* **Bonus Report Card Maker:** Generate school report cards to simplify end-of-term processing.

---

## 🛠️ Quick Start (The "One-Click" Setup)

1. **Install Requirements:** Install [Node.js](https://nodejs.org/).
2. **Sync Data:** Ensure student Excel files (`JSS1.xlsx`, etc.) are in the root folder.
3. **Launch:** Double-click the **`Start Cbt Exam`** icon on your desktop.
4. **Connect:** * **Admin/Teachers:** `http://localhost:3000/admin`
* **Students:** `http://[YOUR_IP]:3000`



---

## 📊 Data Management (The Excel Guide)

### **Excel Header Structure**

| admission_no | surname | m_name | l_name | class | Mathematics | English |
| --- | --- | --- | --- | --- | --- | --- |
| 2024/001 | KEHINDE | DANJUMA | CHIKEZIE | JSS1 | X | X |

* **Registration:** Place an "**X**" OR a "**1**" under the subject column to register a student.
* **Passports:** Name photos as `admission_no.jpg` in `public/passports/`.

---

## 📝 Exam Creation (JSON & LaTeX)

Exams go in `data/exams/`. Convention: `Term_Class_Subject.json`.

```json
{
  "subject": "Further Maths",
  "duration": 60,
  "questions": [
    {
      "text": "Find the derivative of $f(x) = \sin(x^2)$",
      "options": ["$2x \cos(x^2)$", "$\cos(2x)$", "$x^2 \sin(x)$", "None"],
      "correct": 0
    }
  ]
}

```

---

## 🛡️ Maintenance & Security

* **Server Continuity:** Timers are server-side; refreshing the browser does not reset time.
* **Data Integrity:** The system performs a "Fresh Sync" on every startup.
* **Security:** Admin routes are restricted via session-based authentication.

---

## 🏗️ Project Structure

* `server.js`: The Brain (Logic & Routing)
* `importer.js`: The Muscle (Excel to Database sync)
* `data/school.db`: The Vault (Encrypted SQLite storage)
* `views/`: The Face (Professional UI/UX)
* `public/`: The Gallery (Logos, Passports, Assets)

---

## 📩 Contact & Support

**Developer:** Mukthar

**Email:** [Idrismukthar6@gmail.com]

**GitHub:** [idrismukthar](https://www.google.com/search?q=https://github.com/idrismukthar)

**Developed with ❤️ by MILES TECH ENTERPRISE © 2026**
