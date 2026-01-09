const xlsx = require("xlsx");
const sqlite3 = require("sqlite3").verbose();
const path = require("path");
const fs = require("fs");

const DB_PATH = path.join(__dirname, "data", "school.db");
const EXCEL_FILES = [
  "JSS1.xlsx",
  "JSS2.xlsx",
  "JSS3.xlsx",
  "SSS1.xlsx",
  "SSS2.xlsx",
  "SSS3.xlsx",
];

const db = new sqlite3.Database(DB_PATH);

db.serialize(() => {
  db.run("DROP TABLE IF EXISTS students");
  db.run(`CREATE TABLE students (
        admission_no TEXT PRIMARY KEY, 
        class TEXT,
        surname TEXT,
        m_name TEXT,
        l_name TEXT,
        url TEXT,
        subjects TEXT
    )`);

  const studentStmt = db.prepare(
    `INSERT INTO students VALUES (?, ?, ?, ?, ?, ?, ?)`
  );

  EXCEL_FILES.forEach((fileName) => {
    const filePath = path.join(__dirname, fileName);
    if (!fs.existsSync(filePath)) return;

    const workbook = xlsx.readFile(filePath);
    const data = xlsx.utils.sheet_to_json(
      workbook.Sheets[workbook.SheetNames[0]]
    );

    // Grab headers for subject registration
    const headers = xlsx.utils.sheet_to_json(
      workbook.Sheets[workbook.SheetNames[0]],
      { header: 1 }
    )[0];
    const urlIndex = headers.indexOf("url");
    const subjectHeaders = headers.slice(urlIndex + 1);

    data.forEach((row) => {
      // THE "NYSC-PROOF" CLEANING LOGIC START
      const clean = (val) => (val ? String(val).trim().toUpperCase() : "");

      const admissionNo = String(row.admission_no || "").trim(); // ID stays as is but trimmed
      const studentClass = clean(row.class || fileName.replace(".xlsx", ""));
      const surname = clean(row.surname);
      const m_name = clean(row.m_name);
      const l_name = clean(row.l_name);
      const photoUrl = String(row.url || "default.jpg").trim(); // URLs don't need uppercase
      // THE "NYSC-PROOF" CLEANING LOGIC END

      if (!admissionNo) return;

      let offered = [];
      subjectHeaders.forEach((subject) => {
        const val = row[subject];
        // Trim and check if the cell has any value (like an 'X')
        if (val && String(val).trim() !== "") {
          offered.push(subject.trim()); // We keep subject names as they appear in headers
        }
      });

      studentStmt.run(
        admissionNo,
        studentClass,
        surname,
        m_name,
        l_name,
        photoUrl,
        JSON.stringify(offered)
      );
    });
    console.log(
      `✅ Cleaned & Imported ${data.length} records from ${fileName}`
    );
  });
  studentStmt.finalize();
});
db.close();
