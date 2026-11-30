const xlsx = require("xlsx");
const sqlite3 = require("sqlite3").verbose();
const path = require("path");
const fs = require("fs");

const DB_PATH = process.env.CBT_DB_PATH || path.join(__dirname, "data", "school.db");
const EXCEL_FILES = [
  "JSS1.xlsx",
  "JSS2.xlsx",
  "JSS3.xlsx",
  "SSS1.xlsx",
  "SSS2.xlsx",
  "SSS3.xlsx",
];
const STUDENT_COLUMNS = new Set([
  "admission_no",
  "surname",
  "m_name",
  "l_name",
  "class",
  "url",
]);

const db = new sqlite3.Database(DB_PATH);

function allDb(sql, params = []) {
  return new Promise((resolve, reject) => {
    db.all(sql, params, (error, rows) => {
      if (error) return reject(error);
      resolve(rows);
    });
  });
}

function runDb(sql, params = []) {
  return new Promise((resolve, reject) => {
    db.run(sql, params, function (error) {
      if (error) return reject(error);
      resolve(this);
    });
  });
}

function readStudentFiles() {
  const importedStudents = [];
  for (const fileName of EXCEL_FILES) {
    const filePath = path.join(__dirname, fileName);
    if (!fs.existsSync(filePath)) continue;

    const workbook = xlsx.readFile(filePath);
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    if (!sheet) throw new Error(`${fileName} does not contain a worksheet.`);
    const rows = xlsx.utils.sheet_to_json(sheet);
    const headers = xlsx.utils.sheet_to_json(sheet, { header: 1 })[0] || [];
    const subjectHeaders = headers.filter(
      (header) => !STUDENT_COLUMNS.has(String(header).trim().toLowerCase())
    );

    rows.forEach((row) => {
      const clean = (value) => (value ? String(value).trim().toUpperCase() : "");
      const admissionNo = String(row.admission_no || "").trim();
      const studentClass = clean(row.class || path.parse(fileName).name);
      if (!admissionNo) return;

      const offeredSubjects = subjectHeaders
        .filter((subject) => row[subject] && String(row[subject]).trim() !== "")
        .map((subject) => String(subject).trim());

      importedStudents.push({
        admissionNo,
        studentClass,
        surname: clean(row.surname),
        middleName: clean(row.m_name),
        lastName: clean(row.l_name),
        photoUrl: String(row.url || "default.jpg").trim(),
        offeredSubjects,
        sourceFile: fileName,
      });
    });
  }
  return importedStudents;
}

async function main() {
  const importedStudents = readStudentFiles();
  if (!importedStudents.length) {
    throw new Error("No student records were found in the JSS1–SSS3 workbooks. Existing student records were not changed.");
  }

  let catalogRows;
  try {
    catalogRows = await allDb(
      `SELECT name, level_category FROM subject_catalog`
    );
  } catch (error) {
    if (error.message.includes("no such table")) {
      throw new Error("Start the CBT server once to initialize the subject catalog, then register subjects on the Subjects page before importing students.");
    }
    throw error;
  }
  const catalog = new Set(
    catalogRows.map((subject) =>
      `${subject.level_category}:${subject.name.toLocaleLowerCase()}`
    )
  );
  const unregistered = new Set();
  importedStudents.forEach((student) => {
    const level = /^JSS[1-3]$/.test(student.studentClass)
      ? "JSS"
      : /^SSS[1-3]$/.test(student.studentClass)
        ? "SSS"
        : null;
    student.offeredSubjects.forEach((subject) => {
      if (!level || !catalog.has(`${level}:${subject.toLocaleLowerCase()}`)) {
        unregistered.add(`${student.studentClass}: ${subject}`);
      }
    });
  });
  if (unregistered.size) {
    throw new Error(
      `Register these class subjects on the Subjects page before importing students:\n${[...unregistered].join("\n")}\nExisting student records were not changed.`
    );
  }

  await runDb("BEGIN IMMEDIATE");
  try {
    await runDb("DROP TABLE IF EXISTS students");
    await runDb(`CREATE TABLE students (
      admission_no TEXT PRIMARY KEY,
      class TEXT,
      surname TEXT,
      m_name TEXT,
      l_name TEXT,
      url TEXT,
      subjects TEXT
    )`);
    for (const student of importedStudents) {
      await runDb(
        `INSERT INTO students
         (admission_no, class, surname, m_name, l_name, url, subjects)
         VALUES (?, ?, ?, ?, ?, ?, ?)`,
        [
          student.admissionNo,
          student.studentClass,
          student.surname,
          student.middleName,
          student.lastName,
          student.photoUrl,
          JSON.stringify(student.offeredSubjects),
        ]
      );
    }
    await runDb("COMMIT");
    const importedByFile = new Map();
    importedStudents.forEach(({ sourceFile }) => {
      importedByFile.set(sourceFile, (importedByFile.get(sourceFile) || 0) + 1);
    });
    importedByFile.forEach((count, fileName) => {
      console.log(`Imported ${count} student records from ${fileName}.`);
    });
  } catch (error) {
    try {
      await runDb("ROLLBACK");
    } catch (rollbackError) {
      console.error("Student import rollback failed:", rollbackError);
    }
    throw error;
  }
}

main()
  .catch((error) => {
    console.error("Student import failed:", error.message);
    process.exitCode = 1;
  })
  .finally(() => {
    db.close((error) => {
      if (error) {
        console.error("Student import database close failed:", error);
        process.exitCode = 1;
      }
    });
  });
