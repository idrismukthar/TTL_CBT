const express = require("express");
const sqlite3 = require("sqlite3").verbose();
const path = require("path");
const session = require("express-session");
const fs = require("fs");
const multer = require("multer");
const XLSX = require("xlsx");
const ExcelJS = require("exceljs");
let activeSessions = {}; // This resets every time you restart the server

const app = express();
const db = new sqlite3.Database("./data/school.db");

// --- 0. STAFF LIST ---
const STAFF_LIST = [
  { staffId: "TTL01", password: "IDRIS", role: "superadmin", surname: "IDRIS" },
  { staffId: "TTL02", password: "BANKE", role: "superadmin", surname: "BANKE" },
  {
    staffId: "TTL03",
    password: "MUKTHAR",
    role: "superadmin",
    surname: "MUKTHAR",
  },
  {
    staffId: "TTL04",
    password: "ODUNAYO",
    role: "superadmin",
    surname: "ODUNAYO",
  },
  { staffId: "TTL05", password: "WALE", role: "admin", surname: "WALE" },
  { staffId: "TTL06", password: "SODIQ", role: "admin", surname: "SODIQ" },
  { staffId: "TTL07", password: "CHISOM", role: "admin", surname: "CHISOM" },
];

// --- 1. DATABASE INIT & SEEDING ---
db.serialize(() => {
  db.run(
    `CREATE TABLE IF NOT EXISTS results (id INTEGER PRIMARY KEY AUTOINCREMENT, admission_no TEXT, surname TEXT, class TEXT, subject TEXT, score REAL, total INTEGER, weighted_score INTEGER, timestamp DATETIME DEFAULT CURRENT_TIMESTAMP)`
  );
  db.run(
    `CREATE TABLE IF NOT EXISTS completed_exams (admission_no TEXT, subject TEXT, UNIQUE(admission_no, subject))`
  );
  db.run(
    `CREATE TABLE IF NOT EXISTS active_exams (subject TEXT, class TEXT, is_active INTEGER, PRIMARY KEY (subject, class))`
  );
  db.run(
    `CREATE TABLE IF NOT EXISTS students (admission_no TEXT PRIMARY KEY, class TEXT, surname TEXT, subjects TEXT)`
  );
  db.run(`CREATE TABLE IF NOT EXISTS subjects (name TEXT PRIMARY KEY)`);

  // Insert the subjects automatically if the table is empty
  const ALL_SUBJECTS = [
    "Accounting",
    "Agricultural Science",
    "Basic Science",
    "Basic Tech",
    "Biology",
    "Book Keeping",
    "Business Studies",
    "Catering Craft",
    "CCA",
    "Chemistry",
    "Christianity Religious Studies",
    "Civic Education",
    "Commerce",
    "Computer and ICT",
    "Creative Arts",
    "Economics",
    "English Studies",
    "Fisheries",
    "Food and Nut",
    "French",
    "Geography",
    "Government",
    "History",
    "Home Economics",
    "Islamic Religious Studies",
    "Literature in English",
    "Mathematics",
    "PHE",
    "Physics",
    "Security Education",
    "Social Studies",
    "Technical Drawing",
    "Yoruba",
    "Further Maths",
  ];

  ALL_SUBJECTS.forEach((sub) => {
    db.run(`INSERT OR IGNORE INTO subjects (name) VALUES (?)`, [sub]);
  });
});
["data/exams", "public/exam_images"].forEach((dir) => {
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
});

// --- 2. CONFIG ---
app.set("view engine", "ejs");
app.use(express.static("public"));
app.use(express.json({ limit: "50mb" }));
app.use(express.urlencoded({ extended: true, limit: "50mb" }));
app.use(
  session({
    secret: "tlmps_v2_secure_key",
    resave: false,
    saveUninitialized: false,
    cookie: { maxAge: 12 * 60 * 60 * 1000 },
  })
);

const upload = multer({
  storage: multer.diskStorage({
    destination: "public/exam_images/",
    filename: (req, file, cb) =>
      cb(null, Date.now() + path.extname(file.originalname)),
  }),
});

// --- 3. TEACHER/ADMIN ROUTES ---
app.get("/teacher", (req, res) => res.render("teacher_login", { error: null }));

app.post("/teacher-login", (req, res) => {
  const { staff_id, surname } = req.body;
  const user = STAFF_LIST.find(
    (s) =>
      s.staffId === staff_id.trim() &&
      s.password === surname.trim().toUpperCase()
  );
  if (user) {
    req.session.teacher = user;
    res.redirect("/setter");
  } else res.render("teacher_login", { error: "Invalid Credentials" });
});

app.get("/setter", (req, res) => {
  if (!req.session.teacher) return res.redirect("/teacher");
  db.all(`SELECT name FROM subjects ORDER BY name ASC`, (err, rows) => {
    res.render("setter", { user: req.session.teacher, subjects: rows || [] });
  });
});

// --- THE ONLY ADMIN ROUTE ---
app.get("/admin", (req, res) => {
  if (!req.session.teacher || req.session.teacher.role !== "superadmin") {
    return res.redirect("/setter");
  }

  const examDir = path.join(__dirname, "data", "exams");

  // 1. Only read actual JSON files from the folder
  let files = [];
  if (fs.existsSync(examDir)) {
    files = fs.readdirSync(examDir).filter((f) => f.endsWith(".json"));
  }

  // 2. Get active status from DB
  db.all(`SELECT * FROM active_exams`, (err, activeExams) => {
    // 3. Render the SUPERADMIN page as the main panel
    res.render("superadmin", {
      user: req.session.teacher,
      files: files,
      activeExams: activeExams || [],
    });
  });
});

// Add this so the Results link works!
app.get("/admin/results", (req, res) => {
  if (!req.session.teacher) return res.redirect("/teacher");
  db.all(`SELECT name FROM subjects ORDER BY name ASC`, (err, subjects) => {
    res.render("admin_results", { subjects: subjects || [] });
  });
});

app.post("/admin/toggle-exam", (req, res) => {
  if (!req.session.teacher || req.session.teacher.role !== "superadmin")
    return res.sendStatus(403);
  const { subject, studentClass, action } = req.body;
  const is_active = action === "activate" ? 1 : 0;

  db.run(
    `INSERT INTO active_exams (subject, class, is_active) 
            VALUES (?, ?, ?) 
            ON CONFLICT(subject, class) DO UPDATE SET is_active = ?`,
    [subject, studentClass, is_active, is_active],
    (err) => {
      if (err) return res.status(500).json({ success: false });
      res.json({ success: true });
    }
  );
});

app.get("/admin/bulk-upload", (req, res) => {
  if (!req.session.teacher) return res.redirect("/teacher");
  db.all(`SELECT name FROM subjects ORDER BY name ASC`, (err, subjects) => {
    res.render("bulk_upload", { user: req.session.teacher, subjects });
  });
});

// --- 4. EXAM API ---
app.post("/admin/save-exam-file", (req, res) => {
  if (!req.session.teacher) return res.sendStatus(401);
  const { term, subject, className, examData } = req.body;

  // This matches your folder: "First Term_JSS1_Basic_Tech.json"
  const fileName = `${term}_${className}_${subject.replace(/\s+/g, "_")}.json`;

  fs.writeFileSync(
    path.join(__dirname, "data", "exams", fileName),
    JSON.stringify(examData, null, 2)
  );
  res.json({ success: true });
});

app.get("/admin/my-exams", (req, res) => {
  const files = fs.readdirSync("data/exams").filter((f) => f.endsWith(".json"));
  res.json(
    files.map((f) => ({
      fileName: f,
      displayName: f.replace(".json", "").replace(/_/g, " "),
    }))
  );
});

app.post("/admin/upload-image", upload.single("exam_image"), (req, res) => {
  if (req.file) res.json({ imageUrl: req.file.filename });
  else res.status(400).json({ error: "Upload failed" });
});

app.get("/admin/api/results-data", (req, res) => {
  // 1. Safety check: ensure only teachers/admin can see this
  if (!req.session.teacher) return res.sendStatus(401);

  const { class: studentClass, subject } = req.query;

  // 2. We use LEFT JOIN so we see EVERY student in the class.
  // We pull weighted_score (the 30-mark one) and total (to see the raw result).
  const query = `
      SELECT 
        s.admission_no, 
        s.surname, 
        s.class,
        r.score, 
        r.total, 
        r.weighted_score 
      FROM students s 
      LEFT JOIN results r ON s.admission_no = r.admission_no AND r.subject = ?
      WHERE s.class = ?
      ORDER BY s.surname ASC
  `;

  db.all(query, [subject, studentClass], (err, rows) => {
    if (err) {
      console.error("DB Error:", err);
      return res.status(500).json([]);
    }
    res.json(rows);
  });
});
app.get("/teacher-logout", (req, res) => {
  req.session.destroy(() => res.redirect("/teacher"));
});

// --- 5. STUDENT ENGINE ---
app.get("/", (req, res) => res.render("login", { error: null }));

app.post("/login", (req, res) => {
  const { admission_no, surname, student_class } = req.body;
  db.get(
    `SELECT * FROM students WHERE admission_no = ?`,
    [admission_no.trim()],
    (err, student) => {
      if (
        student &&
        student.surname === surname.trim().toUpperCase() &&
        student.class === student_class
      ) {
        req.session.student = student;
        res.redirect("/dashboard");
      } else
        res.render("login", {
          error: "Try Logging in Again, your Credentials are wrong",
        });
    }
  );
});

app.get("/dashboard", (req, res) => {
  if (!req.session.student) return res.redirect("/");
  const student = req.session.student;
  const offeredSubjects = JSON.parse(student.subjects || "[]");
  db.all(
    `SELECT subject FROM active_exams WHERE class = ? AND is_active = 1`,
    [student.class],
    (err, activeRows) => {
      const activeSubjects = (activeRows || []).map((r) => r.subject);
      db.all(
        `SELECT subject FROM completed_exams WHERE admission_no = ?`,
        [student.admission_no],
        (err, doneRows) => {
          const finishedSubjects = (doneRows || []).map((r) => r.subject);
          const availableExams = activeSubjects.filter(
            (sub) =>
              offeredSubjects.includes(sub) && !finishedSubjects.includes(sub)
          );
          res.render("dashboard", { student, availableExams });
        }
      );
    }
  );
});

app.get("/logout", (req, res) => {
  req.session.destroy(() => res.redirect("/"));
});

app.post("/submit-results", (req, res) => {
  if (!req.session.student) return res.status(401).json({ success: false });

  const { subject, studentAnswers } = req.body;
  const student = req.session.student;
  const studentClass = student.class;

  // --- SECURITY LAYER: SERVER-SIDE TIME CHECK ---
  const timerKey = `start_${subject}_${studentClass}`;
  const durationKey = `duration_${subject}`;

  const startTime = req.session[timerKey];
  const duration = req.session[durationKey];

  if (startTime && duration) {
    const now = Date.now();
    const gracePeriod = 45000; // 45 seconds extra for network/saving lag

    if (now - startTime > duration + gracePeriod) {
      console.log(
        `🚨 SECURITY ALERT: ${student.surname} attempted late submission.`
      );
      return res.status(403).json({
        success: false,
        message: "Exam time has expired. Submission rejected.",
      });
    }
  }

  try {
    const files = fs.readdirSync("data/exams");
    const fileName = files.find(
      (f) =>
        f.toLowerCase().includes(studentClass.toLowerCase()) &&
        f.toLowerCase().replace(/_/g, " ").includes(subject.toLowerCase())
    );

    if (!fileName)
      return res
        .status(404)
        .json({ success: false, message: "Exam file not found" });

    const examData = JSON.parse(
      fs.readFileSync(path.join("data/exams", fileName), "utf8")
    );

    let rawScore = 0;
    examData.questions.forEach((q, idx) => {
      if (studentAnswers[idx] !== undefined && studentAnswers[idx] !== null) {
        if (parseInt(studentAnswers[idx]) === q.correct) {
          rawScore++;
        }
      }
    });

    const weightedScore = Math.round(
      (rawScore / examData.questions.length) * 30
    );

    // Save Result to DB
    db.run(
      `INSERT INTO results (admission_no, surname, class, subject, score, total, weighted_score) VALUES (?, ?, ?, ?, ?, ?, ?)`,
      [
        student.admission_no,
        student.surname,
        studentClass,
        subject,
        rawScore,
        examData.questions.length,
        weightedScore,
      ]
    );

    // Mark as Completed
    db.run(
      `INSERT OR IGNORE INTO completed_exams (admission_no, subject) VALUES (?, ?)`,
      [student.admission_no, subject]
    );

    // --- CLEANUP: KILL THE TIMER ---
    delete req.session[timerKey];
    delete req.session[durationKey];
    // Also remove from Live Monitor
    if (typeof activeSessions !== "undefined") {
      delete activeSessions[student.admission_no];
    }

    res.json({ success: true, score: weightedScore });
  } catch (err) {
    console.error(err);
    res
      .status(500)
      .json({ success: false, message: "Server error during submission" });
  }
});
// --- ADMIN CONTROL API ---

// 1. Toggle Exam Visibility
app.post("/admin/toggle-exam", (req, res) => {
  if (!req.session.teacher || req.session.teacher.role !== "superadmin")
    return res.sendStatus(403);
  const { subject, studentClass, action } = req.body;
  const is_active = action === "activate" ? 1 : 0;

  db.run(
    `INSERT INTO active_exams (subject, class, is_active) 
            VALUES (?, ?, ?) 
            ON CONFLICT(subject, class) DO UPDATE SET is_active = ?`,
    [subject, studentClass, is_active, is_active],
    (err) => {
      if (err) return res.status(500).json({ success: false });
      res.json({ success: true });
    }
  );
});

// 2. Check Student Finished Exams

app.get("/admin/live", (req, res) => {
  if (!req.session.teacher || req.session.teacher.role !== "superadmin") {
    return res.redirect("/setter");
  }
  res.render("admin_live"); // This renders the admin_live.ejs we made earlier
});

app.get("/admin/student-status/:adm", (req, res) => {
  if (!req.session.teacher) return res.sendStatus(401);
  const adm = req.params.adm;

  db.all(
    `SELECT subject FROM completed_exams WHERE admission_no = ?`,
    [adm],
    (err, rows) => {
      if (err) return res.status(500).json({ error: "DB Error" });
      res.json({ finishedExams: rows.map((r) => r.subject) });
    }
  );
});

// 3. Reset Student (Delete Result & Completed Record)
app.post("/admin/reset-student", (req, res) => {
  if (!req.session.teacher || req.session.teacher.role !== "superadmin")
    return res.sendStatus(403);
  const { admission_no, subject } = req.body;

  db.serialize(() => {
    // Remove from completed list
    db.run(
      `DELETE FROM completed_exams WHERE admission_no = ? AND subject = ?`,
      [admission_no, subject]
    );
    // Remove the actual score result
    db.run(
      `DELETE FROM results WHERE admission_no = ? AND subject = ?`,
      [admission_no, subject],
      (err) => {
        if (err) return res.status(500).json({ success: false });
        res.json({ success: true });
      }
    );
  });
});

//pinging API for live exam status

// The "Heartbeat" - Students call this while writing
app.post("/api/ping", (req, res) => {
  if (req.session.student) {
    const { admission_no, surname } = req.session.student;
    const { subject } = req.body; // Getting the subject from the student

    activeSessions[admission_no] = {
      admission_no,
      surname,
      current_subject: subject || "<%= exam.subject %>", // Matches your EJS key
      lastSeen: Date.now(),
    };
  }
  res.sendStatus(200);
});

// The Live Monitor Route (Updates your dashboard)
app.get("/admin/api/live-status", (req, res) => {
  const now = Date.now();
  // Clean up: Remove students who haven't "pinged" in 60 seconds (they closed the tab)
  Object.keys(activeSessions).forEach((id) => {
    if (now - activeSessions[id].lastSeen > 60000) delete activeSessions[id];
  });

  res.json(Object.values(activeSessions));
});

// live viewing of exam page for superadmin only
// --- LIVE MONITOR API ---
app.get("/admin/api/live-status", (req, res) => {
  if (!req.session.teacher) return res.sendStatus(401);

  // We fetch students who have results but haven't been 'finalized'
  // or simply the latest entries in the results table to see progress.
  const query = `
        SELECT admission_no, surname, subject as current_subject, score as answered, total as total_questions 
        FROM results 
        WHERE timestamp > datetime('now', '-30 minutes')
        ORDER BY timestamp DESC
    `;

  db.all(query, [], (err, rows) => {
    if (err) return res.status(500).json([]);
    res.json(rows);
  });
});

// --- EXCEL FOLDER SAVER ---
app.post("/admin/save-excel-to-folder", async (req, res) => {
  if (!req.session.teacher) return res.sendStatus(401);

  const { term, class: studentClass, subject, data } = req.body;

  try {
    // 1. Build path: C:\...\aReport_card\First_term\JSS1
    const folderPath = path.join(__dirname, "aReport_card", term, studentClass);

    // 2. Create folder if it doesn't exist
    if (!fs.existsSync(folderPath)) {
      fs.mkdirSync(folderPath, { recursive: true });
    }

    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Results");

    // 3. Define the exact columns you wanted
    sheet.columns = [
      { header: "ADMISSION NO", key: "admission_no", width: 20 },
      { header: "SURNAME", key: "surname", width: 25 },
      { header: "CA (40 MARKS)", key: "ca", width: 15 },
      { header: "MCQ (30 MARKS)", key: "mcq", width: 15 },
      { header: "THEORY (30 MARKS)", key: "theory", width: 15 },
      { header: "TOTAL (100)", key: "total", width: 15 },
    ];

    // 4. Add the students
    data.forEach((s, index) => {
      const rowNum = index + 2; // +2 because header is row 1
      sheet.addRow({
        admission_no: s.admission_no,
        surname: s.surname,
        ca: "",
        mcq: s.weighted_score || 0,
        theory: "",
        total: { formula: `SUM(C${rowNum}:E${rowNum})` },
      });
    });

    // 5. File name format: First_term_JSS1_Mathematics.xlsx
    const fileName = `${term}_${studentClass}_${subject.replace(
      /\s+/g,
      "_"
    )}.xlsx`;
    const fullPath = path.join(folderPath, fileName);

    await workbook.xlsx.writeFile(fullPath);
    res.json({ success: true, message: "Saved to " + fullPath });
  } catch (error) {
    console.error("Excel Save Error:", error);
    res.status(500).json({ success: false, message: error.message });
  }
});

app.get("/start-exam/:subject", (req, res) => {
  if (!req.session.student) return res.redirect("/");

  const subject = req.params.subject;
  const studentClass = req.session.student.class;

  try {
    const examsDir = path.join(__dirname, "data", "exams");
    const files = fs.readdirSync(examsDir);

    const fileName = files.find(
      (f) =>
        f.toLowerCase().includes(studentClass.toLowerCase()) &&
        f.toLowerCase().replace(/_/g, " ").includes(subject.toLowerCase())
    );

    if (!fileName) {
      console.error(`File not found for: ${subject} in ${studentClass}`);
      return res.send(`<h1>Exam file not found for ${subject}!</h1>`);
    }

    const rawData = fs.readFileSync(path.join(examsDir, fileName), "utf8");
    const parsedData = JSON.parse(rawData);

    // --- TIMING LOGIC START ---
    // If the student switches subjects or starts fresh, we set the timer
    // We use a unique key per subject so timing doesn't clash
    const timerKey = `start_${subject}_${studentClass}`;

    if (!req.session[timerKey]) {
      req.session[timerKey] = Date.now();
      // Use duration from JSON file, or default to 40 mins
      req.session[`duration_${subject}`] =
        (parsedData.duration || 40) * 60 * 1000;
    }

    const startTime = req.session[timerKey];
    const duration = req.session[`duration_${subject}`];
    const timeLeftMs = Math.max(0, duration - (Date.now() - startTime));
    // --- TIMING LOGIC END ---

    res.render("exam", {
      student: req.session.student,
      timeLeft: timeLeftMs, // Pass this to EJS
      exam: {
        subject: subject,
        questions: parsedData.questions,
        duration: parsedData.duration || 40,
      },
    });
  } catch (err) {
    console.error("Error loading exam:", err);
    res.status(500).send("Internal Server Error");
  }
});
app.listen(3000, () => console.log(`🚀 CBT V2 LIVE at http://localhost:3000`));
