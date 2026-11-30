require('dotenv').config();
const express = require("express");
const sqlite3 = require("sqlite3").verbose();
const path = require("path");
const session = require("express-session");
const fs = require("fs");
const crypto = require("crypto");
const multer = require("multer");
const XLSX = require("xlsx");
const ExcelJS = require("exceljs");
let activeSessions = {}; // This resets every time you restart the server

const bcrypt = require('bcrypt');

const app = express();
const serverPort = Number(process.env.PORT) || 3000;
const db = new sqlite3.Database(
  process.env.CBT_DB_PATH || path.join(__dirname, "data", "school.db")
);
const STUDENT_SUBJECT_METADATA = new Set([
  "admission_no",
  "surname",
  "m_name",
  "l_name",
  "class",
  "url",
]);
// --- 1. DATABASE INIT & SEEDING ---
db.serialize(() => {
  // A. RESULTS & EXAMS
  db.run(
    `CREATE TABLE IF NOT EXISTS results (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      admission_no TEXT,
      surname TEXT,
      class TEXT,
      subject TEXT,
      score REAL,
      total INTEGER,
      weighted_score INTEGER,
      student_name TEXT,
      answer_details TEXT,
      paper_term TEXT,
      paper_id TEXT,
      paper_filename TEXT,
      integrity_signature TEXT,
      timestamp DATETIME DEFAULT CURRENT_TIMESTAMP
    )`
  );
  db.run(
    `CREATE TABLE IF NOT EXISTS completed_exams (
      admission_no TEXT,
      subject TEXT,
      class TEXT NOT NULL,
      paper_id TEXT,
      UNIQUE(admission_no, subject COLLATE NOCASE, class, paper_id)
    )`
  );
  db.run(
    `CREATE TABLE IF NOT EXISTS active_exams (subject TEXT, class TEXT, is_active INTEGER, PRIMARY KEY (subject, class))`
  );
  db.run(`CREATE TABLE IF NOT EXISTS exam_papers (
    paper_id TEXT PRIMARY KEY,
    academic_session TEXT NOT NULL,
    term TEXT NOT NULL,
    class TEXT NOT NULL,
    subject TEXT NOT NULL COLLATE NOCASE,
    duration_minutes INTEGER NOT NULL,
    questions_json TEXT NOT NULL,
    source_filename TEXT,
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    UNIQUE(academic_session, term, class, subject COLLATE NOCASE)
  )`);
  db.run(
    `CREATE TABLE IF NOT EXISTS students (admission_no TEXT PRIMARY KEY, class TEXT, surname TEXT, subjects TEXT)`
  );
  db.run(`CREATE TABLE IF NOT EXISTS subject_catalog (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL CHECK(length(trim(name)) BETWEEN 1 AND 80),
    level_category TEXT NOT NULL CHECK(level_category IN ('JSS', 'SSS')),
    unit_weight INTEGER,
    UNIQUE(name COLLATE NOCASE, level_category),
    CHECK(unit_weight IS NULL OR unit_weight BETWEEN 1 AND 6)
  )`);
  db.run(`CREATE TABLE IF NOT EXISTS subject_catalog_migrations (
    id INTEGER PRIMARY KEY CHECK(id = 1),
    migrated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
  )`);
  db.run(`CREATE TABLE IF NOT EXISTS exam_attempts (
    admission_no TEXT NOT NULL,
    class TEXT NOT NULL,
    subject TEXT NOT NULL COLLATE NOCASE,
    started_at INTEGER NOT NULL,
    duration_ms INTEGER NOT NULL,
    answers TEXT NOT NULL DEFAULT '{}',
    flags TEXT NOT NULL DEFAULT '[]',
    current_index INTEGER NOT NULL DEFAULT 0,
    updated_at INTEGER NOT NULL,
    paper_snapshot TEXT,
    paper_filename TEXT,
    paper_term TEXT,
    paper_id TEXT,
    PRIMARY KEY (admission_no, class, subject)
  )`);
  db.run(`CREATE TABLE IF NOT EXISTS application_secrets (
    name TEXT PRIMARY KEY,
    value TEXT NOT NULL
  )`);

  // B. STAFF AUTH (NEW)
  db.run(`CREATE TABLE IF NOT EXISTS staff (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    staffId TEXT UNIQUE,
    surname TEXT,
    password TEXT,
    role TEXT,
    username TEXT,
    full_name TEXT,
    is_active INTEGER NOT NULL DEFAULT 1,
    created_at TEXT,
    last_login TEXT,
    password_case_insensitive INTEGER NOT NULL DEFAULT 1,
    auth_version INTEGER NOT NULL DEFAULT 0
  )`);
  db.run(`CREATE TABLE IF NOT EXISTS staff_activity (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    actor_staff_id INTEGER,
    target_staff_id INTEGER,
    action TEXT NOT NULL,
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
  )`);

  // C. ACTIVE SESSIONS (NEW - PERSISTENT)
  db.run(`CREATE TABLE IF NOT EXISTS active_sessions (
    admission_no TEXT PRIMARY KEY,
    surname TEXT,
    subject TEXT,
    lastSeen INTEGER
  )`);

  // Staff accounts must be provisioned explicitly. Credentials are never
  // recreated from source-code defaults.

});

function runDb(sql, params = []) {
  return new Promise((resolve, reject) => {
    db.run(sql, params, function (err) {
      if (err) return reject(err);
      resolve(this);
    });
  });
}

function allDb(sql, params = []) {
  return new Promise((resolve, reject) => {
    db.all(sql, params, (err, rows) => {
      if (err) return reject(err);
      resolve(rows);
    });
  });
}

function getDb(sql, params = []) {
  return new Promise((resolve, reject) => {
    db.get(sql, params, (err, row) => {
      if (err) return reject(err);
      resolve(row);
    });
  });
}

const LIVE_SESSION_TIMEOUT_MS = 60 * 1000;
const STUDENT_RESCUE_WINDOW_MS = 24 * 60 * 60 * 1000;
const examPapers = new Map();
const EXAM_TERMS = new Map([
  ["first term", "First_term"],
  ["first_term", "First_term"],
  ["second term", "Second_term"],
  ["second_term", "Second_term"],
  ["third term", "Third_term"],
  ["third_term", "Third_term"],
]);
const ACADEMIC_SESSION_START_YEAR = 2025;
const SCORECARD_HEADERS = [
  "Number",
  "Question",
  "Answer Chosen",
  "Correct Answer",
  "Correct or Wrong",
];
const examFinalizations = new Map();

async function getScorecardSigningKey() {
  if (process.env.RESULTS_SIGNING_SECRET) return process.env.RESULTS_SIGNING_SECRET;

  let secret = await getDb(
    `SELECT value FROM application_secrets WHERE name = 'scorecard_hmac_key'`
  );
  if (!secret) {
    await runDb(
      `INSERT OR IGNORE INTO application_secrets (name, value) VALUES (?, ?)`,
      ["scorecard_hmac_key", crypto.randomBytes(32).toString("hex")]
    );
    secret = await getDb(
      `SELECT value FROM application_secrets WHERE name = 'scorecard_hmac_key'`
    );
  }
  if (!secret?.value) throw new Error("The scorecard signing key is unavailable.");
  return secret.value;
}

function scorecardSigningPayload(metadata, answerRows) {
  return JSON.stringify({
    version: "1",
    resultId: String(metadata.resultId),
    admissionNo: String(metadata.admissionNo),
    studentName: String(metadata.studentName),
    studentClass: String(metadata.studentClass),
    term: String(metadata.term),
    subject: String(metadata.subject),
    paperFilename: String(metadata.paperFilename),
    submittedAt: String(metadata.submittedAt),
    rawScore: String(metadata.rawScore),
    totalQuestions: String(metadata.totalQuestions),
    weightedScore: String(metadata.weightedScore),
    answers: answerRows.map((row) => SCORECARD_HEADERS.map((_, index) => String(row[index] ?? ""))),
  });
}

async function signScorecard(metadata, answerRows) {
  const key = await getScorecardSigningKey();
  return crypto
    .createHmac("sha256", key)
    .update(scorecardSigningPayload(metadata, answerRows), "utf8")
    .digest("hex");
}

function scorecardSignaturesMatch(supplied, expected) {
  if (typeof supplied !== "string" ||
      typeof expected !== "string" ||
      !/^[a-f0-9]{64}$/i.test(supplied) ||
      !/^[a-f0-9]{64}$/i.test(expected)) {
    return false;
  }
  return crypto.timingSafeEqual(
    Buffer.from(supplied, "hex"),
    Buffer.from(expected, "hex")
  );
}

function answerIndexForValue(value) {
  if (typeof value === "number") {
    return Number.isSafeInteger(value) ? value : null;
  }
  if (typeof value === "string" && /^(0|[1-9]\d*)$/.test(value)) {
    const parsed = Number(value);
    return Number.isSafeInteger(parsed) ? parsed : null;
  }
  return null;
}

function scorecardAnswerRows(questions, savedAnswers) {
  return questions.map((question, index) => {
    const rawAnswer = savedAnswers[index];
    const selectedIndex = answerIndexForValue(rawAnswer);
    const hasAnswer = selectedIndex !== null &&
      selectedIndex >= 0 &&
      selectedIndex < question.options.length;
    const correctIndex = Number(question.correct);
    const correctAnswer = Number.isSafeInteger(correctIndex) &&
      correctIndex >= 0 &&
      correctIndex < question.options.length
      ? `${String.fromCharCode(65 + correctIndex)}. ${String(question.options[correctIndex])}`
      : "Correct answer unavailable";

    return [
      String(index + 1),
      String(question.text || ""),
      hasAnswer
        ? `${String.fromCharCode(65 + selectedIndex)}. ${String(question.options[selectedIndex])}`
        : "No answer",
      correctAnswer,
      hasAnswer
        ? selectedIndex === correctIndex ? "Correct" : "Wrong"
        : "Unanswered",
    ];
  });
}

function finalizeExamAttempt(admissionNo, studentClass, subject) {
  const key = `${admissionNo}\u0000${studentClass}\u0000${subject.toLocaleLowerCase()}`;
  if (examFinalizations.has(key)) return examFinalizations.get(key);

  const finalization = finalizeExamAttemptOnce(admissionNo, studentClass, subject)
    .finally(() => examFinalizations.delete(key));
  examFinalizations.set(key, finalization);
  return finalization;
}

async function finalizeExamAttemptOnce(admissionNo, studentClass, subject) {
  await runDb("BEGIN IMMEDIATE");
  try {
    const attempt = await getDb(
      `SELECT answers, paper_snapshot, paper_filename, paper_term, paper_id FROM exam_attempts
       WHERE admission_no = ? AND class = ? AND subject = ? COLLATE NOCASE`,
      [admissionNo, studentClass, subject]
    );
    if (!attempt) {
      await runDb("COMMIT");
      return null;
    }

    const existingCompletion = await getDb(
      `SELECT 1 FROM completed_exams
       WHERE admission_no = ? AND subject = ? COLLATE NOCASE AND class = ?
         AND (paper_id = ? OR paper_id IS NULL)`,
      [admissionNo, subject, studentClass, attempt.paper_id]
    );
    if (existingCompletion) {
      await runDb(
        `DELETE FROM exam_attempts
         WHERE admission_no = ? AND class = ? AND subject = ? COLLATE NOCASE`,
        [admissionNo, studentClass, subject]
      );
      await runDb(
        `UPDATE active_sessions SET status = 'completed', lastSeen = ?
         WHERE admission_no = ? AND subject = ? COLLATE NOCASE`,
        [Date.now(), admissionNo, subject]
      );
      await runDb("COMMIT");
      return { alreadyCompleted: true };
    }

    const hasPaperSnapshot = Boolean(attempt.paper_snapshot && attempt.paper_filename);
    let paperQuestions;
    let paperFilename = attempt.paper_filename || "";
    let paperTerm = attempt.paper_term || "";
    if (attempt.paper_snapshot) {
      try {
        const snapshot = JSON.parse(attempt.paper_snapshot);
        if (Array.isArray(snapshot.questions) && snapshot.questions.length) {
          paperQuestions = snapshot.questions;
        } else {
          throw new Error("The stored exam paper snapshot has no questions.");
        }
      } catch (error) {
        throw new Error(`The exam paper snapshot for ${admissionNo} ${subject} is invalid: ${error.message}`);
      }
    } else {
      const fallbackPaper = loadExamPaper(studentClass, subject);
      paperQuestions = fallbackPaper.examData.questions;
    }
    if (hasPaperSnapshot && !paperTerm) {
      paperTerm = examTermFromFilename(paperFilename);
    }

    let savedAnswers;
    try {
      savedAnswers = JSON.parse(attempt.answers || "{}");
    } catch (error) {
      throw new Error(`Saved answers for ${admissionNo} ${subject} are invalid JSON: ${error.message}`);
    }
    if (!savedAnswers || typeof savedAnswers !== "object" || Array.isArray(savedAnswers)) {
      throw new Error(`Saved answers for ${admissionNo} ${subject} are not an answer map.`);
    }

    let rawScore = 0;
    paperQuestions.forEach((question, index) => {
      const selectedIndex = answerIndexForValue(savedAnswers[index]);
      if (selectedIndex !== null &&
          selectedIndex >= 0 &&
          selectedIndex < question.options.length &&
          selectedIndex === Number(question.correct)) {
        rawScore++;
      }
    });
    const weightedScore = Math.round((rawScore / paperQuestions.length) * 30);
    const student = await getDb(
      `SELECT * FROM students WHERE admission_no = ?`,
      [admissionNo]
    );
    const session = await getDb(
      `SELECT surname FROM active_sessions WHERE admission_no = ?`,
      [admissionNo]
    );

    await runDb(
      `INSERT OR IGNORE INTO completed_exams (admission_no, subject, class, paper_id)
       VALUES (?, ?, ?, ?)`,
      [admissionNo, subject, studentClass, attempt.paper_id]
    );
    const completion = await getDb(
      `SELECT 1 FROM completed_exams
       WHERE admission_no = ? AND subject = ? COLLATE NOCASE AND class = ?
         AND (paper_id = ? OR paper_id IS NULL)`,
      [admissionNo, subject, studentClass, attempt.paper_id]
    );
    if (!completion) throw new Error("The completion record could not be verified.");

    const existingResult = await getDb(
      `SELECT id FROM results
       WHERE admission_no = ? AND subject = ? COLLATE NOCASE AND class = ?
         AND (? IS NULL AND paper_id IS NULL OR paper_id = ?)`,
      [admissionNo, subject, studentClass, attempt.paper_id, attempt.paper_id]
    );
    const studentName = [
      student?.surname,
      student?.m_name,
      student?.l_name,
    ].filter(Boolean).join(" ") || student?.name || session?.surname || "Student";
    const answerRows = scorecardAnswerRows(paperQuestions, savedAnswers);
    const answerDetails = hasPaperSnapshot ? JSON.stringify({
      version: 1,
      answers: answerRows,
      rawScore,
      totalQuestions: paperQuestions.length,
      weightedScore,
      paperFilename,
      paperTerm,
    }) : null;

    let resultId = existingResult?.id;
    if (!resultId) {
      const insertedResult = await runDb(
        `INSERT INTO results
         (admission_no, surname, class, subject, score, total, weighted_score,
          student_name, answer_details, paper_term, paper_id, paper_filename, integrity_signature)
         VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, NULL)`,
        [
          admissionNo,
          student?.surname || session?.surname || "Student",
          studentClass,
          subject,
          rawScore,
          paperQuestions.length,
          weightedScore,
          studentName,
          answerDetails,
          paperTerm,
          attempt.paper_id,
          paperFilename,
        ]
      );
      resultId = insertedResult.lastID;
    } else {
      await runDb(
        `UPDATE results
         SET surname = ?, score = ?, total = ?, weighted_score = ?, student_name = ?,
             answer_details = ?, paper_term = ?, paper_id = ?, paper_filename = ?,
             integrity_signature = NULL
         WHERE id = ?`,
        [
          student?.surname || session?.surname || "Student",
          rawScore,
          paperQuestions.length,
          weightedScore,
          studentName,
          answerDetails,
          paperTerm,
          attempt.paper_id,
          paperFilename,
          resultId,
        ]
      );
    }

    const resultRecord = await getDb(
      `SELECT timestamp FROM results WHERE id = ?`,
      [resultId]
    );
    if (!resultRecord?.timestamp) throw new Error("The saved result timestamp could not be loaded.");
    const signatureMetadata = {
      resultId,
      admissionNo,
      studentName,
      studentClass,
      term: paperTerm,
      subject,
      paperFilename,
      submittedAt: resultRecord.timestamp,
      rawScore,
      totalQuestions: paperQuestions.length,
      weightedScore,
    };
    const integritySignature = hasPaperSnapshot
      ? await signScorecard(signatureMetadata, answerRows)
      : null;
    await runDb(
      `UPDATE results SET integrity_signature = ? WHERE id = ?`,
      [integritySignature, resultId]
    );

    await runDb(
      `DELETE FROM exam_attempts
       WHERE admission_no = ? AND class = ? AND subject = ? COLLATE NOCASE`,
      [admissionNo, studentClass, subject]
    );
    await runDb(
      `UPDATE active_sessions SET status = 'completed', lastSeen = ?
       WHERE admission_no = ? AND subject = ? COLLATE NOCASE`,
      [Date.now(), admissionNo, subject]
    );
    await runDb("COMMIT");
    return { score: weightedScore };
  } catch (error) {
    try {
      await runDb("ROLLBACK");
    } catch (rollbackError) {
      console.error("Expired examination finalization rollback failed:", rollbackError);
    }
    throw error;
  }
}

async function finalizeExpiredExamAttempts() {
  const expiredAttempts = await allDb(
    `SELECT admission_no, class, subject FROM exam_attempts
     WHERE started_at + duration_ms <= ?`,
    [Date.now()]
  );
  for (const attempt of expiredAttempts) {
    try {
      await finalizeExamAttempt(attempt.admission_no, attempt.class, attempt.subject);
    } catch (error) {
      console.error(
        `Automatic examination finalization failed for ${attempt.admission_no} ${attempt.subject}:`,
        error
      );
    }
  }
}

const VALID_CLASSES = new Set(["JSS1", "JSS2", "JSS3", "SSS1", "SSS2", "SSS3"]);

function subjectLevelForClass(studentClass) {
  if (!VALID_CLASSES.has(studentClass)) return null;
  return studentClass.startsWith("JSS") ? "JSS" : "SSS";
}

function subjectNameIsValid(name) {
  return typeof name === "string" &&
    name.length <= 80 &&
    /^[A-Za-z0-9][A-Za-z0-9 .&'()_-]*$/.test(name);
}

function subjectNamesMatch(first, second) {
  return String(first || "").trim().toLocaleLowerCase() ===
    String(second || "").trim().toLocaleLowerCase();
}

function findExamFileName(studentClass, subject) {
  const examsDir = path.join(__dirname, "data", "exams");
  return fs.readdirSync(examsDir).find((fileName) => {
    if (path.extname(fileName).toLocaleLowerCase() !== ".json") return false;
    const parts = path.basename(fileName).replace(/\.json$/i, "").split("_");
    const classIndex = parts.findIndex((part) => part.toLocaleUpperCase() === studentClass.toLocaleUpperCase());
    if (classIndex < 0) return false;
    return subjectNamesMatch(parts.slice(classIndex + 1).join(" "), subject);
  });
}

function getCurrentAcademicSession() {
  const year = new Date().getFullYear();
  return `${year}/${year + 1}`;
}

function getAcademicSessions() {
  const currentYear = Math.max(ACADEMIC_SESSION_START_YEAR, new Date().getFullYear());
  return Array.from(
    { length: currentYear - ACADEMIC_SESSION_START_YEAR + 1 },
    (_, index) => {
      const year = ACADEMIC_SESSION_START_YEAR + index;
      return `${year}/${year + 1}`;
    }
  );
}

function normalizeAcademicSession(value) {
  const academicSession = typeof value === "string" ? value.trim() : "";
  if (!getAcademicSessions().includes(academicSession)) {
    throw new Error("Choose a valid academic session.");
  }
  return academicSession;
}

function examPaperKey(term, studentClass, subject, academicSession = getCurrentAcademicSession()) {
  return `${academicSession}\u0000${term}\u0000${studentClass}\u0000${subject.toLocaleLowerCase()}`;
}

function findCachedExamPaper(studentClass, subject, term, paperId) {
  if (paperId) {
    for (const paper of examPapers.values()) {
      if (paper.paperId === paperId) return paper;
    }
    return null;
  }
  if (term) {
    const normalizedTerm = EXAM_TERMS.get(String(term).trim().toLocaleLowerCase()) ||
      String(term).trim();
    return examPapers.get(examPaperKey(normalizedTerm, studentClass, subject)) || null;
  }
  for (const paper of examPapers.values()) {
    if (paper.class === studentClass && subjectNamesMatch(paper.subject, subject)) return paper;
  }
  return null;
}

function loadExamPaper(studentClass, subject, term, paperId) {
  const cachedPaper = findCachedExamPaper(studentClass, subject, term, paperId);
  if (cachedPaper) {
    return {
      fileName: cachedPaper.sourceFilename || `${cachedPaper.term}_${cachedPaper.class}_${cachedPaper.subject}.json`,
      examData: {
        paperId: cachedPaper.paperId,
        term: cachedPaper.term,
        class: cachedPaper.class,
        subject: cachedPaper.subject,
        duration: cachedPaper.durationMinutes,
        questions: cachedPaper.questions,
      },
      durationMinutes: cachedPaper.durationMinutes,
    };
  }

  const fileName = findExamFileName(studentClass, subject);
  if (!fileName) throw new Error(`Exam file not found for ${subject} in ${studentClass}.`);

  const filePath = path.join(__dirname, "data", "exams", fileName);
  const examData = JSON.parse(fs.readFileSync(filePath, "utf8"));
  if (!Array.isArray(examData.questions)) {
    throw new Error(`Exam file ${fileName} does not contain a valid questions list.`);
  }
  const durationMinutes = Number(examData.duration || 40);
  if (!Number.isFinite(durationMinutes) || durationMinutes <= 0) {
    throw new Error(`Exam file ${fileName} has an invalid duration.`);
  }
  return { fileName, examData, durationMinutes };
}

function examTermFromFilename(fileName) {
  const basename = path.basename(fileName, path.extname(fileName));
  const parts = basename.split("_");
  const classIndex = parts.findIndex((part) => /^([JS]SS)[1-3]$/i.test(part));
  if (classIndex < 1) return "";
  const prefix = parts.slice(0, classIndex).join(" ").replace(/_/g, " ").trim().toLocaleLowerCase();
  return EXAM_TERMS.get(prefix.replace(/\s+/g, " ")) || "";
}

function createPaperSnapshot(paper) {
  return JSON.stringify({
    questions: paper.examData.questions.map((question) => ({
      questionId: question.questionId || crypto.randomUUID(),
      text: String(question.text || ""),
      options: Array.isArray(question.options) ? question.options.map(String) : [],
      correct: Number(question.correct),
      image: question.image || "",
    })),
  });
}

function normalizeExamQuestions(questions, existingQuestions = []) {
  const questionIds = new Set();
  return questions.map((question, index) => {
    const text = typeof question?.text === "string" ? question.text.trim() : "";
    const options = Array.isArray(question?.options)
      ? question.options.map((option) => typeof option === "string" ? option.trim() : "")
      : [];
    const correct = Number(question?.correct);
    if (!text || options.length !== 4 || options.some((option) => !option) ||
        !Number.isSafeInteger(correct) || correct < 0 || correct > 3) {
      throw new Error(`Question ${index + 1} needs text, four options, and a correct answer from 0 to 3.`);
    }
    const suppliedId = typeof question.questionId === "string" ? question.questionId : "";
    const validId = /^[0-9a-f]{8}-[0-9a-f]{4}-[1-8][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i;
    let questionId = validId.test(suppliedId)
      ? suppliedId
      : existingQuestions[index]?.questionId || crypto.randomUUID();
    if (!validId.test(questionId) || questionIds.has(questionId)) {
      questionId = crypto.randomUUID();
    }
    if (questionIds.has(questionId)) {
      throw new Error(`Question ${index + 1} duplicates another question ID.`);
    }
    questionIds.add(questionId);
    return {
      questionId,
      text,
      options,
      correct,
      image: typeof question.image === "string" ? question.image.trim() : "",
    };
  });
}

async function saveExamPaper({
  paperId,
  academicSession,
  term,
  studentClass,
  subject,
  duration,
  questions,
}) {
  const normalizedAcademicSession = normalizeAcademicSession(academicSession || getCurrentAcademicSession());
  const normalizedTerm = EXAM_TERMS.get(String(term).trim().toLocaleLowerCase());
  if (!normalizedTerm) throw new Error("Choose First Term, Second Term, or Third Term.");
  if (!subjectLevelForClass(studentClass) || !subjectNameIsValid(subject)) {
    throw new Error("Choose a valid class and subject.");
  }
  if (!Number.isSafeInteger(duration) || duration < 1 || duration > 300) {
    throw new Error("Exam duration must be a whole number between 1 and 300 minutes.");
  }
  if (!Array.isArray(questions) || !questions.length || questions.length > 500) {
    throw new Error("An exam must contain between 1 and 500 questions.");
  }

  await runDb("BEGIN IMMEDIATE");
  let paperUniqueId;
  let normalizedQuestions;
  const sourceFilename = `${normalizedAcademicSession.replace("/", "-")}_${normalizedTerm}_${studentClass}_${subject.trim().replace(/\s+/g, "_")}.json`;
  try {
    const existing = paperId
      ? await getDb(
          `SELECT paper_id, questions_json FROM exam_papers WHERE paper_id = ?`,
          [paperId]
        )
      : await getDb(
          `SELECT paper_id, questions_json FROM exam_papers
           WHERE academic_session = ? AND term = ? AND class = ? AND subject = ? COLLATE NOCASE`,
          [normalizedAcademicSession, normalizedTerm, studentClass, subject.trim()]
        );
    if (paperId && !existing) {
      throw new Error("The paper being edited no longer exists. Reload the Exam Library.");
    }
    if (existing) {
      const conflictingPaper = await getDb(
        `SELECT paper_id FROM exam_papers
         WHERE academic_session = ? AND term = ? AND class = ? AND subject = ? COLLATE NOCASE
           AND paper_id != ?`,
        [normalizedAcademicSession, normalizedTerm, studentClass, subject.trim(), existing.paper_id]
      );
      if (conflictingPaper) {
        throw new Error("A paper already exists for this session, term, class, and subject.");
      }
    }
    const existingQuestions = existing ? JSON.parse(existing.questions_json) : [];
    normalizedQuestions = normalizeExamQuestions(questions, existingQuestions);
    paperUniqueId = existing?.paper_id || crypto.randomUUID();
    const otherPapers = await allDb(
      `SELECT questions_json FROM exam_papers WHERE paper_id != ?`,
      [paperUniqueId]
    );
    const questionIdsInOtherPapers = new Set();
    for (const otherPaper of otherPapers) {
      const otherQuestions = JSON.parse(otherPaper.questions_json);
      if (Array.isArray(otherQuestions)) {
        otherQuestions.forEach((question) => {
          if (question.questionId) questionIdsInOtherPapers.add(question.questionId);
        });
      }
    }
    const duplicateQuestionId = normalizedQuestions.find((question) =>
      questionIdsInOtherPapers.has(question.questionId)
    );
    if (duplicateQuestionId) {
      throw new Error("A question ID is already used by another paper. Download a fresh JSON template to create unique question IDs.");
    }
    if (paperId) {
      await runDb(
        `UPDATE exam_papers
         SET academic_session = ?, term = ?, class = ?, subject = ?,
             duration_minutes = ?, questions_json = ?, source_filename = ?,
             updated_at = CURRENT_TIMESTAMP
         WHERE paper_id = ?`,
        [
          normalizedAcademicSession,
          normalizedTerm,
          studentClass,
          subject.trim(),
          duration,
          JSON.stringify(normalizedQuestions),
          sourceFilename,
          paperId,
        ]
      );
    } else {
      await runDb(
        `INSERT INTO exam_papers
         (paper_id, academic_session, term, class, subject, duration_minutes, questions_json, source_filename, created_at, updated_at)
         VALUES (?, ?, ?, ?, ?, ?, ?, ?, CURRENT_TIMESTAMP, CURRENT_TIMESTAMP)
         ON CONFLICT(academic_session, term, class, subject) DO UPDATE SET
           duration_minutes = excluded.duration_minutes,
           questions_json = excluded.questions_json,
           source_filename = excluded.source_filename,
           updated_at = CURRENT_TIMESTAMP`,
        [
          paperUniqueId,
          normalizedAcademicSession,
          normalizedTerm,
          studentClass,
          subject.trim(),
          duration,
          JSON.stringify(normalizedQuestions),
          sourceFilename,
        ]
      );
    }
    await runDb("COMMIT");
  } catch (error) {
    try {
      await runDb("ROLLBACK");
    } catch (rollbackError) {
      console.error("Exam paper save rollback failed:", rollbackError);
    }
    throw error;
  }

  const paper = {
    paperId: paperUniqueId,
    academicSession: normalizedAcademicSession,
    term: normalizedTerm,
    class: studentClass,
    subject: subject.trim(),
    durationMinutes: duration,
    questions: normalizedQuestions,
    sourceFilename,
  };
  for (const [key, cachedPaper] of examPapers) {
    if (cachedPaper.paperId === paperUniqueId) examPapers.delete(key);
  }
  examPapers.set(examPaperKey(normalizedTerm, studentClass, subject, normalizedAcademicSession), paper);
  return paper;
}

function ensureSubjectForClass(studentClass, subject, callback) {
  const level = subjectLevelForClass(studentClass);
  if (!level || !subjectNameIsValid(subject)) return callback(null, false);

  db.get(
    `SELECT 1 FROM subject_catalog WHERE name = ? COLLATE NOCASE AND level_category = ?`,
    [subject.trim(), level],
    (err, row) => callback(err, Boolean(row))
  );
}

async function ensureStaffSchema() {
  const columns = await allDb("PRAGMA table_info(staff)");
  const existing = new Set(columns.map((column) => column.name));
  const additions = [
    ["username", "TEXT"],
    ["full_name", "TEXT"],
    ["is_active", "INTEGER NOT NULL DEFAULT 1"],
    ["created_at", "TEXT"],
    ["last_login", "TEXT"],
    ["password_case_insensitive", "INTEGER NOT NULL DEFAULT 1"],
    ["auth_version", "INTEGER NOT NULL DEFAULT 0"],
  ];

  await runDb("BEGIN IMMEDIATE");
  try {
    for (const [name, definition] of additions) {
      if (!existing.has(name)) {
        await runDb(`ALTER TABLE staff ADD COLUMN ${name} ${definition}`);
      }
    }
    await runDb(`
      UPDATE staff
      SET username = COALESCE(NULLIF(username, ''), staffId),
          full_name = COALESCE(NULLIF(full_name, ''), surname),
          created_at = COALESCE(created_at, CURRENT_TIMESTAMP)
    `);
    await runDb("CREATE UNIQUE INDEX IF NOT EXISTS staff_username_unique ON staff(username COLLATE NOCASE)");
    await runDb(`CREATE TABLE IF NOT EXISTS staff_activity (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      actor_staff_id INTEGER,
      target_staff_id INTEGER,
      action TEXT NOT NULL,
      created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
    )`);
    await runDb("COMMIT");
  } catch (error) {
    try {
      await runDb("ROLLBACK");
    } catch (rollbackError) {
      console.error("Staff schema rollback failed:", rollbackError);
    }
    throw error;
  }
}

async function ensureSubjectSchema() {
  await runDb("BEGIN IMMEDIATE");
  try {
    const migration = await allDb(
      `SELECT id FROM subject_catalog_migrations WHERE id = 1`
    );
    if (migration.length === 0) {
      const legacyTable = await allDb(
        `SELECT name FROM sqlite_master WHERE type = 'table' AND name = 'subjects'`
      );
      const subjectLevels = new Map();
      const rememberSubject = (rawName, studentClass) => {
        const name = String(rawName || "").trim();
        const level = subjectLevelForClass(String(studentClass || "").toUpperCase());
        if (!name || !level) return;
        const key = name.toLocaleLowerCase();
        if (!subjectLevels.has(key)) subjectLevels.set(key, { name, levels: new Set() });
        subjectLevels.get(key).levels.add(level);
      };

      if (legacyTable.length) {
        const columns = await allDb("PRAGMA table_info(subjects)");
        if (columns.some((column) => column.name === "name")) {
          const legacySubjects = await allDb("SELECT name FROM subjects");
          legacySubjects.forEach((row) => {
            const name = String(row.name || "").trim();
            if (name && !subjectLevels.has(name.toLocaleLowerCase())) {
              subjectLevels.set(name.toLocaleLowerCase(), { name, levels: new Set() });
            }
          });
        }
      }

      const students = await allDb("SELECT class, subjects FROM students");
      students.forEach((student) => {
        let offeredSubjects;
        try {
          offeredSubjects = JSON.parse(student.subjects || "[]");
        } catch (error) {
          throw new Error(`Could not migrate malformed subject assignments: ${error.message}`);
        }
        if (!Array.isArray(offeredSubjects)) {
          throw new Error("Could not migrate a student subject assignment that is not a list.");
        }
        offeredSubjects.forEach((name) => rememberSubject(name, student.class));
      });

      const workbookFiles = fs.readdirSync(__dirname).filter((fileName) =>
        /^(JSS|SSS)[1-3]\.xlsx$/i.test(fileName)
      );
      for (const fileName of workbookFiles) {
        const match = fileName.match(/^(JSS|SSS)([1-3])\.xlsx$/i);
        const studentClass = `${match[1].toUpperCase()}${match[2]}`;
        const workbook = XLSX.readFile(path.join(__dirname, fileName));
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        if (!firstSheet) continue;
        const headers = XLSX.utils.sheet_to_json(firstSheet, { header: 1 })[0] || [];
        headers
          .filter((header) => !STUDENT_SUBJECT_METADATA.has(String(header).trim().toLowerCase()))
          .forEach((name) => rememberSubject(name, studentClass));
      }

      const examAssignments = await allDb(
        `SELECT class, subject FROM active_exams UNION SELECT class, subject FROM results`
      );
      examAssignments.forEach((row) => rememberSubject(row.subject, row.class));

      const examsDirectory = path.join(__dirname, "data", "exams");
      if (fs.existsSync(examsDirectory)) {
        for (const fileName of fs.readdirSync(examsDirectory)) {
          const match = fileName.match(/(?:^|_)(JSS|SSS)[ _]?([1-3])(?:_|$)/i);
          if (!match) continue;
          const className = `${match[1].toUpperCase()}${match[2]}`;
          const subjectName = fileName
            .slice(match.index + match[0].length)
            .replace(/\.json$/i, "")
            .replace(/_/g, " ")
            .trim();
          rememberSubject(subjectName, className);
        }
      }

      for (const { name, levels } of subjectLevels.values()) {
        for (const level of levels) {
          await runDb(
            `INSERT OR IGNORE INTO subject_catalog (name, level_category, unit_weight)
             VALUES (?, ?, ?)`,
            [name, level, level === "SSS" ? 1 : null]
          );
        }
      }
      await runDb(
        `INSERT INTO subject_catalog_migrations (id) VALUES (1)`
      );
    }
    await runDb("COMMIT");
  } catch (error) {
    try {
      await runDb("ROLLBACK");
    } catch (rollbackError) {
      console.error("Subject catalog migration rollback failed:", rollbackError);
    }
    throw error;
  }
}

async function ensureCompletedExamsSchema() {
  const columns = await allDb("PRAGMA table_info(completed_exams)");
  if (columns.some((column) => column.name === "class")) return;

  await runDb("BEGIN IMMEDIATE");
  try {
    await runDb("ALTER TABLE completed_exams RENAME TO completed_exams_legacy");
    await runDb(`CREATE TABLE completed_exams (
      admission_no TEXT,
      subject TEXT,
      class TEXT NOT NULL,
      paper_id TEXT,
      UNIQUE(admission_no, subject COLLATE NOCASE, class, paper_id)
    )`);
    await runDb(`
      INSERT OR IGNORE INTO completed_exams (admission_no, subject, class)
      SELECT legacy.admission_no,
             legacy.subject,
             COALESCE(
               (SELECT results.class FROM results
                WHERE results.admission_no = legacy.admission_no
                  AND results.subject = legacy.subject COLLATE NOCASE
                ORDER BY results.id DESC LIMIT 1),
               students.class,
               ''
             )
      FROM completed_exams_legacy AS legacy
      LEFT JOIN students ON students.admission_no = legacy.admission_no
    `);
    await runDb("DROP TABLE completed_exams_legacy");
    await runDb("COMMIT");
  } catch (error) {
    try {
      await runDb("ROLLBACK");
    } catch (rollbackError) {
      console.error("Completed exam schema rollback failed:", rollbackError);
    }
    throw error;
  }
}

async function ensureActiveSessionsSchema() {
  const columns = await allDb("PRAGMA table_info(active_sessions)");
  const existing = new Set(columns.map((column) => column.name));
  await runDb("BEGIN IMMEDIATE");
  try {
    if (!existing.has("class")) {
      await runDb("ALTER TABLE active_sessions ADD COLUMN class TEXT");
    }
    if (!existing.has("status")) {
      await runDb("ALTER TABLE active_sessions ADD COLUMN status TEXT NOT NULL DEFAULT 'active'");
    }
    await runDb(`
      UPDATE active_sessions
      SET status = 'completed'
      WHERE EXISTS (
        SELECT 1 FROM completed_exams
        WHERE completed_exams.admission_no = active_sessions.admission_no
          AND completed_exams.subject = active_sessions.subject COLLATE NOCASE
          AND completed_exams.class = active_sessions.class
      )
    `);
    await runDb("COMMIT");
  } catch (error) {
    try {
      await runDb("ROLLBACK");
    } catch (rollbackError) {
      console.error("Active session schema rollback failed:", rollbackError);
    }
    throw error;
  }
}

async function ensureAssessmentEvidenceSchema() {
  const resultColumns = new Set(
    (await allDb("PRAGMA table_info(results)")).map((column) => column.name)
  );
  const attemptColumns = new Set(
    (await allDb("PRAGMA table_info(exam_attempts)")).map((column) => column.name)
  );
  const additions = [
    ["results", resultColumns, "student_name", "TEXT"],
    ["results", resultColumns, "answer_details", "TEXT"],
    ["results", resultColumns, "paper_term", "TEXT"],
    ["results", resultColumns, "paper_id", "TEXT"],
    ["results", resultColumns, "paper_filename", "TEXT"],
    ["results", resultColumns, "integrity_signature", "TEXT"],
    ["exam_attempts", attemptColumns, "paper_snapshot", "TEXT"],
    ["exam_attempts", attemptColumns, "paper_filename", "TEXT"],
    ["exam_attempts", attemptColumns, "paper_term", "TEXT"],
    ["exam_attempts", attemptColumns, "paper_id", "TEXT"],
  ];

  await runDb("BEGIN IMMEDIATE");
  try {
    for (const [table, existing, column, definition] of additions) {
      if (!existing.has(column)) {
        await runDb(`ALTER TABLE ${table} ADD COLUMN ${column} ${definition}`);
      }
    }
    await runDb("COMMIT");
  } catch (error) {
    try {
      await runDb("ROLLBACK");
    } catch (rollbackError) {
      console.error("Assessment evidence schema rollback failed:", rollbackError);
    }
    throw error;
  }
}

async function ensureExamPapersSchema() {
  const paperColumns = new Set(
    (await allDb("PRAGMA table_info(exam_papers)")).map((column) => column.name)
  );
  const paperSchema = await getDb(
    `SELECT sql FROM sqlite_master WHERE type = 'table' AND name = 'exam_papers'`
  );
  const hasLegacyUniqueKey =
    /\bUNIQUE\s*\(\s*term\s*,\s*class\s*,\s*subject\b/i.test(paperSchema?.sql || "");
  if (!paperColumns.has("academic_session") || hasLegacyUniqueKey) {
    const currentSession = getCurrentAcademicSession();
    const currentYear = new Date().getFullYear();
    const sessionExpression = paperColumns.has("academic_session")
      ? "COALESCE(NULLIF(academic_session, ''), ?)"
      : `CASE
          WHEN CAST(strftime('%Y', created_at) AS INTEGER) BETWEEN ? AND ?
            THEN CAST(strftime('%Y', created_at) AS INTEGER) || '/' ||
                 (CAST(strftime('%Y', created_at) AS INTEGER) + 1)
          ELSE ?
        END`;
    const sessionParams = paperColumns.has("academic_session")
      ? [currentSession]
      : [ACADEMIC_SESSION_START_YEAR, currentYear, currentSession];

    await runDb("BEGIN IMMEDIATE");
    try {
      await runDb(`CREATE TABLE exam_papers_session_migration (
        paper_id TEXT PRIMARY KEY,
        academic_session TEXT NOT NULL,
        term TEXT NOT NULL,
        class TEXT NOT NULL,
        subject TEXT NOT NULL COLLATE NOCASE,
        duration_minutes INTEGER NOT NULL,
        questions_json TEXT NOT NULL,
        source_filename TEXT,
        created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
        updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
        UNIQUE(academic_session, term, class, subject COLLATE NOCASE)
      )`);
      await runDb(
        `INSERT INTO exam_papers_session_migration
         (paper_id, academic_session, term, class, subject, duration_minutes,
          questions_json, source_filename, created_at, updated_at)
         SELECT paper_id, ${sessionExpression}, term, class, subject, duration_minutes,
                questions_json, source_filename, created_at, updated_at
         FROM exam_papers`,
        sessionParams
      );
      await runDb("DROP TABLE exam_papers");
      await runDb("ALTER TABLE exam_papers_session_migration RENAME TO exam_papers");
      await runDb("COMMIT");
    } catch (error) {
      try {
        await runDb("ROLLBACK");
      } catch (rollbackError) {
        console.error("Academic session migration rollback failed:", rollbackError);
      }
      throw error;
    }
  }

  const files = await fs.promises.readdir(path.join(__dirname, "data", "exams"));
  for (const fileName of files) {
    if (path.extname(fileName).toLocaleLowerCase() !== ".json") continue;
    const basename = path.basename(fileName, ".json");
    const classMatch = basename.match(/(?:^|_)(JSS|SSS)[ _]?([1-3])(?:_|$)/i);
    if (!classMatch) continue;
    const studentClass = `${classMatch[1].toUpperCase()}${classMatch[2]}`;
    const term = examTermFromFilename(fileName);
    const classEnd = classMatch.index + classMatch[0].length;
    const subject = basename.slice(classEnd).replace(/_/g, " ").trim();
    if (!term || !subject) continue;

    const exists = await getDb(
      `SELECT 1 FROM exam_papers
       WHERE term = ? AND class = ? AND subject = ? COLLATE NOCASE`,
      [term, studentClass, subject]
    );
    if (exists) continue;

    try {
      const examData = JSON.parse(
        await fs.promises.readFile(path.join(__dirname, "data", "exams", fileName), "utf8")
      );
      await saveExamPaper({
        term,
        studentClass,
        subject,
        duration: Number(examData.duration || 40),
        questions: examData.questions,
      });
    } catch (error) {
      console.error(`Legacy exam paper ${fileName} was not imported into the database:`, error);
    }
  }

  const papers = await allDb(
    `SELECT paper_id, academic_session, term, class, subject, duration_minutes, questions_json, source_filename
     FROM exam_papers`
  );
  examPapers.clear();
  for (const row of papers) {
    let questions;
    try {
      questions = JSON.parse(row.questions_json);
    } catch (error) {
      throw new Error(`Exam paper ${row.paper_id} contains invalid question JSON: ${error.message}`);
    }
    if (!Array.isArray(questions) || !questions.length) {
      throw new Error(`Exam paper ${row.paper_id} does not contain any questions.`);
    }
    examPapers.set(examPaperKey(row.term, row.class, row.subject, row.academic_session), {
      paperId: row.paper_id,
      academicSession: row.academic_session,
      term: row.term,
      class: row.class,
      subject: row.subject,
      durationMinutes: row.duration_minutes,
      questions,
      sourceFilename: row.source_filename,
    });
  }

  const activeColumns = new Set(
    (await allDb("PRAGMA table_info(active_exams)")).map((column) => column.name)
  );
  if (!activeColumns.has("paper_id")) {
    await runDb("ALTER TABLE active_exams ADD COLUMN paper_id TEXT");
  }
  await runDb(`
    UPDATE active_exams
    SET paper_id = (
      SELECT paper_id FROM exam_papers
      WHERE exam_papers.class = active_exams.class
        AND exam_papers.subject = active_exams.subject COLLATE NOCASE
      ORDER BY CASE term
        WHEN 'First_term' THEN 1 WHEN 'Second_term' THEN 2 WHEN 'Third_term' THEN 3 ELSE 4 END
      LIMIT 1
    )
    WHERE paper_id IS NULL
  `);
}

async function ensureTermAwareExamSchema() {
  const completedSchema = await getDb(
    `SELECT sql FROM sqlite_master WHERE type = 'table' AND name = 'completed_exams'`
  );
  const needsCompletionMigration = !/\bpaper_id\b/i.test(completedSchema?.sql || "");

  await runDb("BEGIN IMMEDIATE");
  try {
    await runDb(`
      UPDATE results
      SET paper_id = (
        SELECT paper_id FROM exam_papers
        WHERE exam_papers.class = results.class
          AND exam_papers.subject = results.subject COLLATE NOCASE
          AND (
            exam_papers.source_filename = results.paper_filename
            OR lower(exam_papers.term) =
               lower(replace(replace(COALESCE(results.paper_term, ''), ' ', '_'), '-', '_'))
          )
        ORDER BY CASE exam_papers.term
          WHEN 'First_term' THEN 1 WHEN 'Second_term' THEN 2 WHEN 'Third_term' THEN 3 ELSE 4 END
        LIMIT 1
      )
      WHERE paper_id IS NULL
    `);
    await runDb(`
      UPDATE exam_attempts
      SET paper_id = (
        SELECT paper_id FROM exam_papers
        WHERE exam_papers.class = exam_attempts.class
          AND exam_papers.subject = exam_attempts.subject COLLATE NOCASE
          AND (
            exam_papers.source_filename = exam_attempts.paper_filename
            OR lower(exam_papers.term) =
               lower(replace(replace(COALESCE(exam_attempts.paper_term, ''), ' ', '_'), '-', '_'))
          )
        ORDER BY CASE exam_papers.term
          WHEN 'First_term' THEN 1 WHEN 'Second_term' THEN 2 WHEN 'Third_term' THEN 3 ELSE 4 END
        LIMIT 1
      )
      WHERE paper_id IS NULL
    `);
    if (needsCompletionMigration) {
      await runDb("ALTER TABLE completed_exams RENAME TO completed_exams_legacy");
      await runDb(`CREATE TABLE completed_exams (
        admission_no TEXT,
        subject TEXT,
        class TEXT NOT NULL,
        paper_id TEXT,
        UNIQUE(admission_no, subject COLLATE NOCASE, class, paper_id)
      )`);
      await runDb(`
        INSERT OR IGNORE INTO completed_exams (admission_no, subject, class, paper_id)
        SELECT legacy.admission_no,
               legacy.subject,
               legacy.class,
               (SELECT results.paper_id FROM results
                WHERE results.admission_no = legacy.admission_no
                  AND results.subject = legacy.subject COLLATE NOCASE
                  AND results.class = legacy.class
                ORDER BY results.id DESC LIMIT 1)
        FROM completed_exams_legacy AS legacy
      `);
      await runDb("DROP TABLE completed_exams_legacy");
    }
    await runDb(`
      UPDATE completed_exams
      SET paper_id = (
        SELECT results.paper_id FROM results
        WHERE results.admission_no = completed_exams.admission_no
          AND results.subject = completed_exams.subject COLLATE NOCASE
          AND results.class = completed_exams.class
          AND results.paper_id IS NOT NULL
        ORDER BY results.id DESC LIMIT 1
      )
      WHERE paper_id IS NULL
    `);
    await runDb("COMMIT");
  } catch (error) {
    try {
      await runDb("ROLLBACK");
    } catch (rollbackError) {
      console.error("Term-aware examination migration rollback failed:", rollbackError);
    }
    throw error;
  }
}

function logStaffActivity(actorId, targetId, action, callback) {
  db.run(
    `INSERT INTO staff_activity (actor_staff_id, target_staff_id, action) VALUES (?, ?, ?)`,
    [actorId, targetId, action],
    callback
  );
}

function protectLastActiveSuperadmin(staffId, nextRole, nextActive, callback) {
  db.get(
    `SELECT role, is_active FROM staff WHERE id = ?`,
    [staffId],
    (staffErr, staff) => {
      if (staffErr) return callback(staffErr);
      if (!staff) return callback(null, "not-found");
      const removesSuperadmin =
        staff.role === "superadmin" &&
        staff.is_active === 1 &&
        (nextRole !== "superadmin" || nextActive !== 1);
      if (!removesSuperadmin) return callback(null, null);

      db.get(
        `SELECT COUNT(*) AS count FROM staff WHERE role = 'superadmin' AND is_active = 1`,
        (countErr, row) => {
          if (countErr) return callback(countErr);
          callback(null, row.count <= 1 ? "last-superadmin" : null);
        }
      );
    }
  );
}

function logStaffChangeResponse(res, actorId, targetId, action, successMessage) {
  logStaffActivity(actorId, targetId, action, (err) => {
    if (err) {
      console.error(`Staff activity log failed for ${action}:`, err);
      return res.status(500).json({
        success: false,
        message: "The account change was saved, but its activity record could not be written.",
        action: "Do not repeat the change. Refresh the staff page and contact support if the account does not appear as expected.",
      });
    }
    res.json({ success: true, message: successMessage });
  });
}
["data/exams", "public/exam_images"].forEach((dir) => {
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
});

// --- 2. CONFIG ---
app.set("view engine", "ejs");
app.use(express.static("public"));
app.use(
  "/vendor/mathjs",
  express.static(path.join(__dirname, "node_modules", "mathjs", "lib", "browser"), {
    index: false,
    fallthrough: false,
  })
);
app.use(express.json({ limit: "50mb" }));
app.use(express.urlencoded({ extended: true, limit: "50mb" }));
const SUPERADMIN_SESSION_MAX_AGE = 10 * 365 * 24 * 60 * 60 * 1000;
app.use(
  session({
    secret: process.env.SESSION_SECRET,
    resave: false,
    saveUninitialized: false,
    cookie: {
      maxAge: 12 * 60 * 60 * 1000,
      httpOnly: true,
      sameSite: "lax",
      secure: false,
    },
  })
);

function setStaffSessionUser(req, staff) {
  if (staff.role === "superadmin") {
    req.session.cookie.maxAge = SUPERADMIN_SESSION_MAX_AGE;
  }
  req.session.teacher = {
    id: staff.id,
    staffId: staff.staffId,
    username: staff.username,
    full_name: staff.full_name,
    surname: staff.surname,
    role: staff.role,
    auth_version: staff.auth_version,
  };
}

function checkStaffAccess(req, res, next, options = {}) {
  if (!req.session.teacher) {
    if (options.page) return res.redirect("/teacher");
    return res.sendStatus(401);
  }

  db.get(
    `SELECT id, staffId, username, full_name, surname, role, is_active, auth_version
     FROM staff WHERE id = ?`,
    [req.session.teacher.id],
    (err, staff) => {
      if (err) {
        console.error("Staff authorization lookup failed:", err);
        return res.status(500).send("Unable to verify staff account.");
      }

      if (
        !staff ||
        staff.is_active !== 1 ||
        staff.auth_version !== req.session.teacher.auth_version
      ) {
        return req.session.destroy(() => {
          if (options.page) return res.redirect("/teacher");
          res.sendStatus(401);
        });
      }

      if (options.superadmin && staff.role !== "superadmin") {
        if (options.page) return res.redirect("/setter");
        return res.sendStatus(403);
      }

      setStaffSessionUser(req, staff);
      next();
    }
  );
}

function requireStaff(req, res, next) {
  checkStaffAccess(req, res, next);
}

function requireStaffPage(req, res, next) {
  checkStaffAccess(req, res, next, { page: true });
}

function requireSuperadmin(req, res, next) {
  checkStaffAccess(req, res, next, { superadmin: true });
}

function requireSuperadminPage(req, res, next) {
  checkStaffAccess(req, res, next, { superadmin: true, page: true });
}

const upload = multer({
  storage: multer.diskStorage({
    destination: "public/exam_images/",
    filename: (req, file, cb) =>
      cb(null, Date.now() + path.extname(file.originalname)),
  }),
  limits: { fileSize: 5 * 1024 * 1024 },
  fileFilter: (req, file, cb) => {
    const allowedTypes = ["image/jpeg", "image/png", "image/webp"];
    const allowedExtensions = [".jpg", ".jpeg", ".png", ".webp"];
    const extension = path.extname(file.originalname).toLowerCase();
    if (!allowedTypes.includes(file.mimetype) || !allowedExtensions.includes(extension)) {
      return cb(new Error("Only JPG, PNG and WEBP images are allowed"));
    }
    cb(null, true);
  },
});

const scorecardUpload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 10 * 1024 * 1024 },
});

// --- 3. TEACHER/ADMIN ROUTES ---
app.get("/teacher", (req, res) => res.render("teacher_login", { error: null }));

app.post("/teacher-login", (req, res) => {
  const username = String(req.body.username || req.body.staff_id || "").trim();
  const password = String(req.body.password || req.body.surname || "");
  if (!username || !password) {
    return res.status(400).render("teacher_login", {
      error: "Enter your username and password, then try again.",
    });
  }

  db.get(
    `SELECT * FROM staff WHERE username COLLATE NOCASE = ?`,
    [username],
    async (err, user) => {
      if (err) {
        console.error("Staff login lookup failed:", err);
        return res.status(500).render("teacher_login", {
          error: "The login service could not check your account. Wait a moment and try again.",
        });
      }

      let passwordMatches = false;
      if (user && user.is_active === 1) {
        try {
          passwordMatches = await bcrypt.compare(password, user.password);
          if (!passwordMatches && user.password_case_insensitive === 1) {
            passwordMatches = await bcrypt.compare(password.toUpperCase(), user.password);
          }
        } catch (compareError) {
          console.error("Staff password verification failed:", compareError);
          return res.status(500).render("teacher_login", {
            error: "The login service could not verify your account. Contact the administrator.",
          });
        }
      }

      if (!user || user.is_active !== 1 || !passwordMatches) {
        return res.status(401).render("teacher_login", {
          error: "Those credentials were not accepted. Check your username and password, or ask the superadmin to confirm that your account is active.",
        });
      }

      db.run(
        `UPDATE staff SET last_login = CURRENT_TIMESTAMP WHERE id = ?`,
        [user.id],
        (updateErr) => {
          if (updateErr) {
            console.error("Staff last-login update failed:", updateErr);
            return res.status(500).render("teacher_login", {
              error: "Your login could not be recorded. Please try again.",
            });
          }

          logStaffActivity(user.id, user.id, "login", (activityErr) => {
            if (activityErr) {
              console.error("Staff login audit failed:", activityErr);
              return res.status(500).render("teacher_login", {
                error: "Your login activity could not be recorded. Please try again.",
              });
            }

            req.session.regenerate((sessionErr) => {
              if (sessionErr) {
                console.error("Staff session creation failed:", sessionErr);
                return res.status(500).render("teacher_login", {
                  error: "A secure login session could not be created. Please try again.",
                });
              }
              setStaffSessionUser(req, user);
              req.session.save((saveErr) => {
                if (saveErr) {
                  console.error("Staff session save failed:", saveErr);
                  return res.status(500).render("teacher_login", {
                    error: "Your login session could not be saved. Please try again.",
                  });
                }
                res.redirect(user.role === "superadmin" ? "/admin" : "/setter");
              });
            });
          });
        }
      );
    }
  );
});

app.get("/setter", requireStaffPage, (req, res) => {
  res.render("setter", {
    user: req.session.teacher,
    bulkMode: req.session.teacher.role === "superadmin" && req.query.mode === "bulk",
    academicSessions: getAcademicSessions(),
    currentAcademicSession: getCurrentAcademicSession(),
  });
});

app.get("/admin/subjects", requireSuperadminPage, (req, res) => {
  db.all(
    `SELECT id, name, level_category, unit_weight
     FROM subject_catalog
     ORDER BY level_category, name COLLATE NOCASE`,
    (err, subjects) => {
    if (err) {
      console.error("Subject catalog load failed:", err);
      return res.status(500).send("Unable to load the subject manager.");
    }
    res.render("admin_subjects", {
      user: req.session.teacher,
      subjects,
    });
  });
});

app.get("/admin/api/subjects", requireStaff, (req, res) => {
  const studentClass = String(req.query.class || "");
  const level = subjectLevelForClass(studentClass);
  if (!level) {
    return res.status(400).json({
      success: false,
      message: "Choose a valid class to load its subjects.",
    });
  }

  db.all(
    `SELECT id, name, unit_weight FROM subject_catalog
     WHERE level_category = ? ORDER BY name COLLATE NOCASE`,
    [level],
    (err, subjects) => {
      if (err) {
        console.error("Class subject list load failed:", err);
        return res.status(500).json({
          success: false,
          message: "The subjects for this class could not be loaded.",
        });
      }
      res.json({ success: true, subjects });
    }
  );
});

app.post("/admin/subjects", requireSuperadmin, (req, res) => {
  const name = String(req.body.subject_name || "").trim();
  const level = String(req.body.level_category || "");
  const rawWeight = req.body.unit_weight;
  const unitWeight = level === "SSS" ? Number(rawWeight) : null;

  if (!subjectNameIsValid(name)) {
    return res.status(400).json({
      success: false,
      message: "Enter a subject name of up to 80 characters using letters, numbers, spaces, or basic punctuation.",
    });
  }
  if (!["JSS", "SSS"].includes(level)) {
    return res.status(400).json({
      success: false,
      message: "Choose Junior Secondary (JSS) or Senior Secondary (SSS).",
    });
  }
  if (level === "SSS" && (!Number.isInteger(unitWeight) || unitWeight < 1 || unitWeight > 6)) {
    return res.status(400).json({
      success: false,
      message: "Senior subject units must be a whole number from 1 to 6.",
    });
  }

  db.run(
    `INSERT INTO subject_catalog (name, level_category, unit_weight) VALUES (?, ?, ?)`,
    [name, level, unitWeight],
    (err) => {
      if (err) {
        if (err.code === "SQLITE_CONSTRAINT") {
          return res.status(409).json({
            success: false,
            message: `“${name}” is already registered for ${level}. The same subject name can be registered separately for the other level.`,
          });
        }
        console.error("Subject creation failed:", err);
        return res.status(500).json({
          success: false,
          message: "The subject could not be added. Check the server log and try again.",
        });
      }
      res.status(201).json({ success: true, message: `${name} added to ${level} subjects.` });
    }
  );
});

app.post("/admin/subjects/:id/unit-weight", requireSuperadmin, (req, res) => {
  const id = Number(req.params.id);
  const unitWeight = Number(req.body.unit_weight);
  if (!Number.isSafeInteger(id) || id < 1 || !Number.isInteger(unitWeight) || unitWeight < 1 || unitWeight > 6) {
    return res.status(400).json({
      success: false,
      message: "Subject units must be a whole number from 1 to 6.",
    });
  }

  db.run(
    `UPDATE subject_catalog SET unit_weight = ?
     WHERE id = ? AND level_category = 'SSS'`,
    [unitWeight, id],
    function (err) {
      if (err) {
        console.error("Subject unit update failed:", err);
        return res.status(500).json({
          success: false,
          message: "The subject units could not be updated.",
        });
      }
      if (!this.changes) {
        return res.status(404).json({
          success: false,
          message: "That senior subject was not found. Refresh the page and try again.",
        });
      }
      res.json({ success: true, message: "Subject units updated." });
    }
  );
});

app.delete("/admin/subjects/:id", requireSuperadmin, async (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isSafeInteger(id) || id < 1) {
    return res.status(400).json({ success: false, message: "Invalid subject ID." });
  }

  try {
    await runDb("BEGIN IMMEDIATE");
    const subjects = await allDb(
      `SELECT name, level_category FROM subject_catalog WHERE id = ?`,
      [id]
    );
    if (!subjects.length) {
      await runDb("ROLLBACK");
      return res.status(404).json({
        success: false,
        message: "That subject was not found. Refresh the page and try again.",
      });
    }
    const [subject] = subjects;
    await runDb(`DELETE FROM subject_catalog WHERE id = ?`, [id]);
    await runDb("COMMIT");
    res.json({
      success: true,
      message: `${subject.name} was removed from ${subject.level_category} subject choices. Existing student records, submissions, and results were kept.`,
    });
  } catch (error) {
    try {
      await runDb("ROLLBACK");
    } catch (rollbackError) {
      console.error("Subject deletion rollback failed:", rollbackError);
    }
    console.error("Subject deletion failed:", error);
    res.status(500).json({
      success: false,
      message: "The subject could not be deleted. No subject records were removed.",
    });
  }
});

app.get("/admin", requireSuperadminPage, (req, res) => {
  db.all(
    `SELECT paper_id, academic_session, term, class, subject, duration_minutes, source_filename
     FROM exam_papers ORDER BY academic_session, term, class, subject COLLATE NOCASE`,
    (paperErr, papers) => {
      if (paperErr) {
        console.error("Exam paper list load failed:", paperErr);
        return res.status(500).send("Unable to load examination papers.");
      }
      db.all(`SELECT * FROM active_exams`, (err, activeExams) => {
    if (err) {
      console.error("Active exam list load failed:", err);
      return res.status(500).send("Unable to load the admin control panel.");
    }
    res.render("superadmin", {
      user: req.session.teacher,
      papers,
      activeExams,
      academicSessions: getAcademicSessions(),
      currentAcademicSession: getCurrentAcademicSession(),
    });
      });
  });
});

app.get("/admin/staff", requireSuperadmin, (req, res) => {
  db.all(
    `SELECT id, username, full_name, role, is_active, created_at, last_login
     FROM staff ORDER BY is_active DESC, full_name COLLATE NOCASE`,
    (staffErr, staffList) => {
      if (staffErr) {
        console.error("Staff list load failed:", staffErr);
        return res.status(500).send("Unable to load staff accounts.");
      }

      db.all(
        `SELECT a.action, a.created_at,
                actor.username AS actor_username,
                target.username AS target_username
         FROM staff_activity a
         LEFT JOIN staff actor ON actor.id = a.actor_staff_id
         LEFT JOIN staff target ON target.id = a.target_staff_id
         ORDER BY a.id DESC LIMIT 50`,
        (activityErr, activity) => {
          if (activityErr) {
            console.error("Staff activity load failed:", activityErr);
            return res.status(500).send("Unable to load staff account activity.");
          }
          res.render("admin_staff", {
            user: req.session.teacher,
            staffList,
            activity,
          });
        }
      );
    }
  );
});

app.post("/admin/staff", requireSuperadmin, async (req, res) => {
  const username = String(req.body.username || "").trim().toLowerCase();
  const fullName = String(req.body.full_name || "").trim();
  const password = String(req.body.password || "");
  const confirmPassword = String(req.body.confirm_password || "");
  const role = String(req.body.role || "");

  if (!/^[a-zA-Z0-9._-]{3,32}$/.test(username)) {
    return res.status(400).json({
      success: false,
      message: "Username must be 3–32 characters and contain only letters, numbers, dots, underscores or hyphens.",
      action: "Correct the username and submit the form again.",
    });
  }
  if (!fullName || fullName.length > 120) {
    return res.status(400).json({
      success: false,
      message: "Enter the staff member's full name (up to 120 characters).",
      action: "Correct the full name and submit the form again.",
    });
  }
  if (password.length < 12 || password.length > 128) {
    return res.status(400).json({
      success: false,
      message: "The password must be between 12 and 128 characters.",
      action: "Choose a longer password and submit the form again.",
    });
  }
  if (password !== confirmPassword) {
    return res.status(400).json({
      success: false,
      message: "The password and confirmation do not match.",
      action: "Enter the same password in both fields.",
    });
  }
  if (!["admin", "superadmin"].includes(role)) {
    return res.status(400).json({
      success: false,
      message: "Choose a valid staff role.",
      action: "Select Teacher or Superadmin and submit the form again.",
    });
  }

  try {
    const hash = await bcrypt.hash(password, 12);
    db.run(
      `INSERT INTO staff
       (staffId, surname, password, role, username, full_name, is_active,
        created_at, password_case_insensitive, auth_version)
       VALUES (?, ?, ?, ?, ?, ?, 1, CURRENT_TIMESTAMP, 0, 0)`,
      [username, fullName, hash, role, username, fullName],
      function (err) {
        if (err) {
          if (err.code === "SQLITE_CONSTRAINT") {
            return res.status(409).json({
              success: false,
              message: "That username is already in use.",
              action: "Choose a different username and try again.",
            });
          }
          console.error("Staff account creation failed:", err);
          return res.status(500).json({
            success: false,
            message: "The staff account could not be created.",
            action: "Check the server log and try again.",
          });
        }
        logStaffChangeResponse(
          res,
          req.session.teacher.id,
          this.lastID,
          "account-created",
          "Staff account created. Give the username and password directly to the staff member."
        );
      }
    );
  } catch (err) {
    console.error("Staff password hashing failed:", err);
    res.status(500).json({
      success: false,
      message: "A secure password hash could not be created.",
      action: "Try again. The password was not stored.",
    });
  }
});

app.post("/admin/staff/:id", requireSuperadmin, (req, res) => {
  const staffId = Number(req.params.id);
  const username = String(req.body.username || "").trim().toLowerCase();
  const fullName = String(req.body.full_name || "").trim();
  const role = String(req.body.role || "");

  if (!Number.isSafeInteger(staffId) || staffId < 1) {
    return res.status(400).json({ success: false, message: "Invalid staff account ID." });
  }
  if (!/^[a-zA-Z0-9._-]{3,32}$/.test(username) || !fullName || fullName.length > 120) {
    return res.status(400).json({
      success: false,
      message: "Enter a valid username and full name.",
      action: "Use a 3–32 character username and a full name of no more than 120 characters.",
    });
  }
  if (!["admin", "superadmin"].includes(role)) {
    return res.status(400).json({ success: false, message: "Choose a valid staff role." });
  }
  if (staffId === req.session.teacher.id && role !== "superadmin") {
    return res.status(400).json({
      success: false,
      message: "You cannot change your own superadmin role.",
      action: "Ask another active superadmin to change your role if required.",
    });
  }

  protectLastActiveSuperadmin(staffId, role, 1, (guardErr, issue) => {
    if (guardErr) {
      console.error("Staff role protection check failed:", guardErr);
      return res.status(500).json({ success: false, message: "Unable to verify superadmin access." });
    }
    if (issue === "not-found") return res.status(404).json({ success: false, message: "Staff account not found." });
    if (issue === "last-superadmin") {
      return res.status(400).json({
        success: false,
        message: "The last active superadmin cannot be demoted.",
        action: "Create or activate another superadmin first.",
      });
    }

    db.run(
      `UPDATE staff
       SET staffId = ?, username = ?, surname = ?, full_name = ?, role = ?,
           auth_version = auth_version + CASE WHEN role <> ? THEN 1 ELSE 0 END
       WHERE id = ?`,
      [username, username, fullName, fullName, role, role, staffId],
      function (err) {
        if (err) {
          if (err.code === "SQLITE_CONSTRAINT") {
            return res.status(409).json({ success: false, message: "That username is already in use." });
          }
          console.error("Staff account update failed:", err);
          return res.status(500).json({ success: false, message: "The staff account could not be updated." });
        }
        if (!this.changes) return res.status(404).json({ success: false, message: "Staff account not found." });
        logStaffChangeResponse(
          res,
          req.session.teacher.id,
          staffId,
          "account-updated",
          "Staff account details updated."
        );
      }
    );
  });
});

app.post("/admin/staff/:id/status", requireSuperadmin, (req, res) => {
  const staffId = Number(req.params.id);
  if (!Number.isSafeInteger(staffId) || staffId < 1 || typeof req.body.active !== "boolean") {
    return res.status(400).json({ success: false, message: "Provide a valid staff account and active status." });
  }
  const nextActive = req.body.active ? 1 : 0;
  if (staffId === req.session.teacher.id && nextActive === 0) {
    return res.status(400).json({
      success: false,
      message: "You cannot deactivate your own account.",
      action: "Ask another active superadmin to manage your account.",
    });
  }

  protectLastActiveSuperadmin(staffId, "superadmin", nextActive, (guardErr, issue) => {
    if (guardErr) {
      console.error("Staff deactivation check failed:", guardErr);
      return res.status(500).json({ success: false, message: "Unable to verify superadmin access." });
    }
    if (issue === "not-found") return res.status(404).json({ success: false, message: "Staff account not found." });
    if (issue === "last-superadmin") {
      return res.status(400).json({
        success: false,
        message: "The last active superadmin cannot be deactivated.",
        action: "Create or activate another superadmin first.",
      });
    }

    db.run(
      `UPDATE staff SET is_active = ?, auth_version = auth_version + 1 WHERE id = ?`,
      [nextActive, staffId],
      function (err) {
        if (err) {
          console.error("Staff account status update failed:", err);
          return res.status(500).json({ success: false, message: "The account status could not be changed." });
        }
        if (!this.changes) return res.status(404).json({ success: false, message: "Staff account not found." });
        logStaffChangeResponse(
          res,
          req.session.teacher.id,
          staffId,
          nextActive ? "account-activated" : "account-deactivated",
          nextActive ? "Staff account activated." : "Staff account deactivated."
        );
      }
    );
  });
});

app.post("/admin/staff/:id/password", requireSuperadmin, async (req, res) => {
  const staffId = Number(req.params.id);
  const password = String(req.body.password || "");
  const confirmPassword = String(req.body.confirm_password || "");
  if (!Number.isSafeInteger(staffId) || staffId < 1) {
    return res.status(400).json({ success: false, message: "Invalid staff account ID." });
  }
  if (staffId === req.session.teacher.id) {
    return res.status(400).json({
      success: false,
      message: "Use your own account page to change your password.",
      action: "Open My Account and submit your current password with the new password.",
    });
  }
  if (password.length < 12 || password.length > 128) {
    return res.status(400).json({
      success: false,
      message: "The password must be between 12 and 128 characters.",
      action: "Choose a longer password and try again.",
    });
  }
  if (password !== confirmPassword) {
    return res.status(400).json({
      success: false,
      message: "The password and confirmation do not match.",
      action: "Enter the same password in both fields.",
    });
  }

  try {
    const hash = await bcrypt.hash(password, 12);
    db.run(
      `UPDATE staff SET password = ?, password_case_insensitive = 0,
       auth_version = auth_version + 1 WHERE id = ?`,
      [hash, staffId],
      function (err) {
        if (err) {
          console.error("Staff password reset failed:", err);
          return res.status(500).json({ success: false, message: "The password could not be reset." });
        }
        if (!this.changes) return res.status(404).json({ success: false, message: "Staff account not found." });
        logStaffChangeResponse(
          res,
          req.session.teacher.id,
          staffId,
          "password-reset",
          "Password reset. Give the new password directly to the staff member."
        );
      }
    );
  } catch (err) {
    console.error("Staff password hashing failed:", err);
    res.status(500).json({ success: false, message: "A secure password hash could not be created." });
  }
});

app.get("/staff/account", requireStaffPage, (req, res) => {
  res.render("staff_account", { user: req.session.teacher, error: null });
});

app.post("/staff/account/password", requireStaff, async (req, res) => {
  const currentPassword = String(req.body.current_password || "");
  const newPassword = String(req.body.new_password || "");
  const confirmPassword = String(req.body.confirm_password || "");
  if (newPassword.length < 12 || newPassword.length > 128) {
    return res.status(400).json({
      success: false,
      message: "The new password must be between 12 and 128 characters.",
      action: "Choose a longer password and try again.",
    });
  }
  if (newPassword !== confirmPassword) {
    return res.status(400).json({
      success: false,
      message: "The new password and confirmation do not match.",
      action: "Enter the same new password in both fields.",
    });
  }

  db.get(
    `SELECT password, password_case_insensitive FROM staff WHERE id = ? AND is_active = 1`,
    [req.session.teacher.id],
    async (selectErr, staff) => {
      if (selectErr || !staff) {
        if (selectErr) console.error("Own password lookup failed:", selectErr);
        return res.status(500).json({ success: false, message: "Unable to verify your current account." });
      }

      try {
        let currentMatches = await bcrypt.compare(currentPassword, staff.password);
        if (!currentMatches && staff.password_case_insensitive === 1) {
          currentMatches = await bcrypt.compare(currentPassword.toUpperCase(), staff.password);
        }
        if (!currentMatches) {
          return res.status(400).json({
            success: false,
            message: "The current password is incorrect.",
            action: "Check your current password and try again.",
          });
        }

        const hash = await bcrypt.hash(newPassword, 12);
        db.run(
          `UPDATE staff SET password = ?, password_case_insensitive = 0,
           auth_version = auth_version + 1 WHERE id = ?`,
          [hash, req.session.teacher.id],
          (updateErr) => {
            if (updateErr) {
              console.error("Own password update failed:", updateErr);
              return res.status(500).json({ success: false, message: "Your password could not be changed." });
            }
            logStaffActivity(
              req.session.teacher.id,
              req.session.teacher.id,
              "password-changed",
              (activityErr) => {
                if (activityErr) {
                  console.error("Own password change audit failed:", activityErr);
                  return res.status(500).json({
                    success: false,
                    message: "Your password was changed, but the activity record could not be written.",
                    action: "Do not repeat the change. Sign in with your new password and contact support.",
                  });
                }
                db.get(
                  `SELECT id, staffId, username, full_name, surname, role, auth_version
                   FROM staff WHERE id = ?`,
                  [req.session.teacher.id],
                  (sessionErr, updatedStaff) => {
                    if (sessionErr || !updatedStaff) {
                      if (sessionErr) console.error("Updated staff session lookup failed:", sessionErr);
                      return res.status(500).json({ success: false, message: "Password changed; sign in again to continue." });
                    }
                    setStaffSessionUser(req, updatedStaff);
                    req.session.save((saveErr) => {
                      if (saveErr) {
                        console.error("Updated staff session save failed:", saveErr);
                        return res.status(500).json({ success: false, message: "Password changed; sign in again to continue." });
                      }
                      res.json({ success: true, message: "Your password has been changed." });
                    });
                  }
                );
              }
            );
          }
        );
      } catch (err) {
        console.error("Own password verification failed:", err);
        res.status(500).json({ success: false, message: "The password could not be verified securely." });
      }
    }
  );
});

// Add this so the Results link works!
app.get("/admin/results", requireSuperadmin, (req, res) => {
  res.render("admin_results", { user: req.session.teacher });
});

app.post("/admin/toggle-exam", requireSuperadmin, async (req, res) => {
  const { subject, studentClass, action, paperId } = req.body;
  if (!["activate", "deactivate"].includes(action)) {
    return res.status(400).json({ success: false, message: "Choose an exam activation or deactivation action." });
  }
  const is_active = action === "activate" ? 1 : 0;

  try {
    let paper = paperId
      ? [...examPapers.values()].find((item) => item.paperId === paperId)
      : null;
    if (!paperId && is_active) {
      paper = [...examPapers.values()].find((item) =>
        item.class === studentClass && subjectNamesMatch(item.subject, subject)
      );
    }
    if (paperId && (!paper ||
        paper.class !== studentClass ||
        !subjectNamesMatch(paper.subject, subject))) {
      return res.status(400).json({
        success: false,
        message: "Choose a saved exam paper that matches the selected subject and class.",
      });
    }
    if (is_active && !paper) {
      return res.status(400).json({
        success: false,
        message: "Save an exam paper for this subject and class before activating it.",
      });
    }
    const isRegistered = await new Promise((resolve, reject) => {
      ensureSubjectForClass(studentClass, subject, (error, registered) => {
        if (error) return reject(error);
        resolve(registered);
      });
    });
    if (!isRegistered) {
      return res.status(400).json({
        success: false,
        message: "That subject is not registered for the selected class level.",
      });
    }
    if (is_active) {
      const unfinishedAttempt = await getDb(
        `SELECT paper_id FROM exam_attempts
         WHERE class = ? AND subject = ? COLLATE NOCASE
           AND (paper_id IS NULL OR paper_id != ?)
         LIMIT 1`,
        [studentClass, subject, paper.paperId]
      );
      if (unfinishedAttempt) {
        return res.status(409).json({
          success: false,
          message: "Students still have an unfinished attempt for another term's paper. Let it finalize before activating this paper.",
        });
      }
    }
    const selectedPaperId = paper?.paperId || null;
    await runDb(
      `INSERT INTO active_exams (subject, class, is_active, paper_id)
       VALUES (?, ?, ?, ?)
       ON CONFLICT(subject, class) DO UPDATE SET
         is_active = excluded.is_active,
         paper_id = CASE WHEN excluded.is_active = 1 THEN excluded.paper_id ELSE active_exams.paper_id END`,
      [subject.trim(), studentClass, is_active, selectedPaperId]
    );
    return res.json({ success: true });
  } catch (error) {
    console.error("Exam status update failed:", error);
    return res.status(500).json({ success: false, message: "The examination status could not be updated." });
  }
});

app.get("/admin/bulk-upload", requireSuperadminPage, (req, res) => {
  res.redirect("/setter?mode=bulk");
});

// --- 4. EXAM API ---
app.post("/admin/save-exam-file", requireSuperadmin, async (req, res) => {
  const { academicSession, term, subject, className, examData } = req.body;
  try {
    const paper = await persistExamPaperWithSubjectCheck({
      academicSession,
      term,
      studentClass: className,
      subject,
      duration: Number(examData?.duration),
      questions: examData?.questions,
    });
    res.json({ success: true, paperId: paper.paperId });
  } catch (error) {
    console.error("Exam paper save failed:", error);
    res.status(error.status || 400).json({ success: false, message: error.message });
  }
});

app.get("/admin/my-exams", requireSuperadmin, (req, res) => {
  db.all(
    `SELECT paper_id, academic_session, term, class, subject, duration_minutes, source_filename, updated_at
     FROM exam_papers
     ORDER BY academic_session, term, class, subject COLLATE NOCASE`,
    (error, papers) => {
      if (error) {
        console.error("Exam library load failed:", error);
        return res.status(500).json({ success: false, message: "The exam library could not be loaded." });
      }
      res.json(papers.map((paper) => ({
        paperId: paper.paper_id,
        academicSession: paper.academic_session,
        term: paper.term,
        className: paper.class,
        subject: paper.subject,
        duration: paper.duration_minutes,
        fileName: paper.source_filename,
        displayName: `${paper.academic_session} · ${paper.term.replace("_", " ")} · ${paper.class} · ${paper.subject}`,
        updatedAt: paper.updated_at,
      })));
    }
  );
});

app.get("/admin/api/papers/:paperId", requireSuperadmin, async (req, res) => {
  try {
    const paper = [...examPapers.values()].find((item) => item.paperId === req.params.paperId);
    if (!paper) {
      return res.status(404).json({ success: false, message: "That exam paper was not found." });
    }
    return res.json({
      success: true,
      paperId: paper.paperId,
      academicSession: paper.academicSession,
      term: paper.term,
      className: paper.class,
      subject: paper.subject,
      duration: paper.durationMinutes,
      questions: paper.questions,
    });
  } catch (error) {
    console.error("Exam paper load failed:", error);
    return res.status(500).json({ success: false, message: "The exam paper could not be loaded." });
  }
});

app.get("/admin/api/papers/:paperId/download", requireSuperadmin, async (req, res) => {
  const paper = [...examPapers.values()].find((item) => item.paperId === req.params.paperId);
  if (!paper) {
    return res.status(404).json({ success: false, message: "That exam paper was not found." });
  }
  const safeSubject = paper.subject.replace(/[^A-Za-z0-9_-]+/g, "_");
  const filename = `${paper.academicSession.replace("/", "-")}_${paper.term}_${paper.class}_${safeSubject}.json`;
  res.set({
    "Content-Type": "application/json; charset=utf-8",
    "Content-Disposition": `attachment; filename="${filename}"`,
  });
  return res.send(JSON.stringify({
    schemaVersion: 1,
    paperId: paper.paperId,
    academicSession: paper.academicSession,
    term: paper.term,
    class: paper.class,
    subject: paper.subject,
    durationMinutes: paper.durationMinutes,
    questions: paper.questions,
  }, null, 2));
});

app.delete("/admin/api/papers/:paperId", requireSuperadmin, async (req, res) => {
  const { paperId } = req.params;
  try {
    await runDb("BEGIN IMMEDIATE");
    const paper = await getDb(
      `SELECT paper_id, class, subject FROM exam_papers WHERE paper_id = ?`,
      [paperId]
    );
    if (!paper) {
      await runDb("ROLLBACK");
      return res.status(404).json({ success: false, message: "That exam paper was not found." });
    }

    const activeExam = await getDb(
      `SELECT 1 FROM active_exams
       WHERE paper_id = ? AND is_active = 1
       LIMIT 1`,
      [paperId]
    );
    if (activeExam) {
      await runDb("ROLLBACK");
      return res.status(409).json({
        success: false,
        message: "Turn off this exam before deleting its paper.",
      });
    }

    const unfinishedAttempt = await getDb(
      `SELECT 1 FROM exam_attempts WHERE paper_id = ? LIMIT 1`,
      [paperId]
    );
    if (unfinishedAttempt) {
      await runDb("ROLLBACK");
      return res.status(409).json({
        success: false,
        message: "A student has an unfinished attempt for this paper. Wait for it to finish before deleting.",
      });
    }

    await runDb(`UPDATE active_exams SET paper_id = NULL WHERE paper_id = ?`, [paperId]);
    await runDb(`DELETE FROM exam_papers WHERE paper_id = ?`, [paperId]);
    await runDb("COMMIT");

    for (const [key, cachedPaper] of examPapers) {
      if (cachedPaper.paperId === paperId) examPapers.delete(key);
    }
    return res.json({
      success: true,
      message: `Deleted ${paper.subject} for ${paper.class}. Existing student results were kept.`,
    });
  } catch (error) {
    try {
      await runDb("ROLLBACK");
    } catch (rollbackError) {
      console.error("Exam paper deletion rollback failed:", rollbackError);
    }
    console.error("Exam paper deletion failed:", error);
    return res.status(500).json({
      success: false,
      message: "The exam paper could not be deleted.",
    });
  }
});

app.post("/admin/api/papers", requireSuperadmin, async (req, res) => {
  const { paperId, academicSession, term, className, subject, duration, questions } = req.body;
  try {
    const paper = await persistExamPaperWithSubjectCheck({
      paperId,
      academicSession,
      term,
      studentClass: className,
      subject,
      duration: Number(duration),
      questions,
    });
    return res.json({ success: true, paperId: paper.paperId });
  } catch (error) {
    console.error("JSON exam paper save failed:", error);
    return res.status(error.status || 400).json({
      success: false,
      message: error.message || "The exam paper could not be saved.",
    });
  }
});

app.post("/admin/api/papers/template", requireSuperadmin, async (req, res) => {
  const { academicSession, term, className, subject, duration, questionCount } = req.body;
  let normalizedAcademicSession;
  try {
    normalizedAcademicSession = normalizeAcademicSession(academicSession || getCurrentAcademicSession());
  } catch (error) {
    return res.status(400).json({ success: false, message: error.message });
  }
  const normalizedTerm = EXAM_TERMS.get(String(term || "").trim().toLocaleLowerCase());
  const count = Number(questionCount);
  if (!normalizedTerm ||
      !subjectLevelForClass(className) ||
      !subjectNameIsValid(subject) ||
      !Number.isSafeInteger(Number(duration)) ||
      Number(duration) < 1 ||
      Number(duration) > 300 ||
      !Number.isSafeInteger(count) ||
      count < 1 ||
      count > 500) {
    return res.status(400).json({
      success: false,
      message: "Choose a valid term, class, subject, duration, and question count (1–500).",
    });
  }

  try {
    const questions = Array.from({ length: count }, () => ({
      questionId: crypto.randomUUID(),
      text: "",
      options: ["", "", "", ""],
      correct: null,
      image: "",
    }));
    const template = {
      schemaVersion: 1,
      paperId: null,
      academicSession: normalizedAcademicSession,
      term: normalizedTerm,
      class: className,
      subject: subject.trim(),
      durationMinutes: Number(duration),
      questions,
    };
    const filename = `${normalizedAcademicSession.replace("/", "-")}_${normalizedTerm}_${className}_${subject.trim().replace(/[^A-Za-z0-9_-]+/g, "_")}_template.json`;
    res.set({
      "Content-Type": "application/json; charset=utf-8",
      "Content-Disposition": `attachment; filename="${filename}"`,
    });
    return res.send(JSON.stringify(template, null, 2));
  } catch (error) {
    console.error("JSON exam template creation failed:", error);
    return res.status(500).json({ success: false, message: "The JSON template could not be created." });
  }
});

async function persistExamPaperWithSubjectCheck(details) {
  return new Promise((resolve, reject) => {
    ensureSubjectForClass(details.studentClass, details.subject, async (error, isRegistered) => {
      if (error) {
        console.error("Exam paper subject validation failed:", error);
        return reject(Object.assign(new Error("The subject could not be verified."), { status: 500 }));
      }
      if (!isRegistered) {
        return reject(Object.assign(
          new Error("That subject is not registered for the selected class level. Add it on the Subjects page first."),
          { status: 400 }
        ));
      }
      try {
        resolve(await saveExamPaper(details));
      } catch (saveError) {
        reject(Object.assign(saveError, { status: 400 }));
      }
    });
  });
}

app.post("/admin/upload-image", requireSuperadmin, upload.single("exam_image"), (req, res) => {
  if (req.file) res.json({ imageUrl: req.file.filename });
  else res.status(400).json({ error: "Upload failed" });
});

app.get("/admin/api/results-data", requireSuperadmin, (req, res) => {
  const { class: studentClass, subject, term } = req.query;
  if (!["First_term", "Second_term", "Third_term"].includes(term)) {
    return res.status(400).json({
      success: false,
      message: "Choose a valid examination term.",
    });
  }
  ensureSubjectForClass(studentClass, subject, (subjectErr, isRegistered) => {
    if (subjectErr) {
      console.error("Results subject validation failed:", subjectErr);
      return res.status(500).json({ success: false, message: "The subject could not be verified." });
    }
    if (!isRegistered) {
      return res.status(400).json({
        success: false,
        message: "Choose a subject registered for the selected class.",
      });
    }

    const query = `
      SELECT
        s.admission_no,
        s.surname,
        s.class,
        r.id AS result_id,
        r.score,
        r.total,
        r.weighted_score,
        r.student_name,
        r.paper_term,
        r.timestamp,
        CASE
          WHEN r.answer_details IS NOT NULL AND r.integrity_signature IS NOT NULL THEN 1
          ELSE 0
        END AS answer_available
      FROM students s
      LEFT JOIN results r ON r.id = (
        SELECT candidate.id
        FROM results AS candidate
        WHERE candidate.admission_no = s.admission_no
          AND candidate.class = s.class
          AND candidate.subject = ? COLLATE NOCASE
          AND (candidate.paper_term = ? OR candidate.paper_term IS NULL OR candidate.paper_term = '')
        ORDER BY candidate.timestamp DESC, candidate.id DESC
        LIMIT 1
      )
      WHERE s.class = ?
      ORDER BY s.surname ASC
  `;

    db.all(query, [subject, term, studentClass], (err, rows) => {
      if (err) {
        console.error("Results data query failed:", err);
        return res.status(500).json({ success: false, message: "Results could not be loaded." });
      }
      res.json(rows);
    });
  });
});

app.get("/admin/api/student-scorecard/:resultId", requireSuperadmin, async (req, res) => {
  const resultId = Number(req.params.resultId);
  const requestedTerm = String(req.query.term || "");
  const requestedClass = String(req.query.class || "");
  const requestedSubject = String(req.query.subject || "");
  if (!Number.isSafeInteger(resultId) || resultId < 1 ||
      !["First_term", "Second_term", "Third_term"].includes(requestedTerm) ||
      !subjectLevelForClass(requestedClass) ||
      !subjectNameIsValid(requestedSubject)) {
    return res.status(400).json({
      success: false,
      message: "Choose a valid student result and report term.",
    });
  }

  try {
    const result = await getDb(
      `SELECT r.*, s.surname AS student_surname
       FROM results AS r
       LEFT JOIN students AS s ON s.admission_no = r.admission_no
       WHERE r.id = ?`,
      [resultId]
    );
    if (!result ||
        result.class !== requestedClass ||
        !subjectNamesMatch(result.subject, requestedSubject)) {
      return res.status(404).json({
        success: false,
        message: "That result is not part of the selected class and subject.",
      });
    }
    if (!result.answer_details || !result.integrity_signature) {
      return res.status(410).json({
        success: false,
        code: "ANSWER_DETAILS_UNAVAILABLE",
        message: "Question-level answers were not retained for this older submission. Its score remains unchanged.",
      });
    }
    if (result.paper_term && result.paper_term !== requestedTerm) {
      return res.status(409).json({
        success: false,
        code: "TERM_MISMATCH",
        message: `This exam was recorded as ${result.paper_term.replace("_", " ")}. Select that term to export its answer audit.`,
      });
    }

    let details;
    try {
      details = JSON.parse(result.answer_details);
    } catch (error) {
      throw new Error(`Saved answer audit JSON is invalid: ${error.message}`);
    }
    if (details.version !== 1 ||
        !Array.isArray(details.answers) ||
        details.answers.some((row) =>
          !Array.isArray(row) ||
          row.length !== SCORECARD_HEADERS.length ||
          row.some((value) => typeof value !== "string")
        )) {
      throw new Error("Saved answer audit data has an invalid format.");
    }

    const studentName = result.student_name ||
      result.student_surname ||
      result.surname ||
      "Student";
    const metadata = {
      resultId: result.id,
      admissionNo: result.admission_no,
      studentName,
      studentClass: result.class,
      term: result.paper_term || "",
      subject: result.subject,
      paperFilename: result.paper_filename || "",
      submittedAt: result.timestamp,
      rawScore: result.score,
      totalQuestions: result.total,
      weightedScore: result.weighted_score,
    };
    const expectedSignature = await signScorecard(metadata, details.answers);
    if (!scorecardSignaturesMatch(result.integrity_signature, expectedSignature)) {
      console.error(`Saved scorecard integrity verification failed for result ${result.id}.`);
      return res.status(409).json({
        success: false,
        code: "RESULT_INTEGRITY_FAILED",
        message: "The saved answer audit does not match its integrity signature. Do not export this result; contact the administrator.",
      });
    }

    const workbook = new ExcelJS.Workbook();
    workbook.creator = "TLMPS Examination System";
    workbook.subject = "Student answer audit";
    workbook.title = `${studentName} ${result.class} ${requestedTerm} ${result.subject} exam`;
    const answersSheet = workbook.addWorksheet("Answers");
    answersSheet.addRow(SCORECARD_HEADERS);
    answersSheet.addRows(details.answers);
    answersSheet.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };
    answersSheet.getRow(1).fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF3B1C56" },
    };
    answersSheet.views = [{ state: "frozen", ySplit: 1 }];
    answersSheet.columns = [
      { width: 10 },
      { width: 60 },
      { width: 55 },
      { width: 55 },
      { width: 18 },
    ];
    answersSheet.eachRow((row, rowNumber) => {
      if (rowNumber > 1) row.alignment = { vertical: "top", wrapText: true };
    });

    const integritySheet = workbook.addWorksheet("Integrity");
    integritySheet.addRows([
      ["TLMPS signed student answer audit", "Version 1"],
      ["Result ID", String(metadata.resultId)],
      ["Admission Number", String(metadata.admissionNo)],
      ["Student Name", String(metadata.studentName)],
      ["Class", String(metadata.studentClass)],
      ["Term", String(metadata.term)],
      ["Subject", String(metadata.subject)],
      ["Paper Filename", String(metadata.paperFilename)],
      ["Submitted At", String(metadata.submittedAt)],
      ["Raw Score", String(metadata.rawScore)],
      ["Total Questions", String(metadata.totalQuestions)],
      ["Weighted Score", String(metadata.weightedScore)],
      ["HMAC-SHA256", result.integrity_signature],
      ["Verification", "Use Results Manager > Verify signed scorecard to check for edits."],
    ]);
    integritySheet.getColumn(1).width = 28;
    integritySheet.getColumn(2).width = 90;
    integritySheet.getColumn(1).font = { bold: true };
    integritySheet.getRow(13).font = { bold: true };

    const safePart = (value) => String(value)
      .normalize("NFKD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/[^A-Za-z0-9-]+/g, "_")
      .replace(/^_+|_+$/g, "");
    const fileName = [
      safePart(studentName),
      safePart(result.class),
      safePart(requestedTerm),
      safePart(result.subject),
      "exam.xlsx",
    ].join("_");
    const file = await workbook.xlsx.writeBuffer();
    res.set({
      "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "Content-Disposition": `attachment; filename="${fileName}"`,
    });
    return res.send(Buffer.from(file));
  } catch (error) {
    console.error("Student answer scorecard export failed:", error);
    return res.status(500).json({
      success: false,
      message: "The signed student answer scorecard could not be created.",
    });
  }
});

app.post(
  "/admin/api/verify-scorecard",
  requireSuperadmin,
  scorecardUpload.single("scorecard"),
  async (req, res) => {
    if (!req.file || path.extname(req.file.originalname).toLocaleLowerCase() !== ".xlsx") {
      return res.status(400).json({
        success: false,
        message: "Choose an exported .xlsx scorecard file to verify.",
      });
    }

    try {
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(req.file.buffer);
      const answersSheet = workbook.getWorksheet("Answers");
      const integritySheet = workbook.getWorksheet("Integrity");
      if (!answersSheet || !integritySheet) {
        return res.status(400).json({
          success: false,
          message: "This workbook is missing the signed answer audit or Integrity sheet.",
        });
      }

      const readTextCell = (cell) => {
        const value = cell.value;
        if (value === null || value === undefined) return "";
        if (typeof value === "string" || typeof value === "number") return String(value);
        throw new Error("The workbook contains a formula or unsupported cell value.");
      };
      const headers = SCORECARD_HEADERS.map((_, index) =>
        readTextCell(answersSheet.getCell(1, index + 1))
      );
      if (headers.some((header, index) => header !== SCORECARD_HEADERS[index])) {
        return res.status(400).json({
          success: false,
          message: "The workbook answer columns do not match a TLMPS signed scorecard.",
        });
      }

      const answerRows = [];
      for (let rowNumber = 2; rowNumber <= answersSheet.rowCount; rowNumber++) {
        const row = answersSheet.getRow(rowNumber);
        const values = SCORECARD_HEADERS.map((_, index) =>
          readTextCell(row.getCell(index + 1))
        );
        if (values.every((value) => value === "")) continue;
        if (row.cellCount > SCORECARD_HEADERS.length) {
          for (let column = SCORECARD_HEADERS.length + 1; column <= row.cellCount; column++) {
            if (readTextCell(row.getCell(column)) !== "") {
              return res.status(400).json({
                success: false,
                message: "The workbook has unexpected answer columns.",
              });
            }
          }
        }
        answerRows.push(values);
      }

      const integrityValues = new Map();
      for (let rowNumber = 1; rowNumber <= integritySheet.rowCount; rowNumber++) {
        const row = integritySheet.getRow(rowNumber);
        const label = readTextCell(row.getCell(1));
        if (label) integrityValues.set(label, readTextCell(row.getCell(2)));
      }
      const metadata = {
        resultId: integrityValues.get("Result ID"),
        admissionNo: integrityValues.get("Admission Number"),
        studentName: integrityValues.get("Student Name"),
        studentClass: integrityValues.get("Class"),
        term: integrityValues.get("Term"),
        subject: integrityValues.get("Subject"),
        paperFilename: integrityValues.get("Paper Filename"),
        submittedAt: integrityValues.get("Submitted At"),
        rawScore: integrityValues.get("Raw Score"),
        totalQuestions: integrityValues.get("Total Questions"),
        weightedScore: integrityValues.get("Weighted Score"),
      };
      const signature = integrityValues.get("HMAC-SHA256");
      if (integrityValues.get("TLMPS signed student answer audit") !== "Version 1" ||
          Object.values(metadata).some((value) => value === undefined) ||
          !signature) {
        return res.status(400).json({
          success: false,
          message: "The workbook is missing required signed scorecard details.",
        });
      }

      const expectedSignature = await signScorecard(metadata, answerRows);
      const valid = scorecardSignaturesMatch(signature, expectedSignature);
      return res.json({
        success: true,
        valid,
        message: valid
          ? "Signature valid. The exported answers and score details match the signed report."
          : "Signature invalid. The report has been changed or its contents do not match the signed export.",
      });
    } catch (error) {
      console.error("Student scorecard verification failed:", error);
      return res.status(400).json({
        success: false,
        message: "The file could not be read as a valid TLMPS scorecard workbook.",
      });
    }
  }
);
app.get("/teacher-logout", (req, res) => {
  req.session.destroy(() => res.redirect("/teacher"));
});

// --- 5. STUDENT ENGINE ---
app.get("/", (req, res) => res.render("login", { error: null }));

app.post("/login", (req, res) => {
  const { admission_no, surname, student_class } = req.body;
  if (!admission_no?.trim() || !surname?.trim() || !student_class) {
    return res.status(400).render("login", {
      error: "Please enter your admission number, surname and class, then try again.",
    });
  }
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
          error: "The details entered do not match a student record. Check your admission number, uppercase surname and class, then try logging in again.",
        });
    }
  );
});

app.get("/dashboard", (req, res) => {
  if (!req.session.student) return res.redirect("/");
  const student = req.session.student;
  const offeredSubjects = JSON.parse(student.subjects || "[]");
  const level = subjectLevelForClass(student.class);
  db.all(
    `SELECT subject, paper_id FROM active_exams WHERE class = ? AND is_active = 1`,
    [student.class],
    (err, activeRows) => {
      if (err) {
        console.error("Student active exam list load failed:", err);
        return res.status(500).send("Unable to load available examinations.");
      }
      const activePapers = (activeRows || []).map((row) => ({
        subject: row.subject,
        paperId: row.paper_id,
      }));
      db.all(
        `SELECT subject, paper_id FROM completed_exams WHERE admission_no = ? AND class = ?`,
        [student.admission_no, student.class],
        (err, doneRows) => {
          if (err) {
            console.error("Student completed exam list load failed:", err);
            return res.status(500).send("Unable to load completed examinations.");
          }
          const finishedPaperIds = new Set(
            (doneRows || []).map((row) => row.paper_id).filter(Boolean)
          );
          const legacyFinishedSubjects = new Set(
            (doneRows || []).filter((row) => !row.paper_id)
              .map((row) => row.subject.toLocaleLowerCase())
          );
          db.all(
            `SELECT name FROM subject_catalog WHERE level_category = ?`,
            [level],
            (catalogErr, catalogRows) => {
              if (catalogErr) {
                console.error("Student class subject list load failed:", catalogErr);
                return res.status(500).send("Unable to load subjects for your class.");
              }
              const normalizedOffered = new Set(
                offeredSubjects.map((subject) => String(subject).toLocaleLowerCase())
              );
              const registeredSubjects = new Set(
                catalogRows.map((row) => row.name.toLocaleLowerCase())
              );
              const eligiblePapers = activePapers.filter(({ subject, paperId }) => {
                const normalized = subject.toLocaleLowerCase();
                return normalizedOffered.has(normalized) &&
                  registeredSubjects.has(normalized) &&
                  !legacyFinishedSubjects.has(normalized) &&
                  !finishedPaperIds.has(paperId);
              });
              db.all(
                `SELECT subject, duration_ms, paper_id FROM exam_attempts
                 WHERE admission_no = ? AND class = ?`,
                [student.admission_no, student.class],
                (attemptErr, attemptRows) => {
                  if (attemptErr) {
                    console.error("Student exam progress load failed:", attemptErr);
                    return res.status(500).send("Unable to load your examination progress.");
                  }
                  const attemptBySubject = new Map(
                    attemptRows.map((attempt) => [attempt.subject.toLocaleLowerCase(), attempt])
                  );
                  const availableExams = eligiblePapers.map(({ subject, paperId }) => {
                    const savedAttempt = attemptBySubject.get(subject.toLocaleLowerCase());
                    const attempt = savedAttempt?.paper_id === paperId ? savedAttempt : null;
                    try {
                      const paper = loadExamPaper(student.class, subject, null, paperId);
                      return {
                        subject,
                        paperId,
                        term: paper.examData.term || examTermFromFilename(paper.fileName),
                        durationMinutes: attempt
                          ? attempt.duration_ms / 60000
                          : paper.durationMinutes,
                        hasAttempt: Boolean(attempt),
                      };
                    } catch (paperErr) {
                      console.error(
                        `Student dashboard exam paper lookup failed for ${student.class} ${subject}:`,
                        paperErr
                      );
                      return { subject, paperId, unavailable: true };
                    }
                  });
                  res.render("dashboard", { student, availableExams });
                }
              );
            }
          );
        }
      );
    }
  );
});

app.get("/logout", (req, res) => {
  req.session.destroy(() => res.redirect("/"));
});

app.post("/api/save-answers", async (req, res) => {
  if (!req.session.student) {
    return res.status(401).json({
      success: false,
      code: "LOGIN_REQUIRED",
      message: "Your student session has ended.",
      action: "Return to the login page and log in again.",
    });
  }

  const { subject, studentAnswers, flags = [], currentIndex = 0 } = req.body;
  if (typeof subject !== "string" || !subject.trim()) {
    return res.status(400).json({
      success: false,
      code: "INVALID_SUBJECT",
      message: "The examination subject is missing.",
      action: "Return to the dashboard and reopen the correct examination.",
    });
  }
  const student = req.session.student;
  const studentClass = student.class;

  if (!studentAnswers || typeof studentAnswers !== "object" || Array.isArray(studentAnswers)) {
    return res.status(400).json({
      success: false,
      code: "INVALID_ANSWERS",
      message: "The saved answer data is not in the expected format.",
      action: "Return to the examination and select each answer again.",
    });
  }

  if (!Array.isArray(flags) || flags.some((index) => !Number.isSafeInteger(index) || index < 0)) {
    return res.status(400).json({
      success: false,
      code: "INVALID_FLAGS",
      message: "The saved question flags are not in the expected format.",
      action: "Keep the examination open and try selecting the flag again.",
    });
  }
  if (!Number.isSafeInteger(currentIndex) || currentIndex < 0) {
    return res.status(400).json({
      success: false,
      code: "INVALID_CURRENT_QUESTION",
      message: "The current question position is invalid.",
      action: "Return to the examination and select a question from the navigator.",
    });
  }

  try {
    const savedAt = Date.now();
    const update = await runDb(
      `UPDATE exam_attempts
       SET answers = ?, flags = ?, current_index = ?, updated_at = ?
       WHERE admission_no = ? AND class = ? AND subject = ? COLLATE NOCASE
         AND started_at + duration_ms > ?`,
      [
        JSON.stringify(studentAnswers),
        JSON.stringify(flags),
        currentIndex,
        savedAt,
        student.admission_no,
        studentClass,
        subject,
        savedAt,
      ]
    );
    if (update.changes) {
      req.session[`answers_${subject}_${studentClass}`] = studentAnswers;
      req.session[`flags_${subject}_${studentClass}`] = flags;
      return res.json({ success: true });
    }

    const attempt = await getDb(
      `SELECT started_at, duration_ms, paper_id FROM exam_attempts
       WHERE admission_no = ? AND class = ? AND subject = ? COLLATE NOCASE`,
      [student.admission_no, studentClass, subject]
    );
    if (attempt && Date.now() >= attempt.started_at + attempt.duration_ms) {
      await finalizeExamAttempt(student.admission_no, studentClass, subject);
      return res.status(403).json({
        success: false,
        code: "EXAM_EXPIRED",
        message: "The examination deadline has passed. Only answers saved before the deadline were submitted.",
        action: "Return to the dashboard to view your examination status.",
      });
    }
    const activeExam = await getDb(
      `SELECT paper_id FROM active_exams
       WHERE subject = ? COLLATE NOCASE AND class = ? AND is_active = 1`,
      [subject, studentClass]
    );
    const completionPaperId = attempt?.paper_id || activeExam?.paper_id || null;
    const completed = await getDb(
      `SELECT 1 FROM completed_exams
       WHERE admission_no = ? AND subject = ? COLLATE NOCASE AND class = ?
         AND (paper_id = ? OR paper_id IS NULL)`,
      [student.admission_no, subject, studentClass, completionPaperId]
    );
    if (completed) {
      return res.status(409).json({
        success: false,
        code: "ALREADY_SUBMITTED",
        message: "This examination has already been submitted.",
        action: "Return to the student dashboard.",
      });
    }
    return res.status(403).json({
      success: false,
      code: "EXAM_ATTEMPT_NOT_FOUND",
      message: "This examination progress record could not be found.",
      action: "Return to the dashboard and reopen the examination.",
    });
  } catch (error) {
    console.error("Student exam progress save failed:", error);
    return res.status(500).json({
      success: false,
      code: "PROGRESS_SAVE_FAILED",
      message: "Your answers and flags could not be saved to the examination record.",
      action: "Keep the examination open and restore the network connection before continuing.",
    });
  }
});

app.post("/submit-results", async (req, res) => {
  if (!req.session.student) {
    return res.status(401).json({
      success: false,
      code: "LOGIN_REQUIRED",
      message: "Your student login session has ended.",
      action: "Return to the login page and log in again.",
    });
  }

  const { subject, studentAnswers } = req.body;
  const student = req.session.student;
  const studentClass = student.class;
  if (typeof subject !== "string" || !subject.trim()) {
    return res.status(400).json({
      success: false,
      code: "INVALID_SUBJECT",
      message: "The examination subject is missing.",
      action: "Return to the dashboard and reopen the correct examination.",
    });
  }

  let offeredSubjects;
  try {
    offeredSubjects = JSON.parse(student.subjects || "[]");
  } catch (error) {
    console.error("Student subject list is invalid during submission:", error);
    return res.status(500).json({
      success: false,
      code: "STUDENT_RECORD_INVALID",
      message: "Your subject registration could not be verified.",
      action: "Contact the administrator before retrying.",
    });
  }
  if (!Array.isArray(offeredSubjects) ||
      !offeredSubjects.some((name) => subjectNamesMatch(name, subject))) {
    return res.status(403).json({
      success: false,
      code: "SUBJECT_NOT_OFFERED",
      message: "This subject is not assigned to your student record.",
      action: "Contact the administrator to confirm your subject registration.",
    });
  }

  try {
    const attempt = await getDb(
      `SELECT started_at, duration_ms, paper_id FROM exam_attempts
       WHERE admission_no = ? AND class = ? AND subject = ? COLLATE NOCASE`,
      [student.admission_no, studentClass, subject]
    );
    if (!attempt) {
      const activeExam = await getDb(
        `SELECT paper_id FROM active_exams
         WHERE subject = ? COLLATE NOCASE AND class = ? AND is_active = 1`,
        [subject, studentClass]
      );
      const completionPaperId = activeExam?.paper_id || null;
      const completed = await getDb(
        `SELECT 1 FROM completed_exams
         WHERE admission_no = ? AND subject = ? COLLATE NOCASE AND class = ?
           AND (paper_id = ? OR paper_id IS NULL)`,
        [student.admission_no, subject, studentClass, completionPaperId]
      );
      if (completed) {
        return res.status(409).json({
          success: false,
          code: "ALREADY_SUBMITTED",
          message: "This examination already has a saved submission.",
          action: "Return to the student dashboard.",
        });
      }
      return res.status(403).json({
        success: false,
        code: "EXAM_NOT_STARTED",
        message: "This examination was not started from the student dashboard.",
        action: "Return to the dashboard and start the examination again.",
      });
    }

    if (Date.now() >= attempt.started_at + attempt.duration_ms) {
      const result = await finalizeExamAttempt(student.admission_no, studentClass, subject);
      if (result?.score !== undefined) {
        delete req.session[`start_${subject}_${studentClass}`];
        delete req.session[`duration_${subject}`];
        return res.json({ success: true, score: result.score, automatic: true });
      }
      return res.status(409).json({
        success: false,
        code: "ALREADY_SUBMITTED",
        message: "This examination has already been finalized.",
        action: "Return to the student dashboard.",
      });
    }

    if (!studentAnswers || typeof studentAnswers !== "object" || Array.isArray(studentAnswers)) {
      return res.status(400).json({
        success: false,
        code: "INVALID_ANSWERS",
        message: "The submitted answer data is not in the expected format.",
        action: "Return to the examination and review your selected answers.",
      });
    }

    const activeExam = await getDb(
      `SELECT is_active FROM active_exams WHERE subject = ? COLLATE NOCASE AND class = ?`,
      [subject, studentClass]
    );
    if (!activeExam || activeExam.is_active !== 1) {
      return res.status(403).json({
        success: false,
        code: "EXAM_INACTIVE",
        message: "This examination is not currently active.",
        action: "Return to the dashboard and contact the administrator.",
      });
    }

    const submittedAt = Date.now();
    const save = await runDb(
      `UPDATE exam_attempts SET answers = ?, updated_at = ?
       WHERE admission_no = ? AND class = ? AND subject = ? COLLATE NOCASE
         AND started_at + duration_ms > ?`,
      [
        JSON.stringify(studentAnswers),
        submittedAt,
        student.admission_no,
        studentClass,
        subject,
        submittedAt,
      ]
    );
    if (!save.changes) {
      const result = await finalizeExamAttempt(student.admission_no, studentClass, subject);
      if (result?.score !== undefined) {
        return res.json({ success: true, score: result.score, automatic: true });
      }
      return res.status(409).json({
        success: false,
        code: "ALREADY_SUBMITTED",
        message: "This examination has already been finalized.",
        action: "Return to the student dashboard.",
      });
    }

    const result = await finalizeExamAttempt(student.admission_no, studentClass, subject);
    if (result?.score === undefined) {
      return res.status(409).json({
        success: false,
        code: "ALREADY_SUBMITTED",
        message: "This examination has already been finalized.",
        action: "Return to the student dashboard.",
      });
    }
    delete req.session[`start_${subject}_${studentClass}`];
    delete req.session[`duration_${subject}`];
    delete req.session[`answers_${subject}_${studentClass}`];
    delete req.session[`flags_${subject}_${studentClass}`];
    return res.json({ success: true, score: result.score });
  } catch (error) {
    console.error("Exam submission processing failed:", error);
    return res.status(500).json({
      success: false,
      code: "SUBMISSION_PROCESS_FAILED",
      message: "The server could not finalize the examination.",
      action: "Keep this page open and retry. Contact the administrator if the problem continues.",
    });
  }
});
// --- ADMIN CONTROL API ---

// 2. Check Student Finished Exams

app.get("/admin/live", requireSuperadminPage, (req, res) => {
  res.render("admin_live", { user: req.session.teacher });
});

app.get("/admin/student-status/:adm", requireSuperadmin, (req, res) => {
  const adm = req.params.adm;

  db.all(
    `SELECT subject, class FROM completed_exams WHERE admission_no = ?`,
    [adm],
    (err, rows) => {
      if (err) return res.status(500).json({ error: "DB Error" });
      res.json({
        finishedExams: rows.map((row) => row.subject),
        submissions: rows.map((row) => ({ subject: row.subject, class: row.class })),
      });
    }
  );
});

app.get("/admin/api/submitted-students", requireSuperadmin, (req, res) => {
  const rescueCutoff = new Date(Date.now() - STUDENT_RESCUE_WINDOW_MS)
    .toISOString()
    .slice(0, 19)
    .replace("T", " ");
  db.all(
    `SELECT completed_exams.admission_no,
            students.surname,
            students.class AS student_class,
            completed_exams.class AS exam_class,
            completed_exams.subject,
            recent_result.paper_term
     FROM completed_exams
     LEFT JOIN students ON students.admission_no = completed_exams.admission_no
     INNER JOIN (
       SELECT admission_no, subject, class, paper_id,
              MAX(timestamp) AS submitted_at, MAX(paper_term) AS paper_term
       FROM results
       GROUP BY admission_no, subject, class, paper_id
     ) AS recent_result
       ON recent_result.admission_no = completed_exams.admission_no
      AND recent_result.subject = completed_exams.subject COLLATE NOCASE
      AND recent_result.class = completed_exams.class
      AND (recent_result.paper_id = completed_exams.paper_id
           OR (recent_result.paper_id IS NULL AND completed_exams.paper_id IS NULL))
     WHERE datetime(recent_result.submitted_at) >= datetime(?)
     ORDER BY students.surname COLLATE NOCASE,
              completed_exams.admission_no COLLATE NOCASE,
              completed_exams.class,
              completed_exams.subject COLLATE NOCASE`,
    [rescueCutoff],
    (err, rows) => {
      if (err) {
        console.error("Submitted student list load failed:", err);
        return res.status(500).json({ error: "Unable to load submitted student records." });
      }

      const studentsByAdmission = new Map();
      rows.forEach((row) => {
        if (!studentsByAdmission.has(row.admission_no)) {
          studentsByAdmission.set(row.admission_no, {
            admission_no: row.admission_no,
            surname: row.surname || "Student record unavailable",
            class: row.student_class || "—",
            finishedExams: [],
          });
        }
        studentsByAdmission.get(row.admission_no).finishedExams.push({
          subject: row.subject,
          class: row.exam_class || row.student_class || "—",
          term: row.paper_term,
        });
      });
      res.json([...studentsByAdmission.values()]);
    }
  );
});

// 3. Reset Student (Delete Result & Completed Record)
app.post("/admin/reset-student", requireSuperadmin, async (req, res) => {
  const { admission_no, subject, class: examClass } = req.body;
  if (!admission_no || !subject || !subjectLevelForClass(examClass)) {
    return res.status(400).json({
      success: false,
      message: "Choose a student's submitted subject and its class before clearing the result.",
    });
  }

  try {
    await runDb("BEGIN IMMEDIATE");
    await runDb(
      `DELETE FROM completed_exams
       WHERE admission_no = ? AND subject = ? COLLATE NOCASE AND class = ?`,
      [admission_no, subject, examClass]
    );
    await runDb(
      `DELETE FROM results
       WHERE admission_no = ? AND subject = ? COLLATE NOCASE AND class = ?`,
      [admission_no, subject, examClass]
    );
    await runDb(
      `DELETE FROM exam_attempts
       WHERE admission_no = ? AND subject = ? COLLATE NOCASE AND class = ?`,
      [admission_no, subject, examClass]
    );
    await runDb("COMMIT");
    res.json({ success: true });
  } catch (error) {
    try {
      await runDb("ROLLBACK");
    } catch (rollbackError) {
      console.error("Student submission reset rollback failed:", rollbackError);
    }
    console.error("Student submission reset failed:", error);
    res.status(500).json({
      success: false,
      message: "The student submission could not be cleared.",
    });
  }
});

app.post("/api/ping", async (req, res) => {
  const student = req.session.student;
  if (!student) return res.sendStatus(401);

  const { subject } = req.body;
  if (typeof subject !== "string" || !subject.trim()) {
    return res.status(400).json({ success: false, message: "The examination subject is missing." });
  }

  try {
    const attempt = await getDb(
      `SELECT started_at, duration_ms FROM exam_attempts
       WHERE admission_no = ? AND class = ? AND subject = ? COLLATE NOCASE`,
      [student.admission_no, student.class, subject]
    );
    if (!attempt) {
      return res.status(409).json({ success: false, code: "EXAM_NOT_ACTIVE" });
    }
    const now = Date.now();
    if (now >= attempt.started_at + attempt.duration_ms) {
      await finalizeExamAttempt(student.admission_no, student.class, subject);
      return res.status(409).json({ success: false, code: "EXAM_EXPIRED" });
    }

    await runDb(
      `INSERT INTO active_sessions
       (admission_no, surname, subject, lastSeen, class, status)
       VALUES (?, ?, ?, ?, ?, 'active')
       ON CONFLICT(admission_no) DO UPDATE SET
         surname = excluded.surname,
         subject = excluded.subject,
         lastSeen = excluded.lastSeen,
         class = excluded.class,
         status = 'active'`,
      [student.admission_no, student.surname, subject, now, student.class]
    );
    return res.sendStatus(200);
  } catch (error) {
    console.error("Student examination heartbeat failed:", error);
    return res.status(500).json({ success: false, message: "The live session heartbeat could not be recorded." });
  }
});

app.get("/admin/api/live-status", requireSuperadmin, async (req, res) => {
  const now = Date.now();
  try {
    const rows = await allDb(
      `SELECT s.admission_no,
              s.surname,
              s.subject AS current_subject,
              s.lastSeen,
              CASE
                WHEN s.status = 'completed' OR c.admission_no IS NOT NULL THEN 'Completed'
                WHEN a.admission_no IS NULL OR s.lastSeen < ? THEN 'Disconnected'
                ELSE 'Active'
              END AS status
       FROM active_sessions AS s
       LEFT JOIN exam_attempts AS a
         ON a.admission_no = s.admission_no
        AND a.class = s.class
        AND a.subject = s.subject COLLATE NOCASE
       LEFT JOIN completed_exams AS c
         ON c.admission_no = s.admission_no
        AND c.class = s.class
        AND c.subject = s.subject COLLATE NOCASE
       WHERE s.lastSeen >= ?
       ORDER BY CASE
                  WHEN s.status = 'completed' OR c.admission_no IS NOT NULL THEN 2
                  WHEN a.admission_no IS NULL OR s.lastSeen < ? THEN 1
                  ELSE 0
                END,
                s.lastSeen DESC`,
      [
        now - LIVE_SESSION_TIMEOUT_MS,
        now - 30 * 60 * 1000,
        now - LIVE_SESSION_TIMEOUT_MS,
      ]
    );
    return res.json(rows);
  } catch (error) {
    console.error("Live status query failed:", error);
    return res.status(500).json({ error: "Unable to load live student activity." });
  }
});

// --- EXCEL FOLDER SAVER ---
app.post("/admin/save-excel-to-folder", requireSuperadmin, async (req, res) => {

  const { term, class: studentClass, subject, data } = req.body;
  if (!["First_term", "Second_term", "Third_term"].includes(term) ||
      !Array.isArray(data)) {
    return res.status(400).json({
      success: false,
      message: "Choose a valid term and load the class results before exporting.",
    });
  }

  ensureSubjectForClass(studentClass, subject, async (subjectErr, isRegistered) => {
    if (subjectErr) {
      console.error("Report export subject validation failed:", subjectErr);
      return res.status(500).json({
        success: false,
        message: "The subject could not be verified.",
      });
    }
    if (!isRegistered) {
      return res.status(400).json({
        success: false,
        message: "Choose a subject registered for the selected class before exporting.",
      });
    }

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
      { header: "Admission_no", key: "admission_no", width: 20 },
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
    const fileName = `${term}_${studentClass}_${subject.trim().replace(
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
});

app.get("/start-exam/:subject", (req, res) => {
  if (!req.session.student) return res.redirect("/");

  const subject = req.params.subject;
  const requestedPaperId = req.query.paperId;
  const studentClass = req.session.student.class;
  const offeredSubjects = JSON.parse(req.session.student.subjects || "[]");
  if (!Array.isArray(offeredSubjects) || !offeredSubjects.some((name) => subjectNamesMatch(name, subject))) {
    return res.status(403).send("This subject is not offered to you.");
  }

  ensureSubjectForClass(studentClass, subject, (subjectErr, isRegistered) => {
    if (subjectErr) {
      console.error("Student exam subject validation failed:", subjectErr);
      return res.status(500).send("Unable to verify this examination subject.");
    }
    if (!isRegistered) return res.status(403).send("This subject is no longer registered for your class.");

    db.get(
      `SELECT is_active, paper_id FROM active_exams WHERE subject = ? COLLATE NOCASE AND class = ?`,
      [subject, studentClass],
      (activeErr, activeExam) => {
        if (activeErr) return res.status(500).send("Internal Server Error");
        if (!activeExam || activeExam.is_active !== 1) return res.status(403).send("This examination is not active.");
        if (requestedPaperId && requestedPaperId !== activeExam.paper_id) {
          return res.status(403).send("This examination paper is no longer active.");
        }
        db.get(
          `SELECT 1 FROM completed_exams
           WHERE admission_no = ? AND subject = ? COLLATE NOCASE AND class = ?
             AND (paper_id = ? OR paper_id IS NULL)`,
          [req.session.student.admission_no, subject, studentClass, activeExam.paper_id],
          (completedErr, completed) => {
            if (completedErr) return res.status(500).send("Internal Server Error");
            if (completed) return res.status(409).send("This examination has already been submitted.");
            serveExam(activeExam.paper_id);
          }
        );
      }
    );
  });

  function serveExam(paperId) {
    let paper;
    try {
      paper = loadExamPaper(studentClass, subject, null, paperId);
    } catch (err) {
      console.error("Student exam paper load failed:", err);
      return res.status(500).send("The examination paper could not be loaded. Contact the administrator.");
    }

    const now = Date.now();
    const durationMs = paper.durationMinutes * 60 * 1000;
    const student = req.session.student;
    db.run(
      `INSERT OR IGNORE INTO exam_attempts
       (admission_no, class, subject, started_at, duration_ms, answers, flags, updated_at,
        paper_snapshot, paper_filename, paper_term, paper_id)
       VALUES (?, ?, ?, ?, ?, '{}', '[]', ?, ?, ?, ?, ?)`,
      [
        student.admission_no,
        studentClass,
        subject,
        now,
        durationMs,
        now,
        createPaperSnapshot(paper),
        paper.fileName,
        paper.examData.term || examTermFromFilename(paper.fileName),
        paperId || paper.examData.paperId || null,
      ],
      (insertErr) => {
        if (insertErr) {
          console.error("Student exam attempt creation failed:", insertErr);
          return res.status(500).send("Unable to start or resume this examination.");
        }
        db.get(
          `SELECT started_at, duration_ms, answers, flags, current_index, updated_at,
                  paper_snapshot, paper_filename, paper_term
           FROM exam_attempts
           WHERE admission_no = ? AND class = ? AND subject = ? COLLATE NOCASE`,
          [student.admission_no, studentClass, subject],
          (attemptErr, attempt) => {
            if (attemptErr || !attempt) {
              console.error("Student exam attempt load failed:", attemptErr || "Attempt record missing.");
              return res.status(500).send("Unable to load your examination progress.");
            }

            let savedAnswers;
            let savedFlags;
            try {
              savedAnswers = JSON.parse(attempt.answers || "{}");
              savedFlags = JSON.parse(attempt.flags || "[]");
            } catch (progressErr) {
              console.error("Student exam progress data is invalid:", progressErr);
              return res.status(500).send("Your saved examination progress could not be read. Contact the administrator.");
            }

            const timeLeftMs = Math.max(
              0,
              attempt.duration_ms - (Date.now() - attempt.started_at)
            );
            if (timeLeftMs === 0) {
              finalizeExamAttempt(student.admission_no, studentClass, subject)
                .then(() => res.redirect("/dashboard"))
                .catch((finalizeErr) => {
                  console.error("Expired examination could not be finalized on resume:", finalizeErr);
                  res.status(500).send("Your expired examination could not be finalized. Contact the administrator.");
                });
              return;
            }

            let questionSource = paper.examData.questions;
            if (attempt.paper_snapshot) {
              try {
                const snapshot = JSON.parse(attempt.paper_snapshot);
                if (!Array.isArray(snapshot.questions) || !snapshot.questions.length) {
                  throw new Error("The stored exam paper snapshot has no questions.");
                }
                questionSource = snapshot.questions;
              } catch (snapshotError) {
                console.error("Student exam paper snapshot load failed:", snapshotError);
                return res.status(500).send("Your saved examination paper could not be loaded.");
              }
            }
            const safeQuestions = questionSource.map(({ text, options, image }) => ({
              text,
              options,
              image: image || "",
            }));
            db.run(
              `INSERT INTO active_sessions
               (admission_no, surname, subject, lastSeen, class, status)
               VALUES (?, ?, ?, ?, ?, 'active')
               ON CONFLICT(admission_no) DO UPDATE SET
                 surname = excluded.surname,
                 subject = excluded.subject,
                 lastSeen = excluded.lastSeen,
                 class = excluded.class,
                 status = 'active'`,
              [student.admission_no, student.surname, subject, Date.now(), studentClass],
              (sessionErr) => {
                if (sessionErr) {
                  console.error("Live exam session creation failed:", sessionErr);
                  return res.status(500).send("Unable to create the live examination session.");
                }
                req.session[`start_${subject}_${studentClass}`] = attempt.started_at;
                req.session[`duration_${subject}`] = attempt.duration_ms;
                req.session[`answers_${subject}_${studentClass}`] = savedAnswers;
                req.session[`flags_${subject}_${studentClass}`] = savedFlags;
                res.render("exam", {
                  student,
                  timeLeft: timeLeftMs,
                  savedAnswers,
                  savedFlags,
                  savedCurrentIndex: attempt.current_index,
                  progressUpdatedAt: attempt.updated_at,
                  exam: {
                    subject,
                    questions: safeQuestions,
                    duration: paper.durationMinutes,
                  },
                });
              }
            );
          }
        );
      }
    );
  }
});

app.use((err, req, res, next) => {
  if (err instanceof SyntaxError && err.status === 400 && "body" in err) {
    return res.status(400).json({ success: false, message: "Invalid JSON request." });
  }
  if (err instanceof multer.MulterError || err.message === "Only JPG, PNG and WEBP images are allowed") {
    return res.status(400).json({ success: false, message: err.message });
  }
  console.error("Unhandled application error:", err);
  res.status(500).json({ success: false, message: "Internal server error." });
});

ensureStaffSchema()
  .then(() => ensureCompletedExamsSchema())
  .then(() => ensureSubjectSchema())
  .then(() => ensureActiveSessionsSchema())
  .then(() => ensureAssessmentEvidenceSchema())
  .then(() => ensureExamPapersSchema())
  .then(() => ensureTermAwareExamSchema())
  .then(() => {
    app.listen(serverPort, "0.0.0.0", () => {
      console.log(`🚀 CBT V2 LIVE on LAN port ${serverPort}`);
    });
    finalizeExpiredExamAttempts().catch((error) => {
      console.error("Startup expired-examination scan failed:", error);
    });
    const finalizationTimer = setInterval(() => {
      finalizeExpiredExamAttempts().catch((error) => {
        console.error("Expired-examination scan failed:", error);
      });
    }, 5000);
    finalizationTimer.unref();
  })
  .catch((err) => {
    console.error("Staff account database migration failed; server was not started:", err);
    db.close((closeErr) => {
      if (closeErr) console.error("Database close failed after migration error:", closeErr);
      process.exitCode = 1;
    });
  });
