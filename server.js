const path = require("path");
require("dotenv").config();
const express = require("express");
const session = require("express-session");
const bcrypt = require("bcryptjs");
const helmet = require("helmet");
const sqlite3 = require("sqlite3").verbose();
const fs = require("fs");
const multer = require("multer");
const XLSX = require("xlsx");
const crypto = require("crypto");
const nodemailer = require("nodemailer");
const { exec } = require("child_process");

const app = express();
const db = new sqlite3.Database(path.join(__dirname, "students.db"));

app.use(helmet({ contentSecurityPolicy: false }));
app.use(express.json());
app.use(session({
  name: "svpp_session",
  secret: process.env.SESSION_SECRET || "change-this-session-secret",
  resave: false,
  saveUninitialized: false,
  cookie: { httpOnly: true, sameSite: "lax", maxAge: 8 * 60 * 60 * 1000 }
}));

const uploadsDir = path.join(__dirname, "uploads");
if (!fs.existsSync(uploadsDir)) fs.mkdirSync(uploadsDir);

const materialUpload = multer({
  storage: multer.diskStorage({
    destination: uploadsDir,
    filename(req, file, callback) {
      const safeName = file.originalname.replace(/[^a-zA-Z0-9._-]/g, "_");
      callback(null, `${Date.now()}-${safeName}`);
    }
  }),
  limits: { fileSize: 20 * 1024 * 1024 },
  fileFilter(req, file, callback) {
    const allowed = ["application/pdf", "application/msword",
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      "application/vnd.ms-powerpoint",
      "application/vnd.openxmlformats-officedocument.presentationml.presentation"];
    callback(null, allowed.includes(file.mimetype));
  }
});

const studentImportUpload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 10 * 1024 * 1024 },
  fileFilter(req, file, callback) {
    const allowedExtensions = [".csv", ".xls", ".xlsx"];
    const extension = path.extname(file.originalname).toLowerCase();
    callback(null, allowedExtensions.includes(extension));
  }
});

db.run(`
  CREATE TABLE IF NOT EXISTS students (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    roll TEXT NOT NULL UNIQUE,
    email TEXT NOT NULL UNIQUE,
    phone TEXT NOT NULL,
    dept TEXT NOT NULL,
    password_hash TEXT NOT NULL,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  )
`);

db.run(`
  CREATE TABLE IF NOT EXISTS staff (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    username TEXT NOT NULL UNIQUE,
    password_hash TEXT NOT NULL,
    role TEXT NOT NULL CHECK(role IN ('admin', 'faculty')),
    dept TEXT NOT NULL,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  )
`);

db.run(`
  CREATE TABLE IF NOT EXISTS attendance (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    student_id INTEGER NOT NULL,
    semester INTEGER NOT NULL,
    subject TEXT NOT NULL,
    attendance_date TEXT NOT NULL,
    status TEXT NOT NULL CHECK(status IN ('present', 'absent')),
    recorded_by INTEGER,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
    UNIQUE(student_id, subject, attendance_date),
    FOREIGN KEY(student_id) REFERENCES students(id),
    FOREIGN KEY(recorded_by) REFERENCES staff(id)
  )
`);

db.run(`
  CREATE TABLE IF NOT EXISTS study_materials (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    department TEXT NOT NULL DEFAULT 'CSE',
    semester INTEGER NOT NULL,
    subject TEXT NOT NULL,
    title TEXT NOT NULL,
    file_name TEXT NOT NULL,
    stored_name TEXT NOT NULL,
    mime_type TEXT NOT NULL,
    file_size INTEGER NOT NULL,
    uploaded_by INTEGER,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY(uploaded_by) REFERENCES staff(id)
  )
`);

db.run(`
  CREATE TABLE IF NOT EXISTS previous_papers (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    department TEXT NOT NULL DEFAULT 'CSE',
    semester INTEGER NOT NULL,
    subject TEXT NOT NULL,
    title TEXT NOT NULL,
    year INTEGER,
    file_name TEXT NOT NULL,
    stored_name TEXT NOT NULL,
    mime_type TEXT NOT NULL,
    file_size INTEGER NOT NULL,
    uploaded_by INTEGER,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY(uploaded_by) REFERENCES staff(id)
  )
`);

db.run(`
  CREATE TABLE IF NOT EXISTS timetables (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    department TEXT NOT NULL,
    semester INTEGER NOT NULL,
    day TEXT NOT NULL,
    period TEXT NOT NULL,
    start_time TEXT,
    end_time TEXT,
    subject TEXT NOT NULL,
    faculty_name TEXT,
    room TEXT,
    created_by INTEGER,
    updated_at DATETIME DEFAULT CURRENT_TIMESTAMP,
    UNIQUE(department, semester, day, period),
    FOREIGN KEY(created_by) REFERENCES staff(id)
  )
`);

db.run(`
  CREATE TABLE IF NOT EXISTS password_reset_tokens (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    account_type TEXT NOT NULL CHECK(account_type IN ('student', 'staff')),
    account_id INTEGER NOT NULL,
    token_hash TEXT NOT NULL UNIQUE,
    expires_at DATETIME NOT NULL,
    used INTEGER NOT NULL DEFAULT 0,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  )
`);

db.run(`
  CREATE TABLE IF NOT EXISTS password_reset_otps (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    account_type TEXT NOT NULL CHECK(account_type IN ('student', 'staff')),
    account_id INTEGER NOT NULL,
    otp_hash TEXT NOT NULL,
    expires_at DATETIME NOT NULL,
    used INTEGER NOT NULL DEFAULT 0,
    verified INTEGER NOT NULL DEFAULT 0,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  )
`);

db.run(`
  CREATE TABLE IF NOT EXISTS results (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    student_id INTEGER NOT NULL,
    semester INTEGER NOT NULL,
    subject TEXT NOT NULL,
    internal_marks INTEGER NOT NULL,
    external_marks INTEGER NOT NULL,
    total_marks INTEGER NOT NULL,
    grade TEXT NOT NULL,
    status TEXT NOT NULL CHECK(status IN ('PASS', 'FAIL')),
    recorded_by INTEGER,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
    UNIQUE(student_id, semester, subject),
    FOREIGN KEY(student_id) REFERENCES students(id),
    FOREIGN KEY(recorded_by) REFERENCES staff(id)
  )
`);

db.run(`
  CREATE TABLE IF NOT EXISTS student_fees (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    student_id INTEGER NOT NULL UNIQUE,
    semester INTEGER NOT NULL DEFAULT 1,
    total_fee INTEGER NOT NULL DEFAULT 0,
    paid_fee INTEGER NOT NULL DEFAULT 0,
    due_date TEXT,
    receipt_no TEXT,
    remarks TEXT,
    updated_by INTEGER,
    updated_at DATETIME DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY(student_id) REFERENCES students(id),
    FOREIGN KEY(updated_by) REFERENCES staff(id)
  )
`);

function dbGet(sql, params = []) {
  return new Promise((resolve, reject) => {
    db.get(sql, params, (error, row) => error ? reject(error) : resolve(row));
  });
}

function dbRun(sql, params = []) {
  return new Promise((resolve, reject) => {
    db.run(sql, params, function(error) {
      error ? reject(error) : resolve(this);
    });
  });
}

function dbAll(sql, params = []) {
  return new Promise((resolve, reject) => {
    db.all(sql, params, (error, rows) => error ? reject(error) : resolve(rows));
  });
}

async function migrateStudyMaterialsDepartment() {
  const columns = await dbAll("PRAGMA table_info(study_materials)");
  if (!columns.some(column => column.name === "department")) {
    await dbRun("ALTER TABLE study_materials ADD COLUMN department TEXT NOT NULL DEFAULT 'CSE'");
  }
}

migrateStudyMaterialsDepartment().catch(error =>
  console.error("Could not migrate study material departments:", error)
);

async function migratePreviousPapersDepartment() {
  const columns = await dbAll("PRAGMA table_info(previous_papers)");
  if (!columns.some(column => column.name === "department")) {
    await dbRun("ALTER TABLE previous_papers ADD COLUMN department TEXT NOT NULL DEFAULT 'CSE'");
  }
}

migratePreviousPapersDepartment().catch(error =>
  console.error("Could not migrate previous paper departments:", error)
);

function escapeHtml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

async function seedStaff() {
  const adminUsername = process.env.ADMIN_USERNAME || "admin";
  const adminPassword = process.env.ADMIN_PASSWORD || "Admin@123";
  const facultyUsername = process.env.FACULTY_USERNAME || "faculty";
  const facultyPassword = process.env.FACULTY_PASSWORD || "Faculty@123";

  const [adminHash, facultyHash] = await Promise.all([
    bcrypt.hash(adminPassword, 12),
    bcrypt.hash(facultyPassword, 12)
  ]);

  await dbRun(
    "INSERT OR IGNORE INTO staff (name, username, password_hash, role, dept) VALUES (?, ?, ?, 'admin', 'Administration')",
    ["SVPP Administrator", adminUsername, adminHash]
  );
  await dbRun(
    "INSERT OR IGNORE INTO staff (name, username, password_hash, role, dept) VALUES (?, ?, ?, 'faculty', 'CSE')",
    ["SVPP Faculty", facultyUsername, facultyHash]
  );

  if (!process.env.ADMIN_PASSWORD || !process.env.FACULTY_PASSWORD) {
    console.log("Development staff accounts: admin / Admin@123 and faculty / Faculty@123");
  }
}

seedStaff().catch(error => console.error("Could not seed staff accounts:", error));

function requireLogin(req, res, next) {
  if (!req.session.studentId && !req.session.staffId) {
    return res.status(401).json({ error: "Please login first." });
  }
  next();
}

app.post("/api/register", async (req, res) => {
  const { name, roll, email, phone, dept, password } = req.body;
  if (!name || !roll || !email || !phone || !dept || !password) {
    return res.status(400).json({ error: "Please fill all fields." });
  }
  if (!/^[0-9]{10}$/.test(phone)) {
    return res.status(400).json({ error: "Enter valid 10 digit phone number." });
  }
  if (password.length < 6) {
    return res.status(400).json({ error: "Password must be minimum 6 characters." });
  }

  try {
    const normalizedRoll = roll.trim().toUpperCase();
    const normalizedEmail = email.trim().toLowerCase();
    const existing = await dbGet(
      "SELECT id FROM students WHERE roll = ? OR email = ?",
      [normalizedRoll, normalizedEmail]
    );
    if (existing) {
      return res.status(409).json({ error: "Roll Number or Email is already registered." });
    }

    const passwordHash = await bcrypt.hash(password, 12);
    await new Promise((resolve, reject) => {
      db.run(
        "INSERT INTO students (name, roll, email, phone, dept, password_hash) VALUES (?, ?, ?, ?, ?, ?)",
        [name.trim(), normalizedRoll, normalizedEmail, phone.trim(), dept, passwordHash],
        function(error) { error ? reject(error) : resolve(); }
      );
    });
    res.status(201).json({ message: "Registration successful." });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not create account." });
  }
});

app.get("/api/students/import/template", requireLogin, (req, res) => {
  if (!req.session.staffId) {
    return res.status(403).json({ error: "Only staff can download the student template." });
  }

  const csv = "name,roll,email,phone,department,password\n" +
    "Student Name,24G01A0001,student@example.com,9876543210,CSE,Student@123\n";
  res.setHeader("Content-Type", "text/csv");
  res.setHeader("Content-Disposition", "attachment; filename=\"student-import-template.csv\"");
  res.send(csv);
});

app.post("/api/students/import", requireLogin, studentImportUpload.single("file"), async (req, res) => {
  if (!req.session.staffId) {
    return res.status(403).json({ error: "Only staff can import students." });
  }
  if (!req.file) {
    return res.status(400).json({ error: "Choose a CSV, XLS, or XLSX file." });
  }

  try {
    const workbook = XLSX.read(req.file.buffer, { type: "buffer", cellDates: false });
    const sheetName = workbook.SheetNames[0];
    if (!sheetName) return res.status(400).json({ error: "The workbook has no sheets." });

    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { defval: "" });
    if (!rows.length) return res.status(400).json({ error: "The selected file has no student rows." });

    let imported = 0;
    let skipped = 0;
    const errors = [];

    for (let index = 0; index < rows.length; index++) {
      const row = rows[index];
      const normalized = {};
      for (const [key, value] of Object.entries(row)) {
        normalized[String(key).trim().toLowerCase().replace(/[_\s-]+/g, "")] =
          String(value ?? "").trim();
      }

      const name = normalized.name || "";
      const roll = (normalized.roll || normalized.rollnumber || "").toUpperCase();
      const email = (normalized.email || normalized.emailaddress || "").toLowerCase();
      const phone = normalized.phone || normalized.phonenumber || "";
      const dept = normalized.department || normalized.dept || "";
      const password = normalized.password || (roll.length >= 6 ? roll : "Student@123");

      if (!name || !roll || !email || !phone || !dept) {
        skipped++;
        errors.push(`Row ${index + 2}: name, roll, email, phone, and department are required.`);
        continue;
      }
      if (!/^[0-9]{10}$/.test(phone)) {
        skipped++;
        errors.push(`Row ${index + 2}: phone must contain 10 digits.`);
        continue;
      }
      if (password.length < 6) {
        skipped++;
        errors.push(`Row ${index + 2}: password must be at least 6 characters.`);
        continue;
      }

      const existing = await dbGet(
        "SELECT id FROM students WHERE roll = ? OR email = ?",
        [roll, email]
      );
      if (existing) {
        skipped++;
        errors.push(`Row ${index + 2}: roll number or email already exists.`);
        continue;
      }

      const passwordHash = await bcrypt.hash(password, 12);
      await dbRun(
        "INSERT INTO students (name, roll, email, phone, dept, password_hash) VALUES (?, ?, ?, ?, ?, ?)",
        [name, roll, email, phone, dept, passwordHash]
      );
      imported++;
    }

    res.json({
      message: `${imported} student(s) imported successfully.`,
      imported,
      skipped,
      errors: errors.slice(0, 20)
    });
  } catch (error) {
    console.error(error);
    res.status(400).json({ error: "Could not read the uploaded file. Use a valid CSV or Excel file." });
  }
});

app.post("/api/login", async (req, res) => {
  const roll = String(req.body.roll || "").trim().toUpperCase();
  const password = String(req.body.password || "");

  try {
    const student = await dbGet(
      "SELECT id, name, roll, email, phone, dept, password_hash FROM students WHERE roll = ?",
      [roll]
    );
    if (!student || !(await bcrypt.compare(password, student.password_hash))) {
      return res.status(401).json({ error: "Incorrect Roll Number or Password." });
    }

    req.session.staffId = null;
    req.session.staffRole = null;
    req.session.studentId = student.id;
    res.json({
      student: {
        name: student.name,
        roll: student.roll,
        email: student.email,
        phone: student.phone,
        dept: student.dept
      }
    });

  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not login." });
  }
});

app.post("/api/staff/login", async (req, res) => {
  const username = String(req.body.username || "").trim();
  const password = String(req.body.password || "");
  const requestedRole = String(req.body.role || "").trim();

  if (!username || !password || !["admin", "faculty"].includes(requestedRole)) {
    return res.status(400).json({ error: "Enter username, password, and login role." });
  }

  try {
    const staff = await dbGet(
      "SELECT id, name, username, password_hash, role, dept FROM staff WHERE username = ? AND role = ?",
      [username, requestedRole]
    );
    if (!staff || !(await bcrypt.compare(password, staff.password_hash))) {
      return res.status(401).json({ error: "Incorrect username, password, or role." });
    }

    req.session.studentId = null;
    req.session.staffId = staff.id;
    req.session.staffRole = staff.role;
    res.json({
      staff: {
        name: staff.name,
        username: staff.username,
        role: staff.role,
        dept: staff.dept
      }
    });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not login." });
  }
});

app.get("/api/me", requireLogin, async (req, res) => {
  try {
    if (req.session.staffId) {
      const staff = await dbGet(
        "SELECT name, username, role, dept FROM staff WHERE id = ?",
        [req.session.staffId]
      );
      if (!staff) {
        return req.session.destroy(() => res.status(401).json({ error: "Session expired." }));
      }
      return res.json({ staff });
    }

    const student = await dbGet(
      "SELECT name, roll, email, phone, dept FROM students WHERE id = ?",
      [req.session.studentId]
    );
    if (!student) {
      return req.session.destroy(() => res.status(401).json({ error: "Session expired." }));
    }
    res.json({ student });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not restore session." });
  }
});

app.put("/api/profile", requireLogin, async (req, res) => {
  const name = String(req.body.name || "").trim();
  const dept = String(req.body.dept || "").trim();
  const phone = String(req.body.phone || "").trim();
  const email = String(req.body.email || "").trim().toLowerCase();

  if (!name || !dept) {
    return res.status(400).json({ error: "Name and department are required." });
  }

  try {
    if (req.session.studentId) {
      if (!phone) {
        return res.status(400).json({ error: "Phone number is required." });
      }
      if (!email) {
        return res.status(400).json({ error: "Email address is required." });
      }
      if (phone && !/^[0-9]{10}$/.test(phone)) {
        return res.status(400).json({ error: "Enter a valid 10 digit phone number." });
      }
      if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
        return res.status(400).json({ error: "Enter a valid email address." });
      }

      await dbRun(
        "UPDATE students SET name = ?, phone = ?, email = ?, dept = ? WHERE id = ?",
        [name, phone, email || null, dept, req.session.studentId]
      );

      const student = await dbGet(
        "SELECT name, roll, email, phone, dept FROM students WHERE id = ?",
        [req.session.studentId]
      );
      return res.json({ student });
    }

    await dbRun(
      "UPDATE staff SET name = ?, dept = ? WHERE id = ?",
      [name, dept, req.session.staffId]
    );
    const staff = await dbGet(
      "SELECT name, username, role, dept FROM staff WHERE id = ?",
      [req.session.staffId]
    );
    res.json({ staff });
  } catch (error) {
    if (error.code === "SQLITE_CONSTRAINT") {
      return res.status(409).json({ error: "Email address is already in use." });
    }
    console.error(error);
    res.status(500).json({ error: "Could not update profile." });
  }
});

app.get("/api/students", requireLogin, async (req, res) => {
  if (!req.session.staffId) {
    return res.status(403).json({ error: "Only staff can view this student list." });
  }

  try {
    const department = String(req.query.department || "").trim();
    let students;
    if (department && department !== "All Departments") {
      students = await dbAll(
        "SELECT id, name, roll, email, phone, dept FROM students WHERE dept = ? ORDER BY roll",
        [department]
      );
    } else {
      students = await dbAll(
        "SELECT id, name, roll, email, phone, dept FROM students ORDER BY roll"
      );
    }
    res.json({ students });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not load students." });
  }
});

app.get("/api/attendance/me", requireLogin, async (req, res) => {
  if (!req.session.studentId) {
    return res.status(403).json({ error: "Student login required." });
  }

  try {
    const rows = await dbAll(`
      SELECT semester, subject, attendance_date, status
      FROM attendance
      WHERE student_id = ?
      ORDER BY attendance_date DESC, subject
    `, [req.session.studentId]);
    res.json({ attendance: rows });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not load attendance." });
  }
});

app.get("/api/attendance", requireLogin, async (req, res) => {
  if (!req.session.staffId) {
    return res.status(403).json({ error: "Only staff can view attendance records." });
  }

  const studentId = Number(req.query.studentId || 0);
  if (!studentId) {
    return res.status(400).json({ error: "Student is required." });
  }

  try {
    const student = await dbGet("SELECT dept FROM students WHERE id = ?", [studentId]);
    if (!student) return res.status(404).json({ error: "Student not found." });

    const department = String(req.query.department || "").trim();
    if (department && department !== "All Departments" && department !== student.dept) {
      return res.status(403).json({ error: "Student belongs to another department." });
    }

    const rows = await dbAll(`
      SELECT id, semester, subject, attendance_date, status
      FROM attendance
      WHERE student_id = ?
      ORDER BY attendance_date DESC, subject
    `, [studentId]);
    res.json({ attendance: rows });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not load attendance." });
  }
});

app.post("/api/attendance", requireLogin, async (req, res) => {
  if (!req.session.staffId) {
    return res.status(403).json({ error: "Only staff can record attendance." });
  }

  const studentId = Number(req.body.studentId || 0);
  const semester = Number(req.body.semester || 0);
  const subject = String(req.body.subject || "").trim();
  const attendanceDate = String(req.body.attendanceDate || "").trim();
  const status = String(req.body.status || "").trim();

  if (!studentId || !semester || !subject || !attendanceDate || !["present", "absent"].includes(status)) {
    return res.status(400).json({ error: "Fill all attendance fields." });
  }

  try {
    const student = await dbGet("SELECT dept FROM students WHERE id = ?", [studentId]);
    if (!student) return res.status(404).json({ error: "Student not found." });

    await dbRun(`
      INSERT INTO attendance (student_id, semester, subject, attendance_date, status, recorded_by)
      VALUES (?, ?, ?, ?, ?, ?)
      ON CONFLICT(student_id, subject, attendance_date)
      DO UPDATE SET semester = excluded.semester, status = excluded.status, recorded_by = excluded.recorded_by
    `, [studentId, semester, subject, attendanceDate, status, req.session.staffId]);
    res.json({ message: "Attendance saved successfully." });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not save attendance." });
  }
});

app.get("/api/results/me", requireLogin, async (req, res) => {
  if (!req.session.studentId) {
    return res.status(403).json({ error: "Student login required." });
  }
  const semester = Number(req.query.semester || 0);
  if (semester < 1 || semester > 8) {
    return res.status(400).json({ error: "Valid semester is required." });
  }
  try {
    const student = await dbGet("SELECT dept FROM students WHERE id = ?", [studentId]);
    if (!student) return res.status(404).json({ error: "Student not found." });
    const department = String(req.query.department || "").trim();
    if (department && department !== "All Departments" && department !== student.dept) {
      return res.status(403).json({ error: "Student belongs to another department." });
    }

    const rows = await dbAll(
      "SELECT id, semester, subject, internal_marks, external_marks, total_marks, grade, status FROM results WHERE student_id = ? AND semester = ? ORDER BY subject",
      [req.session.studentId, semester]
    );
    res.json({ results: rows });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not load results." });
  }
});

app.get("/api/results", requireLogin, async (req, res) => {
  if (!req.session.staffId) {
    return res.status(403).json({ error: "Only staff can view all results." });
  }
  const studentId = Number(req.query.studentId || 0);
  const semester = Number(req.query.semester || 0);
  if (!studentId || semester < 1 || semester > 8) {
    return res.status(400).json({ error: "Student and semester are required." });
  }
  try {
    const rows = await dbAll(
      "SELECT id, semester, subject, internal_marks, external_marks, total_marks, grade, status FROM results WHERE student_id = ? AND semester = ? ORDER BY subject",
      [studentId, semester]
    );
    res.json({ results: rows });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not load results." });
  }
});

app.post("/api/results", requireLogin, async (req, res) => {
  if (!req.session.staffId) {
    return res.status(403).json({ error: "Only staff can enter results." });
  }

  const studentId = Number(req.body.studentId || 0);
  const semester = Number(req.body.semester || 0);
  const subject = String(req.body.subject || "").trim();
  const internalMarks = Number(req.body.internalMarks);
  const externalMarks = Number(req.body.externalMarks);
  const department = String(req.body.department || "").trim();

  if (!studentId || semester < 1 || semester > 8 || !subject ||
      !Number.isInteger(internalMarks) || !Number.isInteger(externalMarks) ||
      internalMarks < 0 || internalMarks > 30 ||
      externalMarks < 0 || externalMarks > 70) {
    return res.status(400).json({ error: "Enter valid student, semester, subject, internal (0-30), and external (0-70) marks." });
  }

  const totalMarks = internalMarks + externalMarks;
  const status = internalMarks >= 12 && externalMarks >= 28 ? "PASS" : "FAIL";
  const grade = totalMarks >= 90 ? "O" : totalMarks >= 80 ? "A+" :
    totalMarks >= 70 ? "A" : totalMarks >= 60 ? "B+" :
    totalMarks >= 50 ? "B" : totalMarks >= 40 ? "C" : "F";

  try {
    const student = await dbGet("SELECT dept FROM students WHERE id = ?", [studentId]);
    if (!student) return res.status(404).json({ error: "Student not found." });
    if (department && department !== "All Departments" && department !== student.dept) {
      return res.status(403).json({ error: "Student belongs to another department." });
    }

    await dbRun(`
      INSERT INTO results
        (student_id, semester, subject, internal_marks, external_marks, total_marks, grade, status, recorded_by)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
      ON CONFLICT(student_id, semester, subject)
      DO UPDATE SET internal_marks=excluded.internal_marks,
        external_marks=excluded.external_marks, total_marks=excluded.total_marks,
        grade=excluded.grade, status=excluded.status, recorded_by=excluded.recorded_by
    `, [studentId, semester, subject, internalMarks, externalMarks, totalMarks, grade, status, req.session.staffId]);
    res.json({ message: "Result saved successfully." });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not save result." });
  }
});

app.put("/api/password", requireLogin, async (req, res) => {
  const currentPassword = String(req.body.currentPassword || "");
  const newPassword = String(req.body.newPassword || "");
  const confirmPassword = String(req.body.confirmPassword || "");

  if (!currentPassword || !newPassword || !confirmPassword) {
    return res.status(400).json({ error: "Fill all password fields." });
  }
  if (newPassword.length < 6) {
    return res.status(400).json({ error: "New password must be at least 6 characters." });
  }
  if (newPassword !== confirmPassword) {
    return res.status(400).json({ error: "New passwords do not match." });
  }

  try {
    const account = req.session.studentId
      ? await dbGet("SELECT password_hash FROM students WHERE id = ?", [req.session.studentId])
      : await dbGet("SELECT password_hash FROM staff WHERE id = ?", [req.session.staffId]);

    if (!account || !(await bcrypt.compare(currentPassword, account.password_hash))) {
      return res.status(401).json({ error: "Current password is incorrect." });
    }

    const passwordHash = await bcrypt.hash(newPassword, 12);
    if (req.session.studentId) {
      await dbRun("UPDATE students SET password_hash = ? WHERE id = ?", [passwordHash, req.session.studentId]);
    } else {
      await dbRun("UPDATE staff SET password_hash = ? WHERE id = ?", [passwordHash, req.session.staffId]);
    }
    res.json({ message: "Password changed successfully." });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not change password." });
  }
});

app.get("/api/materials", requireLogin, async (req, res) => {
  let department = String(req.query.department || "").trim();
  const semester = Number(req.query.semester || 0);

  if (!department && req.session.studentId) {
    const student = await dbGet("SELECT dept FROM students WHERE id = ?", [req.session.studentId]);
    department = student ? student.dept : "";
  }
  if (req.session.studentId) {
    const student = await dbGet("SELECT dept FROM students WHERE id = ?", [req.session.studentId]);
    department = student ? student.dept : "";
  }
  if (!department) {
    return res.status(400).json({ error: "Department is required." });
  }
  if (semester < 1 || semester > 8) {
    return res.status(400).json({ error: "Valid semester is required." });
  }

  try {
    let materials;
    if (department === "All Departments" && req.session.staffId) {
      materials = await dbAll(`
        SELECT id, department, semester, subject, title, file_name, mime_type, file_size, created_at
        FROM study_materials
        WHERE semester = ?
        ORDER BY department, subject, created_at DESC
      `, [semester]);
    } else {
      materials = await dbAll(`
        SELECT id, department, semester, subject, title, file_name, mime_type, file_size, created_at
        FROM study_materials
        WHERE department = ? AND semester = ?
        ORDER BY subject, created_at DESC
      `, [department, semester]);
    }
    res.json({ department, materials });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not load study materials." });
  }
});

app.post("/api/materials", requireLogin, materialUpload.single("file"), async (req, res) => {
  if (!req.session.staffId) {
    if (req.file) fs.unlinkSync(req.file.path);
    return res.status(403).json({ error: "Only staff can upload study materials." });
  }

  const semester = Number(req.body.semester || 0);
  const subject = String(req.body.subject || "").trim();
  const title = String(req.body.title || "").trim();
  let department = String(req.body.department || "").trim();


  if (!req.file) {
    return res.status(400).json({ error: "Choose a PDF or Office document." });
  }
  if (!department || semester < 1 || semester > 8 || !subject || !title) {
    fs.unlinkSync(req.file.path);
    return res.status(400).json({ error: "Department, semester, subject, and title are required." });
  }

  try {
    await dbRun(`
      INSERT INTO study_materials
        (department, semester, subject, title, file_name, stored_name, mime_type, file_size, uploaded_by)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    `, [
      department,
      semester,
      subject,
      title,
      req.file.originalname,
      req.file.filename,
      req.file.mimetype,
      req.file.size,
      req.session.staffId
    ]);
    res.status(201).json({ message: "Study material uploaded successfully." });
  } catch (error) {
    fs.unlinkSync(req.file.path);
    console.error(error);
    res.status(500).json({ error: "Could not upload study material." });
  }
});

app.get("/api/materials/:id/download", requireLogin, async (req, res) => {
  try {
    const material = await dbGet(
      "SELECT file_name, stored_name, department FROM study_materials WHERE id = ?",
      [Number(req.params.id)]
    );
    if (!material) return res.status(404).json({ error: "Study material not found." });

    if (req.session.studentId) {
      const student = await dbGet("SELECT dept FROM students WHERE id = ?", [req.session.studentId]);
      if (!student || student.dept !== material.department) {
        return res.status(403).json({ error: "This material belongs to another department." });
      }
    }

    const filePath = path.join(uploadsDir, material.stored_name);
    if (!fs.existsSync(filePath)) return res.status(404).json({ error: "File is missing." });
    res.download(filePath, material.file_name);
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not download study material." });
  }
});

app.delete("/api/materials/:id", requireLogin, async (req, res) => {
  if (!req.session.staffId) {
    return res.status(403).json({ error: "Only staff can delete study materials." });
  }

  try {
    const material = await dbGet(
      "SELECT stored_name, department, uploaded_by FROM study_materials WHERE id = ?",
      [Number(req.params.id)]
    );
    if (!material) return res.status(404).json({ error: "Study material not found." });


    await dbRun("DELETE FROM study_materials WHERE id = ?", [Number(req.params.id)]);
    const filePath = path.join(uploadsDir, material.stored_name);
    if (fs.existsSync(filePath)) fs.unlinkSync(filePath);
    res.json({ message: "Study material deleted successfully." });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not delete study material." });
  }
});

app.get("/api/papers", requireLogin, async (req, res) => {
  let department = String(req.query.department || "").trim();
  const semester = Number(req.query.semester || 0);
  if (req.session.studentId) {
    const student = await dbGet("SELECT dept FROM students WHERE id = ?", [req.session.studentId]);
    department = student ? student.dept : "";
  }
  if (!department) {
    return res.status(400).json({ error: "Department is required." });
  }
  if (semester < 1 || semester > 8) {
    return res.status(400).json({ error: "Valid semester is required." });
  }
  try {
    let papers;
    if (department === "All Departments" && req.session.staffId) {
      papers = await dbAll(`
        SELECT id, department, semester, subject, title, year, file_name, mime_type, file_size, created_at
        FROM previous_papers
        WHERE semester = ?
        ORDER BY department, subject, year DESC, created_at DESC
      `, [semester]);
    } else {
      papers = await dbAll(`
        SELECT id, department, semester, subject, title, year, file_name, mime_type, file_size, created_at
        FROM previous_papers
        WHERE department = ? AND semester = ?
        ORDER BY subject, year DESC, created_at DESC
      `, [department, semester]);
    }
    res.json({ papers });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not load previous papers." });
  }
});

app.post("/api/papers", requireLogin, materialUpload.single("file"), async (req, res) => {
  if (!req.session.staffId) {
    if (req.file) fs.unlinkSync(req.file.path);
    return res.status(403).json({ error: "Only staff can upload previous papers." });
  }

  const semester = Number(req.body.semester || 0);
  const subject = String(req.body.subject || "").trim();
  const title = String(req.body.title || "").trim();
  const year = Number(req.body.year || 0) || null;
  const department = String(req.body.department || "").trim();

  if (!req.file) return res.status(400).json({ error: "Choose a PDF or Office document." });
  if (!department || semester < 1 || semester > 8 || !subject || !title) {
    fs.unlinkSync(req.file.path);
    return res.status(400).json({ error: "Department, semester, subject, and title are required." });
  }

  try {
    await dbRun(`
      INSERT INTO previous_papers
        (department, semester, subject, title, year, file_name, stored_name, mime_type, file_size, uploaded_by)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `, [
      department, semester, subject, title, year,
      req.file.originalname, req.file.filename,
      req.file.mimetype, req.file.size, req.session.staffId
    ]);
    res.status(201).json({ message: "Previous paper uploaded successfully." });
  } catch (error) {
    fs.unlinkSync(req.file.path);
    console.error(error);
    res.status(500).json({ error: "Could not upload previous paper." });
  }
});

app.get("/api/papers/:id/download", requireLogin, async (req, res) => {
  try {
    const paper = await dbGet(
      "SELECT file_name, stored_name, department FROM previous_papers WHERE id = ?",
      [Number(req.params.id)]
    );
    if (!paper) return res.status(404).json({ error: "Previous paper not found." });

    if (req.session.studentId) {
      const student = await dbGet("SELECT dept FROM students WHERE id = ?", [req.session.studentId]);
      if (!student || student.dept !== paper.department) {
        return res.status(403).json({ error: "This paper belongs to another department." });
      }
    }

    const filePath = path.join(uploadsDir, paper.stored_name);
    if (!fs.existsSync(filePath)) return res.status(404).json({ error: "File is missing." });
    res.download(filePath, paper.file_name);
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not download previous paper." });
  }
});

app.delete("/api/papers/:id", requireLogin, async (req, res) => {
  if (!req.session.staffId) {
    return res.status(403).json({ error: "Only staff can delete previous papers." });
  }
  try {
    const paper = await dbGet(
      "SELECT stored_name FROM previous_papers WHERE id = ?",
      [Number(req.params.id)]
    );
    if (!paper) return res.status(404).json({ error: "Previous paper not found." });

    await dbRun("DELETE FROM previous_papers WHERE id = ?", [Number(req.params.id)]);
    const filePath = path.join(uploadsDir, paper.stored_name);
    if (fs.existsSync(filePath)) fs.unlinkSync(filePath);
    res.json({ message: "Previous paper deleted successfully." });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not delete previous paper." });
  }
});

app.get("/api/timetable", requireLogin, async (req, res) => {
  let department = String(req.query.department || "").trim();
  const semester = Number(req.query.semester || 0);

  if (!department && req.session.studentId) {
    const student = await dbGet("SELECT dept FROM students WHERE id = ?", [req.session.studentId]);
    department = student ? student.dept : "";
  }
  if (!department && req.session.staffId) {
    const staff = await dbGet("SELECT dept FROM staff WHERE id = ?", [req.session.staffId]);
    department = staff ? staff.dept : "";
  }
  if (!department || semester < 1 || semester > 8) {
    return res.status(400).json({ error: "Department and valid semester are required." });
  }

  try {
    const timetable = await dbAll(`
      SELECT id, department, semester, day, period, start_time, end_time,
             subject, faculty_name, room
      FROM timetables
      WHERE department = ? AND semester = ?
      ORDER BY
        CASE day
          WHEN 'Monday' THEN 1 WHEN 'Tuesday' THEN 2 WHEN 'Wednesday' THEN 3
          WHEN 'Thursday' THEN 4 WHEN 'Friday' THEN 5 WHEN 'Saturday' THEN 6
          ELSE 7 END,
        period
    `, [department, semester]);
    res.json({ department, semester, timetable });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not load timetable." });
  }
});

app.post("/api/timetable", requireLogin, async (req, res) => {
  if (!req.session.staffId) {
    return res.status(403).json({ error: "Only staff can update the timetable." });
  }

  const department = String(req.body.department || "").trim();
  const semester = Number(req.body.semester || 0);
  const day = String(req.body.day || "").trim();
  const period = String(req.body.period || "").trim();
  const startTime = String(req.body.startTime || "").trim();
  const endTime = String(req.body.endTime || "").trim();
  const subject = String(req.body.subject || "").trim();
  const facultyName = String(req.body.facultyName || "").trim();
  const room = String(req.body.room || "").trim();

  if (!department || semester < 1 || semester > 8 || !day || !period || !subject) {
    return res.status(400).json({ error: "Department, semester, day, period, and subject are required." });
  }

  try {
    await dbRun(`
      INSERT INTO timetables
        (department, semester, day, period, start_time, end_time, subject, faculty_name, room, created_by)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      ON CONFLICT(department, semester, day, period)
      DO UPDATE SET start_time=excluded.start_time, end_time=excluded.end_time,
        subject=excluded.subject, faculty_name=excluded.faculty_name,
        room=excluded.room, created_by=excluded.created_by,
        updated_at=CURRENT_TIMESTAMP
    `, [department, semester, day, period, startTime, endTime, subject, facultyName, room, req.session.staffId]);
    res.json({ message: "Timetable entry saved successfully." });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not save timetable." });
  }
});

app.get("/api/fees/me", requireLogin, async (req, res) => {
  if (!req.session.studentId) {
    return res.status(403).json({ error: "Student login required." });
  }
  try {
    const fee = await dbGet(
      `SELECT semester, total_fee, paid_fee, due_date, receipt_no, remarks, updated_at
       FROM student_fees WHERE student_id = ?`,
      [req.session.studentId]
    );
    if (!fee) {
      return res.json({
        fee: { semester: 1, total_fee: 0, paid_fee: 0, due_fee: 0, due_date: "", receipt_no: "", remarks: "", status: "Not Set" }
      });
    }
    const dueFee = Math.max(0, fee.total_fee - fee.paid_fee);
    res.json({
      fee: {
        ...fee,
        due_fee: dueFee,
        status: fee.total_fee === 0 ? "Not Set" : dueFee === 0 ? "Paid" : fee.paid_fee > 0 ? "Partial" : "Pending"
      }
    });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not load fee details." });
  }
});

app.get("/api/fees", requireLogin, async (req, res) => {
  if (!req.session.staffId) {
    return res.status(403).json({ error: "Only staff can view fee records." });
  }
  const department = String(req.query.department || "").trim();
  const semester = Number(req.query.semester || 0);
  if (!department || department === "All Departments") {
    if (semester < 1 || semester > 8) return res.status(400).json({ error: "Valid semester is required." });
  }
  try {
    const params = [semester];
    let where = "f.semester = ?";
    if (department && department !== "All Departments") {
      where += " AND s.dept = ?";
      params.push(department);
    }
    const fees = await dbAll(
      `SELECT s.id AS student_id, s.name, s.roll, s.dept,
              f.semester, f.total_fee, f.paid_fee, f.due_date, f.receipt_no, f.remarks,
              (f.total_fee - f.paid_fee) AS due_fee
       FROM student_fees f
       JOIN students s ON s.id = f.student_id
       WHERE ${where}
       ORDER BY s.dept, s.roll`,
      params
    );
    res.json({ fees });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not load fee records." });
  }
});

app.post("/api/fees", requireLogin, async (req, res) => {
  if (!req.session.staffId) {
    return res.status(403).json({ error: "Only staff can update fee records." });
  }
  const studentId = Number(req.body.studentId || 0);
  const semester = Number(req.body.semester || 0);
  const totalFee = Number(req.body.totalFee);
  const paidFee = Number(req.body.paidFee);
  const dueDate = String(req.body.dueDate || "").trim();
  const receiptNo = String(req.body.receiptNo || "").trim();
  const remarks = String(req.body.remarks || "").trim();

  if (!studentId || semester < 1 || semester > 8 ||
      !Number.isInteger(totalFee) || !Number.isInteger(paidFee) ||
      totalFee < 0 || paidFee < 0 || paidFee > totalFee) {
    return res.status(400).json({ error: "Enter valid student, semester, total fee, and paid fee." });
  }
  try {
    await dbRun(
      `INSERT INTO student_fees
       (student_id, semester, total_fee, paid_fee, due_date, receipt_no, remarks, updated_by)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?)
       ON CONFLICT(student_id) DO UPDATE SET
       semester=excluded.semester, total_fee=excluded.total_fee, paid_fee=excluded.paid_fee,
       due_date=excluded.due_date, receipt_no=excluded.receipt_no, remarks=excluded.remarks,
       updated_by=excluded.updated_by, updated_at=CURRENT_TIMESTAMP`,
      [studentId, semester, totalFee, paidFee, dueDate, receiptNo, remarks, req.session.staffId]
    );
    res.json({ message: "Fee record saved successfully." });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not save fee record." });
  }
});

app.delete("/api/timetable/:id", requireLogin, async (req, res) => {
  if (!req.session.staffId) {
    return res.status(403).json({ error: "Only staff can delete timetable entries." });
  }
  try {
    await dbRun("DELETE FROM timetables WHERE id = ?", [Number(req.params.id)]);
    res.json({ message: "Timetable entry deleted successfully." });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not delete timetable entry." });
  }
});

app.post("/api/logout", (req, res) => {
  req.session.destroy(() => res.json({ message: "Logged out." }));
});

app.post("/api/forgot", async (req, res) => {
  const roll = String(req.body.roll || "").trim().toUpperCase();
  const email = String(req.body.email || "").trim().toLowerCase();

  try {
    let student = null;
    if (roll) {
      student = await dbGet("SELECT id, name, email FROM students WHERE roll = ?", [roll]);
    } else if (email) {
      student = await dbGet("SELECT id, name, email FROM students WHERE email = ?", [email]);
    }

    if (!student) {
      return res.json({ message: "If the account exists, a password reset email will be sent." });
    }

    const otp = String(crypto.randomInt(100000, 1000000));
    const otpHash = crypto.createHash("sha256").update(otp).digest("hex");
    const expiresAt = new Date(Date.now() + 10 * 60 * 1000).toISOString();

    await dbRun("UPDATE password_reset_otps SET used = 1 WHERE account_type = 'student' AND account_id = ?", [student.id]);
    await dbRun(
      "INSERT INTO password_reset_otps (account_type, account_id, otp_hash, expires_at) VALUES ('student', ?, ?, ?)",
      [student.id, otpHash, expiresAt]
    );

    if (!process.env.SMTP_USER || !process.env.SMTP_PASS) {
      console.log(`Password reset OTP for ${student.email}: ${otp}`);
      return res.json({
        message: "OTP generated for development. Enter the 6-digit OTP.",
        developmentOtp: process.env.NODE_ENV === "production" ? undefined : otp
      });
    }

    const transporter = nodemailer.createTransport({
      host: process.env.SMTP_HOST || "smtp.gmail.com",
      port: Number(process.env.SMTP_PORT || 587),
      secure: process.env.SMTP_SECURE === "true",
      auth: { user: process.env.SMTP_USER, pass: process.env.SMTP_PASS }
    });

    await transporter.sendMail({
      from: process.env.SMTP_FROM || process.env.SMTP_USER,
      to: student.email,
      subject: "SVPP Student Portal - Password Reset OTP",
      text: `Hello ${student.name},\n\nYour password reset OTP is: ${otp}\n\nThis OTP expires in 10 minutes.`,
      html: `<p>Hello ${escapeHtml(student.name)},</p><p>Your password reset OTP is:</p><h2>${otp}</h2><p>This OTP expires in 10 minutes.</p>`
    });

    res.json({ message: "OTP sent to the registered email address." });
  } catch (error) {
    console.error("Password reset email failed:", error);
    res.status(500).json({ error: "Could not send password reset email." });
  }
});

app.post("/api/forgot/verify-otp", async (req, res) => {
  const otp = String(req.body.otp || "").trim();
  if (!/^[0-9]{6}$/.test(otp)) {
    return res.status(400).json({ error: "Enter a valid 6-digit OTP." });
  }

  try {
    const otpHash = crypto.createHash("sha256").update(otp).digest("hex");
    const record = await dbGet(`
      SELECT id, expires_at, used
      FROM password_reset_otps
      WHERE otp_hash = ? AND account_type = 'student'
      ORDER BY id DESC
      LIMIT 1
    `, [otpHash]);

    if (!record || record.used || new Date(record.expires_at).getTime() < Date.now()) {
      return res.status(400).json({ error: "OTP is invalid or expired." });
    }

    await dbRun("UPDATE password_reset_otps SET verified = 1 WHERE id = ?", [record.id]);
    res.json({ message: "OTP verified. You can now reset your password.", otpVerified: true });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not verify OTP." });
  }
});

app.post("/api/forgot/reset", async (req, res) => {
  const otp = String(req.body.otp || "").trim();
  const password = String(req.body.password || "");
  const confirmPassword = String(req.body.confirmPassword || "");

  if (!/^[0-9]{6}$/.test(otp)) {
    return res.status(400).json({ error: "Enter a valid 6-digit OTP." });
  }
  if (password.length < 6) {
    return res.status(400).json({ error: "Password must be at least 6 characters." });
  }
  if (password !== confirmPassword) {
    return res.status(400).json({ error: "Passwords do not match." });
  }

  try {
    const otpHash = crypto.createHash("sha256").update(otp).digest("hex");
    const record = await dbGet(`
      SELECT id, account_id, expires_at, used, verified
      FROM password_reset_otps
      WHERE otp_hash = ? AND account_type = 'student'
      ORDER BY id DESC
      LIMIT 1
    `, [otpHash]);

    if (!record || record.used || !record.verified ||
        new Date(record.expires_at).getTime() < Date.now()) {
      return res.status(400).json({ error: "OTP is invalid, expired, or not verified." });
    }

    const passwordHash = await bcrypt.hash(password, 12);
    await dbRun("UPDATE students SET password_hash = ? WHERE id = ?", [passwordHash, record.account_id]);
    await dbRun("UPDATE password_reset_otps SET used = 1 WHERE id = ?", [record.id]);
    res.json({ message: "Password reset successfully. Please login." });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not reset password." });
  }
});

app.get("/api/reset/validate", async (req, res) => {
  const token = String(req.query.token || "");
  if (!token) return res.status(400).json({ error: "Reset token is required." });

  const tokenHash = crypto.createHash("sha256").update(token).digest("hex");
  const reset = await dbGet(
    "SELECT id, expires_at, used FROM password_reset_tokens WHERE token_hash = ?",
    [tokenHash]
  );
  if (!reset || reset.used || new Date(reset.expires_at).getTime() < Date.now()) {
    return res.status(400).json({ error: "Reset link is invalid or expired." });
  }
  res.json({ valid: true });
});

app.post("/api/reset", async (req, res) => {
  const token = String(req.body.token || "");
  const password = String(req.body.password || "");
  const confirmPassword = String(req.body.confirmPassword || "");

  if (!token || !password || !confirmPassword) {
    return res.status(400).json({ error: "Fill all reset fields." });
  }
  if (password.length < 6) {
    return res.status(400).json({ error: "Password must be at least 6 characters." });
  }
  if (password !== confirmPassword) {
    return res.status(400).json({ error: "Passwords do not match." });
  }

  try {
    const tokenHash = crypto.createHash("sha256").update(token).digest("hex");
    const reset = await dbGet(
      "SELECT id, account_type, account_id, expires_at, used FROM password_reset_tokens WHERE token_hash = ?",
      [tokenHash]
    );
    if (!reset || reset.used || new Date(reset.expires_at).getTime() < Date.now()) {
      return res.status(400).json({ error: "Reset link is invalid or expired." });
    }

    const passwordHash = await bcrypt.hash(password, 12);
    if (reset.account_type === "student") {
      await dbRun("UPDATE students SET password_hash = ? WHERE id = ?", [passwordHash, reset.account_id]);
    } else {
      await dbRun("UPDATE staff SET password_hash = ? WHERE id = ?", [passwordHash, reset.account_id]);
    }
    await dbRun("UPDATE password_reset_tokens SET used = 1 WHERE id = ?", [reset.id]);
    res.json({ message: "Password reset successfully. Please login." });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Could not reset password." });
  }
});

app.use(express.static(__dirname));
app.get("/{*path}", (req, res) => {
  res.sendFile(path.join(__dirname, "project2.html"));
});

const port = process.env.PORT || 3000;
app.listen(port, "0.0.0.0", () => {
  const portalUrl = `http://127.0.0.1:${port}`;
  console.log(`SVPP portal running at ${portalUrl}`);
  if (process.env.OPEN_BROWSER !== "false" && process.platform === "win32") {
    exec(`start "" "${portalUrl}"`);
  }
});
