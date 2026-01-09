
# 🚀 TLMPS-CBT: Professional School Assessment System

**TLMPS-CBT** is a lightweight, offline-capable Computer-Based Testing platform for secondary schools. It supports math rendering (LaTeX), live monitoring, instant scoring, and result export — designed to run on a local network or a single host machine.

---

## Table of Contents
- [Quick Start](#quick-start)
- [Features](#features)
- [Usage & Deployment](#usage--deployment)
- [Data & Exam Formats](#data--exam-formats)
- [Project Structure](#project-structure)
- [Math / LaTeX Guidelines](#math--latex-guidelines)
- [Maintenance & Security](#maintenance--security)
- [Troubleshooting](#troubleshooting)
- [Contributing](#contributing)
- [Contact](#contact)

---

## Quick Start
Requirements
- Node.js (LTS recommended)

Install & run:
```bash
# install deps
npm install

# import students (optional) - run from project root
node importer.js

# start server
node server.js
```
Open:
- Host: `http://localhost:3000`
- Other devices: `http://<HOST_IP>:3000`

Notes
- The SQLite file `data/school.db` is created by `importer.js` and by the server; it's listed in `.gitignore` by default — do not commit student databases to public repos.

---

## Features
- Offline / LAN based operation (no constant internet required)
- Math rendering via MathJax (LaTeX support)
- Role-based logins: students, teachers, superadmin
- Live monitoring of active sessions and active exams
- Import students from Excel (xlsx)
- Export results to Excel (.xlsx)
- Simple image upload for exam assets

---

## Usage & Deployment
1. Create or update student Excel files (`JSS1.xlsx`, `JSS2.xlsx`, `JSS3.xlsx, SSS1.xlsx`, `SSS2.xlsx`, `SSS3.xlsx`) using the required headers (see next section).
2. Run `node importer.js` to populate `data/school.db` with students and initial staff.
3. Place exam JSON files in `data/exams/` using the naming convention `CLASS_Subject.json` (e.g. `JSS1_Mathematics.json`).
4. From the teacher/superadmin interfaces you can toggle exams active, view live students, reset a student's exam state, and export results.

Routes of interest
- `/` — Student login
- `/teacher` — Teacher login
- `/dashboard` — Student exam selection
- `/start-exam/:subject` — Start a subject exam (server looks up `data/exams/`)
- `/admin` — Files & active exam management (superadmin)
- `/admin/export-results` — Export results to Excel

---

## Data & Exam Formats
### Student import (Excel)
The Excel file should have these exact headers (case-sensitive):
```
surname, l_name, m_name, admission_no, password, gender, class
```
- Files should be named (`JSS1.xlsx`, `JSS2.xlsx`, `JSS3.xlsx, SSS1.xlsx`, `SSS2.xlsx`, `SSS3.xlsx`) and placed at the repo root (or run importer from the folder where they exist).

### Exam JSON
Example (put in `data/exams/JSS1_Mathematics.json`):
```json
{
  "subject": "Mathematics",
  "duration": 40,
  "questions": [
    {
      "text": "Calculate the volume of a cylinder with radius 3cm and height 7cm. (Take π = 22/7)",
      "image": "",
      "options": ["66cm^3", "154cm^3", "198cm^3", "462cm^3"],
      "correct": 1
    }
  ]
}
```
- Use `$...$` or `\(...\)` for LaTeX if you want to write explicit math; the UI also has logic to detect and typeset common math fragments automatically.
- If you have mixed text and math, wrap only the math parts with `$...$` or use proper escaping for backslashes.

---

## Project Structure
A short overview of the most important files and folders (non-exhaustive):

- `server.js` — Express server and route definitions (login, start exam, admin routes, export results). **Move secrets (session secret, API tokens) to environment variables** (e.g., `SESSION_SECRET`) before production deployment.
- `importer.js` — Reads Excel files (`JSS1.xlsx`, etc.) and populates `data/school.db` (students and basic staff entries). Run this after preparing class Excel files.
- `package.json` & `package-lock.json` — Node package metadata and lockfile.
- `data/` — Storage for `school.db` and `exams/` (JSON exam files).
  - `data/school.db` — SQLite database (contains student & results info). **Do not publish sensitive DBs**; back it up securely.
  - `data/exams/` — JSON exam files per class and subject. Use the naming convention `CLASS_Subject.json`.
- `public/` — Static assets (images, passports, exam images, favicon)
  - `public/exam_images/` — Exam-specific images uploaded by admins
  - `public/passports/` — Student passport photos (referenced by `students.url`)
- `views/*.ejs` — EJS templates used to render the UI: `login`, `dashboard`, `exam`, `admin_*`, `setter`, etc.
- `.gitignore` — Excluded files. It already includes `data/school.db` and `node_modules/` — good practice to keep sensitive or generated files out of VCS.

### Detailed file notes
- `server.js`
  - Handles route authentication and session management.
  - Key endpoints: `/login`, `/dashboard`, `/start-exam/:subject`, `/submit-results`, `/admin`, `/admin/export-results`, `/admin/toggle-exam`.
  - Security note: replace the hardcoded `secret` in the session config with an environment variable before deploying.
  - Export example: `/admin/export-results?subject=Mathematics&className=JSS1` downloads an Excel file.

- `importer.js`
  - Reads `JSS1.xlsx`, `JSS2.xlsx`, `JSS3.xlsx` and inserts records into a `students` table; also seeds minimal `staff` entries.
  - Table columns expected by importer: `admission_no`, `surname`, `m_name`, `l_name`, `url`, and subject columns (the script detects offered subjects).
  - Run `node importer.js` from project root to re-create `data/school.db` (it drops/creates the `students` and `staff` tables).

- `views/exam.ejs`
  - Student-facing exam UI: timer, question/option rendering, calculator, and submission (`/submit-results`).
  - Math rendering: the page uses MathJax and includes a helper that safely waits for MathJax and typesets new content. It also auto-wraps common math fragments (fractions, `\times`, unit suffixes like `cm³`) so ordinary text remains readable.
  - If changing math rendering logic, edit the inline script around `displayQuestion()`.

- `views/*` (other templates)
  - `login.ejs` — student login
  - `teacher_login.ejs` — staff login
  - `dashboard.ejs` — shows available exams for a logged-in student
  - `admin_*` — pages for superadmin/monitor/results
  - `setter.ejs` — basic exam creation UI

- `public/`
  - `exam_images/` — store images used inside question JSON files
  - `passports/` — student images (ensure filenames match `students.url`)

Tip: Add any organization-specific configuration to environment variables instead of hardcoding (see `server.js`).

---

## Math / LaTeX Guidelines
- Write inline math using `$...$` or `\(...\)` and display math using `$$...$$`.
- Write units as normal text (e.g., `3 cm`) — the frontend will detect and typeset `cm^3` or similar fragments when appropriate.
- If you see raw TeX displayed, check for extra escaping (e.g., `\\(` instead of `\(`) or missing delimiters.
- The platform includes a helper that will detect simple math fragments (fractions, units like `cm`, `cm^3`, `\times`, `\frac`) and wrap them for MathJax rendering — this keeps normal sentence spacing and improves readability.
- If MathJax fails: check browser console for network errors (CDN blocked), verify delimiters, or paste the raw question text into an issue and we’ll help debug.

---

## Maintenance & Security
- **Secrets**: Move session secrets and any sensitive credentials to environment variables (e.g., `SESSION_SECRET`) and never commit them to the repo.
- **Database Backups**: Periodically copy `data/school.db` to a secure backup location (off the host machine if possible).
- **Removing large or sensitive files**: If you committed `node_modules/` or `data/school.db` previously, use BFG or `git filter-repo` to purge them from history before publishing.
- **Static IP**: Assign a static IP on the host for reliable connections from student devices.

---

## Troubleshooting
- Math not rendering: verify LaTeX delimiters and check browser console for MathJax errors or blocked CDN requests.
- Exam file not found: ensure `data/exams/CLASS_Subject.json` matches the pattern and `active_exams` table is set for that class.
- Login failures: confirm `admission_no` and `surname` are correct and that `importer.js` was run to populate students.

---

## Contributing
- Fork the repo and open a PR with a clear description of changes.
- For security fixes or data migrations, please coordinate to avoid disrupting live exams.

---

## Contact
For help or customization work, contact: **Idrismukthar6@gmail.com**

---

> ⚠️ Note: This README avoids any disclosure of private or sensitive data. Do not include real student data or private credentials in commits. Use environment variables or secure vaults for secrets.



---

## 📊 Data Preparation (The Excel Guide)

To register students, you must use the Excel importer. The system expects a specific format. **Do not change the header names!**

### **Student Import Template (`JSS1.xlsx`, `JSS2.xlsx`, etc.)**

Your Excel file must have these **exact** columns:

| surname | l_name | m_name | admission_no | password | gender | class |
| --- | --- | --- | --- | --- | --- | --- |
| Musa | Ibrahim | Adamu | 2024/001 | 1234 | Male | JSS1 |
| Okoro | Blessing | Chidi | 2024/002 | password | Female | JSS1 |

* **surname:** Student's Last Name.
* **l_name:** Student's First Name.
* **m_name:** Middle Name.
* **admission_no:** Their unique ID (used for login).
* **password:** Their login password.
* **class:** Must match the exam class (e.g., JSS1, JSS2).

---

## 📝 Creating Exams (The JSON Format)

Exams are stored in `data/exams/`. You can create them using the built-in **Setter** tool (`/setter`) or manually.

### **JSON Structure Explained:**

```json
{
  "subject": "Mathematics",
  "duration": 40, 
  "questions": [
    {
      "text": "Solve for $x$: $x^2 = 16$",
      "image": "/exam_images/diag1.png",
      "options": ["2", "4", "8", "16"],
      "correct": 1
    }
  ]
}

```

* **duration:** Time in minutes.
* **text:** Use `$...$` for Math formulas (e.g., `$ \frac{1}{2} $`).
* **image:** Leave empty `""` if no image is needed.
* **correct:** The index of the right answer (starting from **0**).
* *Example: 0 = A, 1 = B, 2 = C, 3 = D.*



---

## 🖥️ Admin Dashboards

1. **Student Dashboard (`/dashboard`):** Where students select their available exams.
2. **Superadmin (`/superadmin`):** Access to all administrative functions.
3. **Exam Monitor (`/admin/monitor`):** Watch students live as they write.
4. **Result Center (`/admin/results`):** View scores and export to Excel.

---

## 🛡️ Maintenance & Security

* **Clearing Results:** To start a new term, go to the `data/` folder and you can archive the `school.db` to wipe previous data.
* **Image Uploads:** Put all exam-related images in `public/exam_images/`.
* **Static IP:** For best results, set a "Static IP" on the host laptop so the address doesn't change during the exam.

---

## 🤝 Selling & Customization

To customize this for a specific school:

1. Change the school name in the `views/` files (look for the `<title>` and headers).
2. Replace the passport images in `public/passports/` with the school's student photos (named by their `url` field in the database).
3. Update the school logo in `public/images/`.

---

**Developed with ❤️ by Your MILES TECH ENTERPRISE &copy /Company**
*Contact: [Idrismukthar6@gmail.com]*

---



