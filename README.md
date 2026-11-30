<div align="center">

<h1>🎓 TTL CBT</h1>

<p><strong>The Leaders Memorial Private School</strong><br>Computer-Based Testing Platform</p>

<p>
  <img src="https://img.shields.io/badge/Node.js-Runtime-3B1C56?style=for-the-badge&logo=nodedotjs&logoColor=white" alt="Node.js">
  <img src="https://img.shields.io/badge/Express-Web%20server-5C2D91?style=for-the-badge&logo=express&logoColor=white" alt="Express">
  <img src="https://img.shields.io/badge/SQLite-Database-3B1C56?style=for-the-badge&logo=sqlite&logoColor=white" alt="SQLite">
  <img src="https://img.shields.io/badge/EJS-Page%20templates-5C2D91?style=for-the-badge&logo=ejs&logoColor=white" alt="EJS">
</p>
<p>
  <img src="https://img.shields.io/badge/JavaScript-App%20logic-84CC16?style=for-the-badge&logo=javascript&logoColor=1E293B" alt="JavaScript">
  <img src="https://img.shields.io/badge/ExcelJS-Student%20imports-3B1C56?style=for-the-badge&logo=microsoftexcel&logoColor=white" alt="ExcelJS">
  <img src="https://img.shields.io/badge/MathJax-Offline%20math-5C2D91?style=for-the-badge&logo=latex&logoColor=white" alt="MathJax">
</p>

<p><em>A calm, clear guide to setting up the school’s exam platform — no coding experience needed.</em></p>

</div>

---

> **The short version:** install Node.js → download the project packages → make a private `.env` file → start the server → have the project owner securely create the first superadmin.

| 🎨 TLMPS design cue | How it appears in this guide |
| --- | --- |
| **Deep royal purple** · `#3B1C56` | The school’s trusted, academic anchor; used in the tech badges and headings. |
| **Purple mid-tone** · `#5C2D91` | A brighter companion for secondary details. |
| **Soft lilac** · `#F4F0FA` | Breathing room behind the school’s clear, step-by-step instructions. |
| **Lemon green** · `#84CC16` | A sparing highlight for key actions and “you’re ready” moments. |

TTL CBT is a school examination website. A teacher prepares papers on one computer. Students connect to that computer using a browser, sign in, and take their exams. Student records, results, exam progress, and question papers are stored in a local SQLite database. Existing JSON papers in `data/exams/` are imported into the database on startup and are left in place as source files.

This guide is for someone who has never built a website. Follow the numbered steps; you do not need to write JavaScript or HTML.

> **Before you begin:** A fresh copy has no default staff username or password, and no screen for creating the very first superadmin. Ask the trusted project owner to securely arrange the first superadmin account. Do not guess credentials, copy another school’s database, or put a real password in this guide.

## ⚙️ Inside the engine room

| Technology | Its job |
| --- | --- |
| **Node.js + Express** | Runs the website and connects the pages to the school database. |
| **EJS** | Builds the pages students and staff see in their browser. |
| **SQLite** | Keeps student records, staff accounts, exam attempts, and results in a local database file. |
| **ExcelJS + XLSX** | Helps the app read student spreadsheets and prepare exam question workbooks. |
| **MathJax** | Displays equations; its files are included so maths can render without an internet connection. |
| **bcrypt** | Turns staff passwords into secure hashes before they are stored. |

## ✨ What the platform helps you do

| 📝 Prepare | 🎓 Sit exams | 📊 Manage |
| --- | --- | --- |
| Create questions one at a time or upload papers from Excel or JSON templates. | Students sign in from devices on the same local network and take active papers. | Staff manage subjects, papers, submissions, and results from the admin pages. |
| Format mathematical questions with LaTeX. | Unsubmitted work can be resumed with saved answers and flags. | Student records can be imported from class spreadsheets. |

## 🧰 What you need

- A computer to run the CBT server.
- Node.js 20 LTS or newer. Install it from [nodejs.org](https://nodejs.org/).
- An internet connection for the first download of the project and its software packages. After installation, the bundled math display files work without an internet connection.
- Microsoft Excel, LibreOffice Calc, or another program that can open and save `.xlsx` spreadsheets if you are importing students or using the bulk-question tool.
- A modern browser, such as Chrome, Edge, or Firefox.
- For a school LAN, student devices and the server computer must be on the same trusted Wi-Fi or wired network.

The server computer can be Windows, macOS, or Linux. The included click-to-start launcher is for Windows; the commands below work on all three.

## 🚀 Set it up

### 1 · Get the project onto your computer

#### The easy way — download a ZIP

1. Open [the TTL CBT project on GitHub](https://github.com/idrismukthar/AnodaCBT_Again).
2. Select **Code**, then **Download ZIP**.
3. Find the downloaded ZIP, right-click it, and choose **Extract All**.
4. Open the extracted `AnodaCBT_Again` folder. This is your project folder.

#### Or, use Git

If Git is already installed, open PowerShell (Windows) or Terminal (macOS/Linux), then type:

```bash
git clone https://github.com/idrismukthar/AnodaCBT_Again.git
cd AnodaCBT_Again
```

Run every command below from inside the project folder. On Windows, open the folder in File Explorer, click the address bar, type `powershell`, then press **Enter**.

### 2 · Install Node.js and the project packages

Check that Node.js and npm are ready:

```bash
node --version
npm --version
```

You should see version numbers. If your computer says it cannot find `node` or `npm`, install Node.js LTS, close and reopen your terminal, and try again.

Now let npm fetch the packages the app needs:

```bash
npm ci
```

Wait for it to finish. You normally only need this step once on each computer.

### 3 · Make your private settings file

The server needs a private key to protect staff login sessions. Create a file named `.env` in the project folder. This file is private and must never be uploaded or sent to anyone.

First, make a random key. Run:

```text
node -e "console.log(require('crypto').randomBytes(48).toString('hex'))"
```

The computer prints a long random value. Keep it private.

#### Windows

1. In PowerShell, run `notepad .env`.
2. If Notepad asks whether to create the file, choose **Yes**.
3. Put these lines in the file, replacing the words after `SESSION_SECRET=` with the random value printed above:

   ```text
   SESSION_SECRET=paste-your-private-random-value-here
   PORT=3000
   ```

4. Save the file and close Notepad.

#### macOS or Linux

Create a file named `.env` in the project folder with the same two lines above. Replace the example value with the random value you generated, then save the file.

If `.env` already exists, do not overwrite it. Keep its existing private settings and ask the person who set up the computer if you are unsure.

The database is normally created at `data/school.db`. You do not need to make that file yourself. Do not put real passwords, student information, or other private information in `.env` except for the random session key.

### 4 · Start the server

Start the CBT server:

```bash
npm start
```

Keep this window open while the CBT is being used. The server is running when the window says it is live on port `3000`. If a message says the session secret is missing, go back to Step 3 and check that `.env` is in the project folder and contains `SESSION_SECRET=...`.

The first start creates the database tables and prepares the subject list. It does **not** create a superadmin account. If this is a new installation, arrange the first superadmin account with the trusted project owner before continuing with administration.

To stop the server, click the PowerShell or Terminal window and press **Ctrl+C**. Start it again later with `npm start`.

### 5 · Sign in as a staff member

Once a superadmin account has been securely set up:

- Staff sign in at `http://localhost:3000/teacher`.
- The superadmin can open the administration page at `http://localhost:3000/admin`.
- The superadmin can add, update, deactivate, or reset staff accounts from **Staff Accounts** (`/admin/staff`).
- A staff member can change their own password from **My Account**.

Staff passwords are stored as password hashes, not as readable passwords. Give staff their login details privately. Never add real usernames or passwords to this README or to source code.

The app has two staff roles: `admin` for staff access to question-setting tools and `superadmin` for administrative controls. Give superadmin access only to people who need it.

### 6 · Add the subjects the school teaches

Sign in as a superadmin, open **Subjects** in the top navigation (or visit `http://localhost:3000/admin/subjects`), and add the subjects offered by the school.

For each subject, select the correct level:

- **JSS** is used by JSS1, JSS2, and JSS3.
- **SSS** is used by SSS1, SSS2, and SSS3.

The same subject name can be added separately for JSS and SSS. Students and question setters only see subjects for the selected level or class. If you have not added a subject, it will not be available for that level when importing students or preparing an exam.

### 7 · Prepare student spreadsheets

The project does not contain a school database or student spreadsheet. Make your own workbook for each class you use. The importer looks for these exact file names in the project folder:

```text
JSS1.xlsx
JSS2.xlsx
JSS3.xlsx
SSS1.xlsx
SSS2.xlsx
SSS3.xlsx
```

You can import one or more classes, but include every class you want to keep in the database before importing. Importing replaces the current student list with the records found in the workbooks. A missing class workbook is treated as having no students in that class.

The first row of each workbook must contain column headings. Use these student-information headings:

| Heading | What to put there |
| --- | --- |
| `admission_no` | The student's school admission number |
| `surname` | The student's surname |
| `m_name` | The student's middle name, if any |
| `l_name` | The student's other/last name, if any |
| `class` | The class, such as `JSS1` or `SSS2` |
| `url` | Optional passport photo filename; leave blank if not using a photo |

After those columns, add one column for every subject taught to that class. The subject heading must match a subject registered in Step 6. Put a mark in a student's subject cell if that student takes that subject; leave it empty if they do not.

Here is a **fictional example only**. Replace it with your own school's records; do not use real student information in test files:

| admission_no | surname | m_name | l_name | class | url | Mathematics | English |
| --- | --- | --- | --- | --- | --- | --- | --- |
| `DEMO-0001` | `Example` | `Sample` | `Learner` | `JSS1` | *(blank)* | `X` | `X` |

The importer treats a non-empty subject cell as “this student takes this subject.” `X` is a simple mark to use. The class in the `class` column should match the workbook's class. If `class` is empty, the importer uses the class in the workbook filename.

### Import student records

1. Make sure the server has been started at least once, so the database has been created.
2. Add the subjects first, as explained in Step 6.
3. Save your class workbooks in the project folder with the exact names shown above.
4. Close the workbooks in Excel or LibreOffice.
5. In PowerShell or Terminal, run:

   ```text
   node importer.js
   ```

6. Read the result. If it says a subject is not registered, add that subject to the correct level in **Subjects**, then run the import again.

> **Important: importing replaces student records.** Before running the importer on a working school database, make a safe backup of `data/school.db` and check that all the class workbooks you need are present and correct. Do not use the example row above as real school data.

### Student photos

Photos are optional. If you use them, put the image files in `public/passports/` and enter each image's filename in the student's `url` cell, for example `DEMO-0001.jpg` for a fictional test record. The image file must be available on the server computer. Never upload real student photos to a public GitHub repository.

### 8 · Create an exam paper

Only a staff member who has been given an account can use the question-setting area.

### Build a paper one question at a time

1. Sign in at `http://localhost:3000/teacher`.
2. Open **Question Setter**.
3. Select **New Exam**.
4. Choose the academic session, term, class, subject, and duration. Sessions are generated starting at 2025/2026 and advance automatically each year.
5. Add each question and its four answer choices.
6. Select the correct answer and save the paper.

### Add many questions from Excel

Bulk upload is a feature inside **Question Setter**, not a separate project:

1. Sign in as a superadmin and open **Question Setter**.
2. Select **Upload Bulk Questions for Excel**. You can also use `http://localhost:3000/admin/bulk-upload`; it opens the same tool.
3. Select the academic session, term, class, subject, and exam duration.
4. Select **Download Excel Template**. Keep the column headings exactly as they are.
5. Remove the example row and add one question per spreadsheet row. Fill in `Question`, `A`, `B`, `C`, and `D`.
6. In `Correct_Index`, enter a **number**, not a letter:

   | Correct answer | Number to type |
   | --- | --- |
   | A | `0` |
   | B | `1` |
   | C | `2` |
   | D | `3` |

   For example, if the correct answer is C, type `2` in `Correct_Index`.
7. `Image_URL` is optional. Leave it empty if the question does not have an image.
8. Save the workbook as `.xlsx`, choose it on the page, then select **Convert & Deploy Exam**.

The headings must remain `Question`, `A`, `B`, `C`, `D`, `Correct_Index`, and `Image_URL`. Every question needs question text, all four choices, and a correct-answer number from 0 to 3. Use `$...$` or `$$...$$` around LaTeX mathematics when appropriate. The math-rendering files are included in the project so equations can display without fetching MathJax from the internet.

After the paper is saved, a superadmin must turn it on from **Exam Control** (`/admin`) before students can see it.

### Add or edit a paper using JSON

1. In **Question Setter**, select **Upload Bulk Questions for Json**.
2. Choose the academic session, term, class, subject, duration, and number of questions, then select **Download JSON Template**.
3. Fill each question's `text`, four `options`, and `correct` answer index (`0` to `3`). `image` is optional. Keep the generated `questionId` values so each question keeps its unique ID when edited later.
4. Choose the finished `.json` file and select **Save JSON Paper**. The paper is stored in SQLite with a unique paper ID, academic session, and term.
5. In the Exam Library, choose an academic session and term from the dropdowns, then select a class from the horizontal class buttons below to see its papers. Use **Edit** to revise a paper, the download icon to save its JSON for another editor, or the delete icon to remove it. Deleting is blocked while a paper is active or has an unfinished student attempt; recorded results are kept.

Each academic-session/term/class/subject combination has one saved paper; saving another paper for the same combination updates that paper. Exam Control groups papers by class and filters them by academic session and term. Exam activation, student completion, and results are tied to the selected saved paper, so papers from different sessions remain separate. A paper cannot be switched while students still have an unfinished attempt for another saved paper.

When upgrading an existing database, papers saved from 2025 onward are assigned a session from their original saved year; older records default to the current session. Review existing papers in **Edit JSON** and select the correct session if needed.

### 9 · Let students take exams

The student login page is `http://localhost:3000/`. Each student signs in using the student's own admission number, surname, and class. Do not put real login details in examples, screenshots, source code, or public support messages.

Students can only take a paper when all of these are true:

1. The student is in the imported student list.
2. The paper is saved for that student's class and a subject the student takes.
3. A superadmin has made the paper active.

The exam page shows the time limit. A student who has started but not submitted a paper can return and resume it; saved answers and flags are kept in the database.

### 10 · Review and verify student answer scorecards

Open **Results** in the staff navigation, then choose the term, class, and subject. A submitted student's **See answers · Excel** button downloads a workbook named with the student, class, term, and subject. Its Answers sheet lists every question, the selected option, the correct option, and whether the response was correct.

Question-level audits are retained for submissions recorded after this feature is enabled. Earlier result totals are preserved, but the application did not retain their per-question answers, so those records cannot be reconstructed into an audit.

Each workbook includes an HMAC-SHA256 integrity signature. To check a received workbook, return to **Results**, choose **Verify an exported scorecard**, select the file, and choose **Verify file**. A valid signature means the signed answers and score match the server-issued report; edits to those values are detected. Excel files are editable, so treat this as tamper detection rather than password protection.

### 11 · Let other computers connect

On the server computer, `http://localhost:3000` opens the site. Other computers cannot use the word `localhost` to reach your server; they need the server computer's local network address.

1. Keep the server running.
2. On a Windows server, open PowerShell and run `ipconfig`. On macOS or Linux, find the computer's local network IP address in its network settings.
3. Find the **IPv4 Address** for the Wi-Fi or Ethernet network being used.
4. On another device connected to the same network, open `http://SERVER-IP:3000`, replacing `SERVER-IP` with that address.
5. If the browser cannot connect, check that both devices are on the same network and that the server computer's firewall allows the connection.

For example, the address has this shape: `http://192.0.2.10:3000`. This is a documentation-only example address; use the address shown on your own server computer.

The app is intended for a trusted local network. It is not configured for safe public-internet access or HTTPS. Do not expose it directly to the internet.

## ⚠️ Windows launcher: read this before using it

`Start Cbt Exam.bat` starts the app **by running `node importer.js` first**. The importer replaces the student list using the Excel workbooks in the project folder, and then the launcher starts the server.

Only use this launcher when you deliberately want to import/replace the student list and have checked your workbooks and database backup. To start or restart the server **without importing students**, use:

```text
npm start
```

## 🔒 Keep data private and make backups

The following items can contain private information or important school work. Keep them out of public GitHub repositories and send them only through an approved secure method:

- `.env` (contains the session secret).
- `data/school.db` (contains student, staff, exam progress, and result records).
- Student workbooks such as `JSS1.xlsx` and `SSS1.xlsx`.
- Real student passport photos in `public/passports/`.
- Exam pictures in `public/exam_images/`.
- Real examination papers or any export containing private information.

The repository's `.gitignore` is set up to exclude several of these files, but still check what you are uploading before every GitHub push. Never assume that a private file is safe to upload.

To make a backup, stop the server with **Ctrl+C**, then copy `data/school.db` and any required exam or image files to a secure location that only authorized people can access. Do not put the backup inside a public repository. Restart the server with `npm start` when finished.

The server uses local in-memory web sessions by default. Restarting the server signs staff out. Exam attempt progress is saved in the SQLite database, so it remains available after a restart.

## 🧭 Common problems

| What you see | What to do |
| --- | --- |
| `node` or `npm` is not recognized | Install Node.js LTS, close and reopen your terminal, then try the version commands again. |
| The session secret is missing | Create or correct `.env` in the project folder. It must contain a `SESSION_SECRET=` line. |
| The server says the port is already in use | Another program or CBT server is using port 3000. Stop the other server, or choose another unused `PORT` in `.env` and use that port in the browser address. |
| Staff login does not work on a fresh install | There is no built-in default account. Ask the trusted project owner to securely provision the first superadmin account. |
| A subject is missing | Add it under the correct JSS or SSS level on the **Subjects** page. Subject names in student spreadsheets must match. |
| Student import reports an unregistered subject | Add that subject to the catalog, check the workbook heading, then run `node importer.js` again. |
| No students appear after importing | Check the workbook filename, the first worksheet, the `admission_no` heading, and that at least one student row has an admission number. |
| A student cannot sign in | Check the imported admission number, surname, and class. The student must be in the database. |
| A student cannot see an exam | Check that the paper was saved for the correct class and subject, that the student's record includes that subject, and that the superadmin activated the paper. |
| Another device cannot open the site | Make sure the server is running, both devices use the same local network, you used the server's IPv4 address rather than `localhost`, and the firewall allows the connection. |

## 🗺️ Project map

| File or folder | What it is for |
| --- | --- |
| `server.js` | Starts the website and handles student, staff, exam, and administration requests. |
| `importer.js` | Reads the class Excel workbooks and replaces the student list in the database. |
| `package.json` and `package-lock.json` | List the software packages and the start command. |
| `views/` | The pages shown in the web browser. |
| `public/` | Browser styles, scripts, MathJax files, and optional images. |
| `public/mathjax/` | Local math display files used for equations, including when the server has no internet access. |
| `data/exams/` | Legacy JSON paper sources imported into SQLite at startup; new papers are stored in `data/school.db`. |
| `data/school.db` | The local SQLite database, created when the server starts. Do not publish it. |
| `.env` | Private settings on your computer. Create it locally; never commit it. |
| `Start Cbt Exam.bat` | Windows shortcut that imports student spreadsheets and then starts the server. |

## ✅ Tests

The current `npm test` command is only a placeholder; it does not run a real automated test suite. For a basic startup check, run `npm start` and confirm the server reports that it is live on port 3000. Use a separate test database and fictional records for any practice imports or exam attempts.

---

<div align="center">
<strong>Built for clear, confident exams.</strong><br>
<sub>The Leaders Memorial Private School · TTL CBT</sub>
</div>
