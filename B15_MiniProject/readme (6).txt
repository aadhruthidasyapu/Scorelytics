╔══════════════════════════════════════════════════════════════════════╗
║    GNITS RESULT ANALYSIS SYSTEM  –  SETUP GUIDE                      ║
╚══════════════════════════════════════════════════════════════════════╝

PROJECT FILES (put ALL these inside C:\xampp\htdocs\myproject\):
──────────────────────────────────────────────────────────────────────
  ✅ index.php        → Upload page (home page)
  ✅ upload.php       → Excel reader & report generator
  ✅ style.css        → Styling for all pages
  ✅ composer.json    → Library definition
  ✅ README.txt       → This file
──────────────────────────────────────────────────────────────────────

═══════════════════════════════════════════════════════════════════════
  STEP 1: INSTALL COMPOSER  (one-time setup)
═══════════════════════════════════════════════════════════════════════

  1. Open your browser and go to:
     https://getcomposer.org/Composer-Setup.exe

  2. Download and run Composer-Setup.exe
     → Just click Next → Next → Finish (defaults are fine)
     → When it asks for PHP path, point to: C:\xampp\php\php.exe

  3. Close and reopen Command Prompt after installation


═══════════════════════════════════════════════════════════════════════
  STEP 2: INSTALL PhpSpreadsheet LIBRARY
═══════════════════════════════════════════════════════════════════════

  1. Open Command Prompt (search "cmd" in Windows Start)

  2. Type these commands:

     cd C:\xampp\htdocs\myproject
     composer require phpoffice/phpspreadsheet

  3. Wait 1-2 minutes for it to download.
     You will see a "vendor" folder appear in your myproject folder.


═══════════════════════════════════════════════════════════════════════
  STEP 3: START XAMPP & RUN THE PROJECT
═══════════════════════════════════════════════════════════════════════

  1. Open XAMPP Control Panel
  2. Start Apache (click Start button next to Apache)
  3. Open your browser and go to:
     http://localhost/myproject

  4. You should see the upload form!
  5. Upload your Excel results file and click "Generate Report"


═══════════════════════════════════════════════════════════════════════
  YOUR FOLDER STRUCTURE SHOULD LOOK LIKE:
═══════════════════════════════════════════════════════════════════════

  C:\xampp\htdocs\myproject\
  ├── index.php
  ├── upload.php
  ├── style.css
  ├── composer.json
  ├── README.txt
  └── vendor\               ← created automatically by Composer
        └── ...


═══════════════════════════════════════════════════════════════════════
  YOUR EXCEL FILE FORMAT
═══════════════════════════════════════════════════════════════════════

  ✅ File can be .xls OR .xlsx
  ✅ Each worksheet tab = one branch (e.g. EEE, CSE, ECE, IT)
  ✅ Must have columns: Roll No, CGPA, Failures, Sub Pass, Fail
  ✅ This matches your existing GNITS result sheet format


═══════════════════════════════════════════════════════════════════════
  WHY YOUR ORIGINAL CODE SHOWED ERRORS
═══════════════════════════════════════════════════════════════════════

  The original upload.php used fgetcsv() which can ONLY read plain
  text CSV files. Your file is a binary Excel (.xls) file.

  fgetcsv() read raw binary data → found no column at index [1]
  → PHP showed: "Undefined array key 1 on line 22"

  The fix: Use PhpSpreadsheet to properly read Excel files.


═══════════════════════════════════════════════════════════════════════
  TROUBLESHOOTING
═══════════════════════════════════════════════════════════════════════

  Problem: "composer is not recognized as a command"
  Fix: Reinstall Composer, make sure to point it to C:\xampp\php\php.exe

  Problem: "composer require" fails
  Fix: Check your internet connection, or try:
       composer require phpoffice/phpspreadsheet --ignore-platform-reqs

  Problem: Page loads but shows no data
  Fix: Make sure your Excel file has roll numbers (like 22251A0201)
       and CGPA column with a header named "CGPA"


══════════════════════════════════════════════════════════════════════
  GENERATED: Result Analysis System for GNITS
  Compatible with: I B.Tech II Sem R22 Regular Results (Aug 2023)
══════════════════════════════════════════════════════════════════════