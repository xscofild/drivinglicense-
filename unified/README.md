# DriveTheory B Unified — private web app

Single source of truth: the existing spreadsheet with Plan, Mistakes, QuizBank, Reviews and Results. No personal data, IDs, images, passwords or tokens are committed. The existing public PWA and Telegram bot are unchanged.

## Installation (owner only)
1. Open your existing DriveTheory Google Sheet → Extensions → Apps Script.
2. **Use a new bound project if the sheet has no existing script.** If the existing project already contains the bot or a doGet, use a separate standalone Apps Script project and replace the setup function with a private configuration: in Project Settings → Script properties, add DT_SPREADSHEET_ID with the existing sheet ID. Do not commit the ID. Do not paste duplicate function names into an existing bot project.
3. Copy Unified.gs into a script file, and Unified.html into an HTML file named Unified (without extension in Apps Script).
4. In a new bound project run setupUnified once and authorize access. For standalone project with the private property already set, skip setupUnified.
5. Deploy → New deployment → Web app → Execute as: Me → Who has access: Only myself. Never select Anyone. Open the private /exec URL. Use it in your browser or bookmark it. It is not a Telegram Mini App deployment.
6. Optional screenshot intake: set DT_SCREENSHOTS_FOLDER_ID in Script properties to the ID of your existing private screenshots folder. No public sharing.
7. Verify dashboard, then answer a test review and verify the corresponding Reviews row and Mistakes due date. Do not use the bot and web app concurrently during rollout: independent Apps Script locks cannot serialize across projects.

## Scope
Dashboard, current plan, weak topics, adaptive review (due or up to 50 distinct questions), multiple selection and numeric grading, clean private Drive images, source warnings, next review date, answer logging. Video-still questions excluded from automatic review. Official mock exams remain in the licensed school app. Manual result entry for 30-question training and private screenshot intake (question code required); new screenshot questions stay pending until verified in QuizBank. No automatic import, OCR, full catalogue, or Telegram integration claimed. For the official catalogue: https://fahrerlaubnis.tuev-dekra.de/ . 

## QA
Nine pure-logic checks were executed for answer validation, numeric normalization, grading, review dates, year rollover, filtering and deduplication. Live Apps Script deployment and browser integration must be tested by owner. No data migration. Keep the existing bot active until verification; do not run simultaneous reviews across interfaces.
