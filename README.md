# e-Office Suite

A free tool for drafting e-Office documents — **Letters**, **Proceedings** and **Circulars/Notices** — built for Kerala government offices. Drafts are prepared in Malayalam or English and copied into e-Office with the formatting intact.

No installation, no server, no login. Everything runs in your browser and stays on your computer.

## Features

- **Three apps** — Letter Generator, Proceedings, and Circular/Notice, with a live preview as you type.
- **Settings in one place** — click **⚙ Settings** (or the 🏢 office button at the top right):
  - **Office Profile** — fill in your office details once; all apps use them. Use **Download filled profile** / **Upload profile** to move them to another browser or computer, or **Download sample profile** for a file with every field to fill in. Add other approving officers here to choose one in each draft.
  - **RTI Profile** — a separate Name of S.P.I.O., From Address, Designation and Appellate Authority for RTI replies (RTI replies open in the **RTI** tab).
  - **Header & Logo** — upload a logo and/or full header images (Malayalam and English), and choose per app: *Text only*, *Logo with text* or *Header image*.
  - **Phrases** — manage the phrase list, **Download phrases** / **Upload phrases** as an Excel CSV file.
- **Schedules** — on the Home tab, list the work that comes round every year, half-year, quarter, month or week (Annual Stock Verification, Professional Tax, Income Tax filing…) and one-time work, with the next due date. Overdue and due-soon work is highlighted and counted on the Home tab. **✓ Done** moves recurring work to its next date; **✍ Draft** opens a new draft from a linked template; **📆 Calendar file** adds the dates, with reminders, to Google Calendar or Outlook.
- **Notes** — the **📝 Notes** tab holds a short note for each draft, for the eOffice note sheet. Click the common words above the note to add them (change the list in **Settings → Note words**), then **📋 Copy for eOffice**. Open it from **📝 Note** in an app's draft bar or in the Drafts tab.
- **📁 Files** — the Files tab groups drafts by their File No. (as in eOffice, `GCUDM/100/2026-A1`), with a description, Open / Closed status and a planner for each file: the steps done and the next one, with ready-made plans (Settings → File plans) and ✍ Draft to start a step's draft with the File No. filled in. A reminder diary per file (📮 Despatched → remind me if no reply) shows the reminders due on the Home tab.
- **Drafts saved automatically** — every draft with a subject or title (or File No.) is saved in the browser as you type. Reopen it from **📂 Drafts** in the app or from the **📂 Drafts** tab, which lists every draft and finds them by any word in the title or text. **Back up everything** (Settings → Backup) keeps a copy of all drafts, templates, phrases and schedules in one file.
- **Templates with placeholders** — write a draft with `{Column name}` placeholders and choose **Template ▾ → 💾 Create template**. **Use** in **📑 Templates** opens a new draft from it and asks for each detail (**✍ Fill in**); **📑 Templates** (in the app, or the tab on the main page for all apps) to search, sort into categories, duplicate, rename, update, delete, download or upload them.
- **Phrase suggestions** — type the first few letters of a common office phrase (Malayalam with InScript or any keyboard, or English) and press **Tab** to insert it. **Ctrl+Space** shows all phrases. Select text in a form and click **★ Save as phrase** to add your own.
- **Tables from Excel** — upload an Excel or CSV file (choose the sheet, see the table first) or paste cells copied in Excel; merged cells are kept. Edit cells, split long tables, replace a table with a corrected file.
- **Mail merge** — upload a CSV/Excel file (for example downloaded from Google Sheets) whose column headers match the placeholders. The app checks that every placeholder has a column (and points out near misses) and fills them in the preview and the e-Office copy. **📊 Open data sheet** opens the Google Sheet saved with the template, ready to download as CSV (File → Download → CSV).
- **Print ready** — clean A4 printout.
- **Private** — no data leaves your computer.

## How to use

**Online:** open the GitHub Pages link and bookmark it.

**Offline (ZIP):**
1. Download the ZIP and extract it. Keep the **`common`** folder next to the HTML files — the apps need it.
2. Open `index.html` in Chrome or Edge.
3. Click **⚙ Settings**, fill in the Office Profile (Malayalam and English) and click **Save Profile**.
4. Open any app and start drafting.

Note: uploading Excel files (tables, mail merge, data sheets) uses the SheetJS library, which is loaded from the internet.

## Your data

Profile, drafts, notes, templates, phrases and schedules are kept in this browser on this computer. Clearing the browser's data removes them, so use **Back up everything** (Settings → Backup) and **Download filled profile** now and then, and before moving to another computer.

## For maintainers

- Shared code is in `common/` (`office-core.js`, `drafts.js`, `templates.js`, `phrases.js`, `schedules.js` and `notes.js` (index.html only), `office.css`); each app sets its own details in an `APP` object at the top of its script.
- The pages link the shared files with a version stamp (`common/office-core.js?v=…`). After changing anything in `common/` **or in an app page**, raise that number in all four HTML pages: `index.html` also opens the apps with it, so without a new number browsers can show an old page for about 10 minutes.
- `phrases/starter-phrases.csv` is the starter phrase list (also built into `phrases.js`).

## Developed by

Sreejith M, Head Accountant
Govt. Arts and Science College Uduma, Kasaragod
📧 officesuite888@gmail.com
