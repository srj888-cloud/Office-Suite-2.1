# e-Office Suite 2.1 — release notes (20 November 2026)

## New: tabs

- The home page is now a row of tabs: **Home, Letter, Proceedings, Circular, RTI, Notes, Drafts, Templates, Files, Quick Guide, Settings**. Each app opens inside its tab and stays open, so you can switch between a letter and a proceedings without losing anything. The address remembers the tab (`#letter`), so reload or a bookmark opens the same tab.
- **Home** shows the reminders due from the files' reminder diaries and the schedules. The office profile is the 🏢 button at the top right (a red dot when it is not set up or has unsaved changes).
- **📂 Drafts** tab lists every draft, newest first, with a search box (any word in the title or the text, Malayalam or English) and Letter / Proceedings / Circular filters. **Open** takes you to the draft's app tab; 🗑 deletes it. **⧉ Clone** makes a copy of a draft and opens it, so you can edit the copy while the original stays as it was (also in each app's 📂 Drafts window). The copy keeps the File No., template and data sheet; its note starts empty. Copies are marked *⧉ copy*. In the draft lists (Drafts tab, Drafts window, Files, Notes) a title that starts with the office name is shown without it, so the subject words are in sight; point at it for the full title. The draft itself is unchanged.
- **Drafts without a subject or title are not saved.** A new draft is kept once it has a subject or title (or a File No.); until then the bar says **⚠ No subject**, and you are asked before the text is lost. Clearing the subject of a saved draft keeps its last name.
- **📂 Drafts → Open a draft file** opens a file saved with **Download Draft** as a new draft (this was Upload file under Template; it used to replace the draft that was open).
- **Excel tables fit the page.** A table no longer runs past the right edge: it keeps to the page width, and a long number or code (an account number, a register number) wraps onto a second line inside its cell. Columns are sized to their text, so Malayalam words are not broken. The text is 13pt, 12pt for 5–6 columns and 11pt for 7 or more (a little smaller if still needed). English letters and numbers in a table are in Times New Roman, so they no longer look bold; Malayalam stays in mandaram. A table of 6 or more columns takes the full width of the text. Names and other words are kept whole; only numbers and codes wrap. Tables in older drafts get the new layout too.
- **Merged cells in Excel tables:** Letter, Proceedings and Circular read an Excel file the same way. Merged cells stay merged (headings over two rows or columns, a merged *Total*), also in Edit Table, when a row or column is deleted, and in a split table. Dates and amounts are as Excel shows them, line breaks inside a cell are kept, and empty rows and columns around the table are left out. All three also take a .csv file. A table uploaded earlier in Letter or Circular from a file with merged cells has to be uploaded again.
- **Header rows of a table** are bold, with no fill colour. A heading of two rows is bold in both and repeats after a split.
- **Line spacing in tables** is 1.15 in all the apps; Letter and Circular tables had a much wider one.
- **Upload Excel shows the table first:** a window shows the table as it will be in the draft, and a workbook with more than one sheet lets you choose the sheet. **Insert table** puts it at the cursor. More files at once are shown one after the other.
- **📋 Paste from Excel:** copy the cells in Excel (or Google Sheets, Word) and paste them, with no file to save. Merged cells are kept.
- **⟳ Replace** on a table's card puts a corrected file, or pasted cells, in place of the table. Its place in the text and its splits stay; changes made in Edit Table are lost.
- **Column widths can be dragged in eOffice** also in a table with merged cells, and numbers get a little more room so the last digit stays on the line.
- **Numbered points and bullets are aligned:** in lines starting with `#`, `##`, `###` or `*`, the second line starts under the text of the point, not at the margin, in the preview and in the copy for eOffice. Each level is moved in one step; the steps are made with hard spaces, as eOffice drops the column widths. In eOffice the points are a table without borders, so the columns can be dragged. Older drafts get this too. Paragraphs numbered with *Number paragraphs* are as before.
- **Line spacing of the body** is the same as that of the subject and reference: 1.3 in Letter and Circular, 1.2 in Proceedings (it was 1.15), for paragraphs and numbered points, in the preview and in the copy for eOffice. Excel tables keep 1.15.
- **Proceedings copy:** the words *margin* and *padding* in the text (as in *margin money*) no longer remove the words after them from the copy for eOffice.
- **[TABLE_1]** marks the place of a table in all the apps. Letter and Circular used `{{TABLE_1}}`; older drafts and templates with it still work.
- **Proceedings:** the signature no longer falls outside the page in the preview when a cell of a table has a line break.
- **Edit Table:** the editor stays inside its panel (it scrolls sideways for many columns) and uses the full width of the table card. A 🗑 above each column deletes that column, after asking.
- **Special characters:** under the Formatting Guide, buttons for ₹ ½ ¼ ¾ ⅓ ⅔. Click into a field, then a character: it goes in at the cursor.
- **More than one approving officer:** Settings → Office Profile → **Other approving officers** takes any number of officers, each with a name, designation, Proceedings Title and From Address (Malayalam and English). Every draft then has an **Approving officer** list; choosing one changes the name, designation, Proceedings title and From address together. An empty Proceedings Title or From Address uses the office head's. The choice is kept with the draft and in templates. RTI replies always have the S.P.I.O.
- **Officer's name is optional:** each draft has a tick, **Print the officer's name above the designation**. Untick it when the digital signature in eOffice already has the name. The start value for new drafts is in the Office Profile; drafts already saved keep the name.
- **Header images for Malayalam and English:** Letter/Circular and Proceedings each have two header images; the draft's language picks one. With only one uploaded, it is used for both. A Proceedings by an officer with their own title shows that title as text, as the picture has the office head's.
- **Proceedings Title with address:** in the office profile, the Proceedings Title box takes more than one line. The first line is the underlined title; lines below it (the office address, phone, email) print under it in smaller text, in the preview and in the copy for e-Office.
- **Two logos and ഭരണഭാഷ - മാതൃഭാഷ:** Settings → Header & Logo has Logo 1 and Logo 2, each with its own size and a position: **Top left**, **Top centre** (above the office name) or **Top right**. The logos share one row at the top of the draft, with the office name and address below. Below them, tick **Show on every draft** to print **"ഭരണഭാഷ - മാതൃഭാഷ"** (bold, in quotes) at the top left of every Letter, Proceedings and Circular, in the same row as the logos, also when the header is left out of the copy. The text can be changed, or an image used instead.
- **Header image made for you:** in Settings → Header & Logo, **Make from logos & text** draws the header as the app shows it with Logo with text (ഭരണഭാഷ line, logos, office name, address) as a sharp picture, about 1900 pixels wide, trimmed to the edges so it has no margin of its own, and chooses it as the header image. **Proceedings now has its own header image** (with the Proceedings title and address), and a **Header image** choice like Letter and Circular. Make the image again after changing the logos or the profile. You can still upload a header picture made elsewhere.
- **Mandaram font from a file:** most computers do not have mandaram. The font is not part of the suite (© C-DIT), so it is not on the website: in Settings → Header & Logo → **Font**, load your own copy of *Mandaram-Regular.ttf* once and this browser keeps it; all apps and **Make from logos & text** use it, so header images come out in mandaram on any computer. When mandaram is neither installed nor loaded, the Home tab says so, with **Load font file** and a link to the download page on kerala.gov.in (kerala.gov.in/malayalamfont).
- **📁 Files** tab groups the drafts by their **File No.** (`GCUDM/100/2026-A1`); spaces, capitals and leading zeros don't matter, and text after the number is ignored. Each file has a **description** and an **Open / Closed** status. Filter by Open / Closed and by section (A1, A2…), and search by file number, description or draft title. **+ New file** starts a file before any draft exists. Deleting a draft never deletes a file; file descriptions are in the backup file.
- **Planner** on each file page: the steps of the work, for example *Convene purchase committee meeting → Administrative Sanction → Tender/Quotation Notice → Purchase Sanction → Supply Order → Payment*. Tick a step **done** (the date is kept; click again to undo); the first step not done is marked **Next**, and the Files list shows the progress (`●●○○○○ 2 of 6 · Next: …`). Link a step to one of the file's drafts. **✍ Draft** starts a new draft for the step (blank or from a template, in the step's app or another) with the **File No. filled in**, and links it to the step when it is first saved. **✎ Edit steps** renames, moves, removes and adds steps.
- **Ready-made plans** (Purchase of equipment, Fund received, Constitution of a committee, RTI application), chosen when you make a file or added later. Change them in **Settings → File plans**: `# Name` starts a plan, one step per line, `| Letter` / `| Proceedings` / `| Circular` / `| RTI` says where its draft is written. Plans are in the backup file.
- **⏰ Reminder diary** on each file page: when a letter goes out and a reply is needed, add a reminder (what to follow up, the draft, despatched on, remind on; quick 7 / 15 / 30 days). **📮 Despatched** on any of the file's drafts fills it in for you. **✓ Reply received** closes it, **+7 days** moves it on, ✎ edits; closed reminders stay under *Show closed*. The Files list shows `⏰ 1 due` on a file with a reminder due.
- **Home → ⏰ Reminders** lists the reminders that are overdue, due today or due within 3 days, with Reply received, +7 days and 📁 Open file; the Home badge now counts schedules and reminders. **📆 Calendar file** downloads the reminder dates for Google Calendar or Outlook.
- **📁 File** in each app's draft bar opens the draft's file (by its File No.) in the Files tab. The **📂 Drafts** tab shows each draft's file number; click it to open the file. When the form is narrow, the draft bar shows 📂 and 📝 without their words so it stays on one line.
- The **Quick Guide** has sections on Files, the Planner and the Reminder diary.
- **More room for the draft**: on the Letter, Proceedings, Circular and RTI tabs the suite's title bar and tab row are hidden, so the app fills the screen (about 100 px more on a 15-inch laptop). **☰** at the left of the app's bar (or **Alt+M**) brings them back over the app; picking a tab, clicking in the app or **Esc** hides them again. A red dot on ☰ means reminders or schedules are due. **📌 Keep menu shown** in the title bar keeps them on screen always (remembered in this browser); **📌 Hide menu on drafts** turns hiding back on. The other tabs are unchanged.
- **RTI** has its own tab: it opens Letter with the RTI profile and the Appellate Authority section. Without an RTI profile it shows a button to fill one in.
- **Settings** is a tab, with a new **Backup** sub-tab for backing up and restoring drafts and templates. Saving the profile reloads the open apps with the new details (each saves its draft first).

## New: one look for all the apps

- Letter, Proceedings, Circular and RTI now match the suite: a light page, dark navy title bars, and the form and preview side by side, edge to edge, with no purple background. Each app keeps its colour as a thin line on top of its bars (blue, green, purple; red for RTI replies). The preview shows the A4 page on a grey desk. Printing and the eOffice copy are unchanged.
- **One compact title bar** on the form: `[മലയാളം|English] [Template ▾] [Mail merge]   ✓ 10:19 am · 📂 Drafts · 📝 Note · ⛶`. The "Letter Details" title is gone and the form starts at File No. **Template ▾** opens a small menu: **📑 Templates** and **💾 Create template**. **Mail merge** opens the merge box only when needed; while a sheet is loaded the button shows the row ("Row 2 of 3"). The placeholder line stays at the top of the form.
- **📋 Copy for eOffice** is at the top of the preview, always in sight (and in the form bar when the form is above the preview or the preview is hidden). **▾** next to it holds the "include in the copy" ticks and 💾 Download Draft; the block at the bottom of the form is gone. **Alt+C** copies from anywhere in the app (Ctrl+Shift+C belongs to the browser). The copied content is exactly as before.
- **File No. check before the copy:** Copy for eOffice first shows the draft's File No. in large letters, with the file's description from the Files tab, to compare with the file open in eOffice. **Enter** copies; **Change it** goes to the field. If the File No. is empty it says so. It also warns when the number still has a {placeholder}, does not look like an eOffice number, belongs to a file marked Closed, or came unchanged from the original of a copy or from the template. In mail merge it shows the number of the row.
- The grey hint text inside the fields ("Enter subject", "Enter reference", "Enter title" …) is gone from all the apps; the fields start empty.
- **RTI replies**: a paragraph is printed just above the Appellate Authority, by default "ഈ മറുപടിയിൽ തൃപ്തനല്ലെങ്കിൽ 30 ദിവസത്തിനകം താഴെ പറയുന്ന അപ്പീൽ അധികാരിക്ക് അപ്പീൽ സമർപ്പിക്കാവുന്നതാണ്." (in English for English replies). Edit it for one letter, or empty it to leave it out.
- **Proceedings**: pasted in e-Office, the space below the title heading and between *(Present: …)* and the title was much bigger than in the preview; it now matches the preview.
- **Hide ⟩** on the preview gives the form the full width while you type; **⟨ Preview** brings it back. The choice is remembered in this browser.

## New: notes for drafts

- **📝 Notes** tab: a short note on each draft for the officers, to paste in the eOffice note sheet. Each draft has its own note (not numbered); it is saved as you type.
- Above the note, a panel of common words in groups (സമർപ്പണം, പരിശോധന, നിർദ്ദേശം, വാക്കുകൾ, English). Click one to add it at the cursor.
- **Settings → Note words**: change the word list (one per line, `# Name` starts a group), or go back to the starter list.
- **📋 Copy for eOffice** copies the note, ready to paste.
- The draft list starts at **--- Select ---**: choose the draft the note is for, or write a note without a draft (kept on its own). The 📝 Note buttons open their draft's note directly.
- **📝 Note** in each app's draft bar (inside the suite) and in the Drafts tab opens that draft's note. Drafts with a note are marked in the Drafts tab; deleting a draft deletes its note.
- Notes and your note words are in the backup file.
- **Chillu spelling**: Malayalam chillu letters can be stored two ways — the atomic letters (ർ ൽ ൾ ൻ ൺ) or the older ര്‍ ല്‍ ള്‍ (letter + ് + an invisible joiner), which Windows InScript types. Note words and phrase suggestions now follow your spelling: the field's own, or the one you last typed, so a note never mixes the two.
- The suite now opens the apps with its version stamp, so after an update the apps never show an old cached page.

## New: schedules on the Home tab

- List recurring work (Yearly, Half-yearly, Quarterly, Monthly, Weekly) and one-time work, each with its next due date. Suggestions to start with: Annual Stock Verification, Constitution of various committees, Professional Tax, Income Tax filing, Non-Plan allotment.
- Sorted by date. **Overdue** work is red; work due today or within its reminder days (set per item) is amber. The Home tab shows how many need attention.
- **✓ Done** moves recurring work to its next date (a date on the 31st stays on the month's last day) and one-time work to **Completed**; **Undo** right after.
- Link a template: **✍ Draft** opens a new draft from it in the right tab.
- **📆 Calendar file** downloads an `.ics` file with all the dates, repeats and reminders for Google Calendar or Outlook.
- Schedules are in the backup file (**Settings → Backup → Back up everything**, or the Drafts window in any app).

## New: templates with placeholders + mail merge

- **Settings → Data sheets**: upload your Excel workbook (one table per sheet: staff list, students, suppliers…) or a CSV file (kept as one sheet) once; it is kept in this browser. Each sheet shows its rows and columns; click it to see the rows, with a search box. Dates are shown as 01-04-2026; empty rows and columns are left out. **⟳ Replace file** (or uploading a file with the same name) brings it up to date and says which sheets are no longer in the file; ✎ Rename, ⬇ Download (the Excel file back) and 🗑 Delete.
- **📚 Saved data** in Mail merge lists *Workbook › Sheet*: choose one and its rows load at once, as an uploaded CSV would (the placeholder check, Prev / Next, All Drafts all work the same). **⬆ Upload CSV / Excel** is unchanged. The draft remembers the sheet and loads it again when reopened.
- **Search rows** above the mail-merge rows finds a person in a long sheet; Prev / Next then step through the matching rows only.
- **A template links a saved sheet** (Create template, or Templates → Edit): a draft started from it loads that sheet by itself. This takes the place of the Google Sheet link; links saved earlier are kept and shown until you choose a sheet. **Download templates** includes the sheets the templates use, and **Upload templates** saves them on the colleague's computer (Settings → Data sheets).
- Data sheets are in the backup file (**Settings → Backup → Back up everything**, or the Drafts window in any app). Restoring adds the sheets you don't have and newer copies of the ones you have; templates keep their links. The backup holds the values, not the Excel file itself, so ⬇ Download of a restored workbook gives a new Excel file with the same values.
- The **Quick Guide** has a section on Data sheets.

- **💾 Create template** in every app saves the form (with `{placeholders}` such as `{Name}`, `{Amount}`) under a name you type (the box starts empty; the subject is not used), optionally with the saved data sheet it uses. In a draft started from a template, **Update “…”** puts your changes into that template in one click (it warns if placeholders would be lost), or **Save as new** keeps both.
- **Create template on an empty form** does not ask for a name yet: a note at the top of the form says what to fill in, with its own **Save template** button. The form is not kept as a draft meanwhile.
- **Data sheet while creating a template:** the note has a **Data sheet** list and **⬆ Upload** for an Excel or CSV file (it is saved with the others in Settings → Data sheets). The sheet's `{placeholders}` are then listed in the note, which stays in sight while you type; the template is saved with that sheet.
- **Click a `{placeholder}` to copy it**, in the note or in the blue row of the mail merge table, and press Ctrl+V. The cursor stays in the field you were typing in.
- **Wide data sheets:** the mail merge table no longer breaks words into single letters; it scrolls sideways, and the placeholder and column name rows stay at the top.
- **Use** in the Templates window opens a new draft from a template. The draft you were working on stays saved.
- **📑 Templates** tab on the main page: the templates of Letter, Proceedings and Circular in one list, with a search box, filters, the ones used last at the top and the title or subject of each. **Use** starts a new draft in the right tab; Edit, Duplicate, Delete, Download and Upload are there too.
- **Categories** for templates (Salary, Purchase, Leave… or your own): type or choose one in Create template or **Edit**, then filter by it.
- **⋯** on a template has **Duplicate** (a copy to change; the original stays), Update with current form and Delete. **Delete has ↩ Undo**, until the page is closed or reloaded.
- **✍ Fill in details**: a new draft from a template with `{placeholders}` asks for each detail in a small form and puts it everywhere it belongs, with no Excel sheet. Boxes left empty keep their placeholder; **✍ Fill in** on the placeholder line opens the form again. It does not open by itself when the template has a data sheet (Mail merge fills those).
- **📑 Templates** window: a search box (any word in the name, subject or text), the ones you used last at the top, and the title or subject of each; Use, Edit (name, category, data sheet), ⋯ (Duplicate, Update with current form, Delete), Download templates / Upload templates (to share with colleagues).
- **Mail merge check**: after uploading the CSV, the app lists any placeholder that has no matching column (with a "did you mean…" hint) and the columns that are not used. Capital letters are ignored (`{name}` = `Name`).
- **📊 Open data sheet** opens the Google Sheet of a template saved with one earlier, ready to download as CSV and upload in Mail Merge.
- Placeholders are now filled everywhere: also in Excel tables, and in Letter's Copy To and Enclosures in the preview.
- **Back up drafts & templates**: the backup file now includes templates.
- Templates saved by older versions are moved over automatically.

---

# e-Office Suite 2.0 — release notes (19 November 2026)

## New

- **⚙ Settings panel** on the home page with tabs for Office Profile, RTI Profile, Header & Logo and Phrases. The home page now shows a short profile summary and the app cards.
- **Drafts saved in the browser** — automatic saving while typing, **📂 Drafts** window in every app (open, delete, new draft), **Recent drafts** on the home page, and **Back up all drafts / Restore backup** (one file with drafts and phrases). A reload reopens the same draft.
- **Phrase suggestions** — type the first letters of an office phrase (Malayalam InScript or English) and press Tab. 58 starter phrases; **★ Save as phrase** for your own; Ctrl+Space shows all; manage them in Settings → Phrases with **Download phrases / Upload phrases**.
- **Profile files** — buttons renamed to **Upload profile** and **Download filled profile** (now always includes the RTI section), plus a new **Download sample profile**.

## Changed

- Name: **e-Office Suite**.
- Profile fields reordered and renamed (Name of Office Head, Designation of the Approver, Name of S.P.I.O.); Malayalam text under the labels removed.
- Header options renamed **Text only / Logo with text / Header image**; the Header & Logo tab was redesigned and shows what each app really uses.
- One message style in all apps (green for success, red for errors); alert boxes replaced.
- Letter tables get the same border outline as Notice and Proceedings (keeps the outer border in e-Office).

## Fixed

- Saved addresses could be lost when two apps were open in different tabs.
- Header choice did not show in an app that was already open (or reopened with Back/Forward).
- Notice: Clear Form and loading a template removed the To and Copy To sections (Clear Form then failed).
- Proceedings: a failed copy showed "Success!".
- A 0 in Excel data showed as an empty table cell (Proceedings).
- Address titles with special characters showed wrongly in the Letter and Notice dropdowns.
- Letter: importing a template with no To/Reference/Copy To entries left the old first entry.

## Under the hood

- Code used by all three apps moved into `common/` (900–1,100 fewer lines in each app); each app's own details are in its `APP` settings.
- Shared files are linked with a version stamp so browsers load new copies after an update.

## Before updating

Drafts, phrases and the profile live in each user's browser and are kept across the update. On the online version, users who had the old site open should reload the page once.
