# Attendance Tracker for Zoom Classes

This project is a **simple attendance workflow** for online Zoom classes.

Goal:
- You send one attendance link before class.
- Students open the link and enter their name.
- Responses are saved automatically in an Excel sheet.
- You can see **who attended and on which date**.

---

## Option A (No coding): Microsoft Forms + Excel (Recommended)

This is the easiest if you want data directly in Excel.

### 1) Create the attendance form
1. Go to [Microsoft Forms](https://forms.office.com/).
2. Click **New Form**.
3. Name it: `Zoom Class Attendance`.
4. Add fields:
   - **Student Name** (Text, required)
   - **Student Email** (Text, optional but recommended)
   - **Class Date** (Date, required)
   - **Class Slot** (Choice, required) with options like:
     - `Tuesday`
     - `Friday`
5. In form settings, allow one response per person if your school accounts are available.

### 2) Connect to Excel
1. In the form, click **Open in Excel**.
2. Save the workbook in OneDrive/SharePoint.
3. Keep this workbook as your master attendance file.

Every submission will create one row with timestamp + student details.

### 3) Share link before each class
1. Click **Collect Responses** in Microsoft Forms.
2. Copy the form link.
3. Send it in Zoom chat 5–10 minutes before class starts.
4. Ask students to submit during the first few minutes.

### 4) Track attendance by day
In Excel, create a summary with PivotTable:
1. Select your responses table.
2. Insert → **PivotTable**.
3. Set:
   - Rows: `Class Date`
   - Values: `Student Name` (Count)
   - Optional filter: `Class Slot`

This gives you attendance count per class date.

### 5) See who missed class
Create your class roster in another sheet (`Roster`) and compare against submission names using `XLOOKUP` or `COUNTIF`.

Example formula (in `Roster!B2`):
```excel
=IF(COUNTIF(Responses!B:B, A2)>0, "Present", "Absent")
```
- `A2` = student name in roster
- `Responses!B:B` = name column from form responses

---

## Option B (Google Form + Excel export)
Use Google Forms if you prefer Google ecosystem:
1. Create form with Name + Date fields.
2. Responses go to Google Sheets.
3. Download as `.xlsx` weekly (File → Download → Microsoft Excel).

---

## Recommended class workflow (Twice a week)
For each class:
1. Start Zoom.
2. Send attendance form link in chat.
3. Give a 5-minute attendance window.
4. Close attendance reminder.
5. Review Excel sheet after class.

For weekly reporting:
- Use PivotTable to show attendance on both class days.
- Keep one workbook for the full term.

---

## Tips for accurate attendance
- Make `Student Name` required.
- Add `Student Email` to avoid duplicate names.
- Add a hidden/short “class code” shown in Zoom to prevent outsiders from submitting.
- Lock edits to the Excel workbook (only you can edit).

---

## What you need
- A Microsoft account (for Forms + Excel online).
- Your student list (roster) in Excel.
- The attendance form link to share every class.

