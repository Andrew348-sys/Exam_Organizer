# Exam Schedule Organizer

A clean, professional web application that helps Kirinyaga University students instantly extract and view their personal exam timetable from the institution's messy Excel timetable files — then export it as a polished PDF.

---

## Features

- **Excel Upload** — drag-and-drop or browse to upload the official `.xlsx` / `.xls` timetable
- **Smart Parsing** — automatically detects time slots, dates, programmes, year/semester codes, unit codes, unit names, and venues from the raw Excel structure; handles duplicates and blank rows gracefully
- **Filtering** — narrow results by Programme, Year of Study, Semester, and (optionally) a specific Unit Code
- **PDF Export** — generates a landscape A4 PDF with a professional header, student details block, clean exam table, and page numbers; no column overflow warnings
- **Responsive UI** — works on desktop and mobile browsers; no installation required

---

## Getting Started

### Option A — Single File (simplest)

Open `exam-schedule-organizer.html` directly in any modern browser. No server needed.

### Option B — Split Files (for GitHub Pages)

```
exam-organizer/
├── index.html      ← main page (links to style.css + script.js)
├── style.css       ← all styles
├── script.js       ← all logic (parser, filter, PDF export)
└── README.md
```

Push the folder to a GitHub repository and enable **GitHub Pages** (Settings → Pages → Branch: `main`, Folder: `/ (root)`). The app will be live at:

```
https://<your-username>.github.io/<repo-name>/
```

---

## How to Use

1. Open the app in your browser.
2. Drop your university Excel timetable onto the upload zone (or click **browse**).
3. Select your **Programme** from the dropdown that appears.
4. Optionally choose **Year of Study** and **Semester**.
5. Click **Generate My Exam Schedule**.
6. Review your personal timetable, then click **Download PDF** to save it.

---

## Tech Stack

| Library | Purpose |
|---|---|
| [SheetJS (xlsx)](https://sheetjs.com/) | Parse Excel files in the browser |
| [jsPDF](https://github.com/parallax/jsPDF) | Generate PDF documents |
| [jsPDF-AutoTable](https://github.com/simonbengtsson/jsPDF-AutoTable) | Render tables inside the PDF |
| Google Fonts (Outfit + DM Serif Display) | Typography |

---

## Author

**Built by Andrew**

---

## License

MIT — free to use, modify, and distribute.
