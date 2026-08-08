# Job Hunting Tracker — Personal Career CRM

> A modern, responsive, zero-backend **Job Application CRM & Analytics web application** built with HTML5, CSS3, Vanilla JavaScript, SheetJS / XLSX, and LocalStorage.

---

## 🛠️ Tech Stack

| Category | Technologies / Libraries |
| :--- | :--- |
| **Frontend Core** | HTML5 (Semantic Forms & Modals), Vanilla JavaScript (ES6+) |
| **Styling & UI** | CSS3 Custom Properties (Design System), Glassmorphism, CSS Grid & Flexbox, Google Fonts (Inter) |
| **Excel Integration** | [SheetJS / XLSX](https://sheetjs.com/) (Import & Export `.xlsx` spreadsheets via CDN) |
| **Persistence** | Browser `LocalStorage` API (Key: `jobHuntingApplications`) |
| **Architecture** | Client-Side SPA (No backend, no database, no React, no Vue, no Bootstrap) |
| **Development** | VS Code Live Server / Local HTTP Server |

---

## 🚀 How to Run (Zero Setup Required)

This application is 100% standalone and client-side. **No Node.js, no `npm`, no `node_modules`, and no backend server are required!**

### Option 1: Direct File Open (Easiest — Just Double-Click!)
1. Open the project folder in **File Explorer** / **Finder**.
2. **Double-click `index.html`** (or drag and drop it into Google Chrome, Microsoft Edge, Firefox, or Safari).
3. The app will open instantly and is 100% functional out of the box! You can enter jobs, edit, search, filter, export to Excel, and everything auto-saves in your browser.

### Option 2: VS Code Live Server
1. Open the project folder in **VS Code**.
2. Right-click `index.html` and select **"Open with Live Server"**.
3. Access the app in your browser at `http://127.0.0.1:5500`.

### Option 3: Local HTTP Server (Optional)
If you prefer running a local HTTP server from the command line:
```bash
# Using Python:
python -m http.server 8080

# Or using Node/npx (Optional):
npx serve .
```

---

## 📂 Project Structure

```text
job-hunting-tracker/
│
├── index.html            # Core HTML5 layout, form fieldsets, modals, SheetJS CDN
├── style.css             # Modern CSS design system, badges, analytics layout, animations
├── script.js             # Clean Vanilla JS logic, state management, LocalStorage, Excel engine
│
├── data/
│   └── job_hunting_plan.xlsx  # Clean ready-to-use Excel template with all 46 headers
│
├── .gitignore            # Git ignore rules for clean repository uploads
└── README.md             # Project documentation and guide
```

---

## 🌟 Features & CRM Capabilities

* **🤖 AI LLM & Smart Prompt Auto-Fill**: Configure your free Google Gemini API or OpenAI API key (`⚙️ AI Settings`) for 100% precise structured JSON extraction! Paste any raw job posting text, email, or prompt (*"WSO2 hiring Associate SE in Colombo, Hybrid, LKR 200k..."*) and click **"✨ Extract Details & Fill Form"**. Works with AI API keys AND 100% offline out of the box!
* **📷 Screenshot Upload & Clipboard Paste Auto-Fill**: Drag & drop or paste (`Ctrl+V`) any job posting screenshot (LinkedIn, TopJobs, email). Client-side Tesseract.js OCR automatically extracts and populates Company Name, Job Title, Location, Work Type, Platform, Salary, Recruiter Email, Posting Links, and raw Notes with green pulse field animations!
* **Clean Fresh Start**: Starts with 0 applications out of the box, ready for your real job search data (with option to load demo data anytime).
* **Real-time Dashboard Summary**:
  * Metrics for Total Jobs, Planning to Apply, Applied, Interviews, Offers, and Rejected update automatically.
* **Performance Analytics & Insights**:
  * Response Rate %, Interview Rate %, Offer Rate %.
  * Weekly & Monthly application totals, CVs sent count, pending response tracker.
  * Breakdown by Platform (LinkedIn, TopJobs, Indeed, Referral, Company Website, etc.).
  * Breakdown by Application Method with conversion stats.
* **Comprehensive Job CRM Fields**:
  * Company, Job Title, Location, Work Type (Hybrid, Remote, On-site, Unknown), Employment Type.
  * Platform/Source, Vacancy URL ("View Job" button link), Application Method, Submitted Application Link.
  * CV Sent status, CV Version / File name, CV Sent Method, Cover Letter Sent status & notes.
  * Email Application Tracking (Sent To, Subject, Sent Date, Email Status).
  * Recruiter/Contact details (Name, Position, Email, Phone, LinkedIn profile).
  * Referral Tracking (Referred By, Referral Notes).
  * Application Date, Priority (High, Medium, Low), Salary / Salary Range, Expected Salary.
  * Follow-up Tracking (Date, Status, Method) with automated **"Follow up today"** (amber) and **"Follow-up overdue"** (red) alerts.
  * Interview Management (Date/Time, Type, Platform/Location, Preparation notes).
  * Technical Assessment / Test Tracking (Required, Type, Deadline, Status, **"Assessment due soon"** and **"Assessment overdue"** badges).
  * Full multi-line Application Notes.
* **Smart Interactivity & Alerts**:
  * Duplicate Warning alert if an application for the same `Company + Job Title` is submitted.
  * One-click Status quick-update directly from the application table.
  * Quick "Mark Follow-up Sent" button right in the table row.
  * View Full Job Details modal.
* **Instant Search & Multi-Filter**:
  * Full-text search across Company, Job Title, Platform, Method, Recruiter, Location, and Notes.
  * Combined filters by Status, Platform, Application Method, and Priority.
  * Sorting options (Newest, Oldest, Company A-Z / Z-A, Follow-up Date, Interview Date, Priority, Recently Updated).
* **Excel Integration (`.xlsx`)**:
  * Import applications from `.xlsx` files using SheetJS.
  * Save/Export current data to `job_hunting_plan.xlsx` with custom column widths.
  * Native File System Access API support (`showSaveFilePicker`) with automatic web download fallback.

---

## 📊 Excel Column Schema (46 Columns)

`ID` | `Company` | `Job Title` | `Location` | `Work Type` | `Employment Type` | `Platform` | `Job URL` | `Application Method` | `Application Link` | `CV Sent` | `CV Version` | `CV Sent Method` | `Cover Letter Sent` | `Cover Letter Notes` | `Email Sent To` | `Email Subject` | `Email Sent Date` | `Email Status` | `Contact Person` | `Contact Position` | `Contact Email` | `Contact Phone` | `Contact LinkedIn` | `Referral` | `Referred By` | `Referral Notes` | `Applied Date` | `Status` | `Priority` | `Salary` | `Expected Salary` | `Follow-up Date` | `Follow-up Status` | `Follow-up Method` | `Interview Date` | `Interview Type` | `Interview Platform` | `Interview Notes` | `Assessment Required` | `Assessment Type` | `Assessment Deadline` | `Assessment Status` | `Notes` | `Created Date` | `Last Updated`

---

## 📦 Pushing to GitHub (Instructions)

This repository is completely prepared and clean for GitHub.

To publish to your GitHub account:

1. Initialize Git (if needed) & commit changes locally:
   ```bash
   git add .
   git commit -m "feat: Add clean Job Hunting Tracker CRM web application"
   ```
2. Create a new repository on GitHub (e.g. `job-hunting-tracker`).
3. Link your remote repository and push:
   ```bash
   git remote add origin https://github.com/YOUR_USERNAME/job-hunting-tracker.git
   git branch -M main
   git push -u origin main
   ```