# Team Capacity Forecast Dashboard

A lightweight, zero-backend HTML dashboard for forecasting your team's capacity over a month. Upload your Excel file and instantly visualise availability, leave, JIRA story points, and project workload by resource — no server required.

---

## Features

- **Upload your Excel file** — drag & drop or click to browse
- **Member availability** — bar chart of available days with leave dates
- **Initiative workload** — donut chart showing story point distribution across projects
- **Project workload by resource** — matrix and per-member tile view showing % of SP per initiative
- **Full JIRA list** — sortable table with initiative badges, assignee avatars, dates
- **Dark mode** — respects system preference automatically
- **No dependencies to install** — Chart.js and SheetJS load from CDN

---

## Quick Start

```bash
# 1. Clone the repo
git clone https://github.com/YOUR_USERNAME/team-capacity-dashboard.git
cd team-capacity-dashboard

# 2. Open in browser — no build step needed
open index.html
# or just double-click index.html
```

---

## Excel File Format

Your Excel file must have **exactly 2 sheets**:

### Sheet 1 — Team

| Name | Leave Dates | Available Days |
|------|-------------|----------------|
| Aadhavan | Apr 18 | 21 |
| Abhishek | Apr 7–8 | 19 |
| Kishore | Apr 14–16 | 18 |
| Ramya | | 22 |

- **Name** — team member's full name
- **Leave Dates** — plain text description (e.g. `Apr 7–8`, `Apr 18`). Leave blank if no leave.
- **Available Days** — number of working days available this month (after deducting leave)

### Sheet 2 — JIRAs

| JIRA ID | Project Initiative | Story Points | Assignee | Start Date | End Date |
|---------|--------------------|--------------|----------|------------|----------|
| PROJ-101 | Customer Portal | 8 | Aadhavan | 01/04/2026 | 10/04/2026 |
| PROJ-102 | Data Platform | 5 | Abhishek | 05/04/2026 | 18/04/2026 |

- **JIRA ID** — your ticket identifier
- **Project Initiative** — initiative / epic name (used for grouping)
- **Story Points** — numeric estimate
- **Assignee** — must match a name from Sheet 1 exactly
- **Start Date / End Date** — any Excel-recognised date format

---

## Generate Sample Data

If you have Node.js installed:

```bash
npm install xlsx
node generate-sample.js
# Produces: sample-data.xlsx
```

Then upload `sample-data.xlsx` into the dashboard, or click **"Load sample data"** in the app to use the built-in demo.

---

## Project Structure

```
team-capacity-dashboard/
├── index.html          # Main HTML shell
├── styles.css          # All styling (light + dark mode)
├── app.js              # Dashboard logic, parsing, charts
├── generate-sample.js  # Node script to generate sample Excel
└── README.md
```

---

## Customisation

### Add more team members
Just add rows to Sheet 1 of your Excel file. Up to 7 members get distinct colours automatically; beyond that colours cycle.

### Add more initiatives
Add more unique values in the **Project Initiative** column of Sheet 2. Up to 7 colour slots are defined.

### Change the month label
The dashboard auto-detects the date range from your JIRA start/end dates.

### Changing avatar colours
Edit the `AVATARS` array at the top of `app.js`:
```js
const AVATARS = [
  { bg: '#E6F1FB', color: '#185FA5' }, // Member 1
  { bg: '#E1F5EE', color: '#0F6E56' }, // Member 2
  ...
];
```

---

## Browser Support

Works in all modern browsers (Chrome, Firefox, Safari, Edge). No IE support.

---

## Tech Stack

| Library | Version | Purpose |
|---------|---------|---------|
| [SheetJS (xlsx)](https://sheetjs.com) | 0.18.5 | Excel parsing |
| [Chart.js](https://www.chartjs.org) | 4.4.1 | Donut chart |

Both load from `cdnjs.cloudflare.com` — no npm install needed to run the app.

---

## License

MIT — free to use, modify, and distribute.
