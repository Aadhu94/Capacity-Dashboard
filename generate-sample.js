/**
 * generate-sample.js
 * Run: node generate-sample.js
 * Produces: sample-data.xlsx  (use this to test the dashboard)
 *
 * Requires: npm install xlsx
 */

const XLSX = require('xlsx');

// ── Sheet 1: Team ─────────────────────────────────────────────
const teamData = [
  ['Name',      'Leave Dates',  'Available Days'],
  ['Aadhavan',  'Apr 18',       21],
  ['Abhishek',  'Apr 7-8',      19],
  ['Kishore',   'Apr 14-16',    18],
  ['Ramya',     '',             22],
];

// ── Sheet 2: JIRAs ────────────────────────────────────────────
const jiraData = [
  ['JIRA ID',   'Project Initiative', 'Story Points', 'Assignee',   'Start Date',  'End Date'],
  ['PROJ-101',  'Customer Portal',    8,              'Aadhavan',   '2026-04-01',  '2026-04-10'],
  ['PROJ-102',  'Customer Portal',    5,              'Abhishek',   '2026-04-01',  '2026-04-08'],
  ['PROJ-103',  'Data Platform',      13,             'Aadhavan',   '2026-04-11',  '2026-04-25'],
  ['PROJ-104',  'Data Platform',      8,              'Kishore',    '2026-04-01',  '2026-04-15'],
  ['PROJ-105',  'Mobile App',         5,              'Ramya',      '2026-04-01',  '2026-04-12'],
  ['PROJ-106',  'Mobile App',         8,              'Abhishek',   '2026-04-10',  '2026-04-22'],
  ['PROJ-107',  'Infrastructure',     3,              'Kishore',    '2026-04-16',  '2026-04-25'],
  ['PROJ-108',  'Infrastructure',     5,              'Ramya',      '2026-04-14',  '2026-04-28'],
  ['PROJ-109',  'Customer Portal',    3,              'Ramya',      '2026-04-15',  '2026-04-20'],
  ['PROJ-110',  'Data Platform',      5,              'Abhishek',   '2026-04-20',  '2026-04-30'],
];

const wb = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(teamData),  'Team');
XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(jiraData),  'JIRAs');

XLSX.writeFile(wb, 'sample-data.xlsx');
console.log('✅  sample-data.xlsx created successfully.');
