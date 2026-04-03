/* ============================================================
   Team Capacity Forecast Dashboard — app.js
   ============================================================ */

// ── Constants ────────────────────────────────────────────────
const AVATARS = [
  { bg: '#E6F1FB', color: '#185FA5' },
  { bg: '#E1F5EE', color: '#0F6E56' },
  { bg: '#FAEEDA', color: '#854F0B' },
  { bg: '#FBEAF0', color: '#993556' },
  { bg: '#EEEDFE', color: '#533AB7' },
];

const PROJ_COLORS = [
  '#185FA5', '#0F6E56', '#854F0B',
  '#993556', '#533AB7', '#3B6D11', '#A32D2D',
];

// ── Utilities ────────────────────────────────────────────────
function initials(name) {
  return name.trim().split(' ').map(p => p[0]).join('').toUpperCase().slice(0, 2);
}

function fmtDate(d) {
  if (!d) return '—';
  return new Date(d).toLocaleDateString('en-GB', { day: '2-digit', month: 'short' });
}

// ── File Upload Wiring ───────────────────────────────────────
document.getElementById('file-input').addEventListener('change', e => {
  const f = e.target.files[0];
  if (!f) return;
  const r = new FileReader();
  r.onload = ev => parseExcel(ev.target.result);
  r.readAsArrayBuffer(f);
});

const dz = document.getElementById('drop-zone');
dz.addEventListener('dragover', e => { e.preventDefault(); dz.style.background = 'var(--color-surface-2)'; });
dz.addEventListener('dragleave', () => { dz.style.background = ''; });
dz.addEventListener('drop', e => {
  e.preventDefault();
  dz.style.background = '';
  const f = e.dataTransfer.files[0];
  if (!f) return;
  const r = new FileReader();
  r.onload = ev => parseExcel(ev.target.result);
  r.readAsArrayBuffer(f);
});

// ── Error Display ────────────────────────────────────────────
function showError(msg) {
  const b = document.getElementById('error-box');
  b.textContent = msg;
  b.style.display = 'block';
}

// ── Excel Parsing ────────────────────────────────────────────
function parseExcel(buf) {
  try {
    const wb = XLSX.read(buf, { type: 'arraybuffer', cellDates: true });
    const s1 = wb.Sheets[wb.SheetNames[0]];
    const s2 = wb.Sheets[wb.SheetNames[1]];
    if (!s1 || !s2) { showError('Please ensure the file has at least 2 sheets.'); return; }
    const teamRaw  = XLSX.utils.sheet_to_json(s1, { defval: '' });
    const jiraRaw  = XLSX.utils.sheet_to_json(s2, { defval: '' });
    buildDashboard(normaliseTeam(teamRaw), normaliseJira(jiraRaw));
  } catch (e) {
    showError('Could not read file: ' + e.message);
  }
}

function normaliseTeam(rows) {
  return rows.map(r => {
    const keys = Object.keys(r);
    return {
      name:          String(r[keys[0]] || '').trim(),
      leaveDates:    String(r[keys[1]] || '').trim(),
      availableDays: parseFloat(r[keys[2]]) || 0,
    };
  }).filter(r => r.name);
}

function normaliseJira(rows) {
  return rows.map(r => {
    const keys = Object.keys(r);
    return {
      id:         String(r[keys[0]] || '').trim(),
      initiative: String(r[keys[1]] || '').trim(),
      sp:         parseFloat(r[keys[2]]) || 0,
      assignee:   String(r[keys[3]] || '').trim(),
      startDate:  r[keys[4]] ? new Date(r[keys[4]]) : null,
      endDate:    r[keys[5]] ? new Date(r[keys[5]]) : null,
    };
  }).filter(r => r.id);
}

// ── Sample Data ──────────────────────────────────────────────
function loadSample() {
  const team = [
    { name: 'Aadhavan', leaveDates: 'Apr 18',    availableDays: 21 },
    { name: 'Abhishek', leaveDates: 'Apr 7–8',   availableDays: 19 },
    { name: 'Kishore',  leaveDates: 'Apr 14–16', availableDays: 18 },
    { name: 'Ramya',    leaveDates: '',           availableDays: 22 },
  ];
  const jiras = [
    { id: 'PROJ-101', initiative: 'Customer Portal', sp: 8,  assignee: 'Aadhavan', startDate: new Date('2026-04-01'), endDate: new Date('2026-04-10') },
    { id: 'PROJ-102', initiative: 'Customer Portal', sp: 5,  assignee: 'Abhishek', startDate: new Date('2026-04-01'), endDate: new Date('2026-04-08') },
    { id: 'PROJ-103', initiative: 'Data Platform',   sp: 13, assignee: 'Aadhavan', startDate: new Date('2026-04-11'), endDate: new Date('2026-04-25') },
    { id: 'PROJ-104', initiative: 'Data Platform',   sp: 8,  assignee: 'Kishore',  startDate: new Date('2026-04-01'), endDate: new Date('2026-04-15') },
    { id: 'PROJ-105', initiative: 'Mobile App',      sp: 5,  assignee: 'Ramya',    startDate: new Date('2026-04-01'), endDate: new Date('2026-04-12') },
    { id: 'PROJ-106', initiative: 'Mobile App',      sp: 8,  assignee: 'Abhishek', startDate: new Date('2026-04-10'), endDate: new Date('2026-04-22') },
    { id: 'PROJ-107', initiative: 'Infrastructure',  sp: 3,  assignee: 'Kishore',  startDate: new Date('2026-04-16'), endDate: new Date('2026-04-25') },
    { id: 'PROJ-108', initiative: 'Infrastructure',  sp: 5,  assignee: 'Ramya',    startDate: new Date('2026-04-14'), endDate: new Date('2026-04-28') },
    { id: 'PROJ-109', initiative: 'Customer Portal', sp: 3,  assignee: 'Ramya',    startDate: new Date('2026-04-15'), endDate: new Date('2026-04-20') },
    { id: 'PROJ-110', initiative: 'Data Platform',   sp: 5,  assignee: 'Abhishek', startDate: new Date('2026-04-20'), endDate: new Date('2026-04-30') },
  ];
  buildDashboard(team, jiras);
}

// ── Chart Registry ───────────────────────────────────────────
let charts = [];
function destroyCharts() { charts.forEach(c => c.destroy()); charts = []; }

// ── Dashboard Builder ────────────────────────────────────────
function buildDashboard(team, jiras) {
  destroyCharts();
  document.getElementById('upload-screen').style.display = 'none';
  const dash = document.getElementById('dashboard');
  dash.style.display = 'block';

  // Enrich members with avatar styles
  const members = team.map((m, i) => ({ ...m, ...AVATARS[i % AVATARS.length] }));

  // Collect initiatives & color map
  const initiatives = [...new Set(jiras.map(j => j.initiative))];
  const projColorMap = {};
  initiatives.forEach((p, i) => projColorMap[p] = PROJ_COLORS[i % PROJ_COLORS.length]);

  // SP aggregations
  const memberInitSP = {};
  members.forEach(m => {
    memberInitSP[m.name] = {};
    initiatives.forEach(p => { memberInitSP[m.name][p] = 0; });
  });
  jiras.forEach(j => {
    if (memberInitSP[j.assignee]) {
      memberInitSP[j.assignee][j.initiative] = (memberInitSP[j.assignee][j.initiative] || 0) + j.sp;
    }
  });

  const memberTotalSP = {};
  members.forEach(m => {
    memberTotalSP[m.name] = initiatives.reduce((s, p) => s + (memberInitSP[m.name][p] || 0), 0);
  });

  const initTotalSP = {};
  initiatives.forEach(p => {
    initTotalSP[p] = jiras.filter(j => j.initiative === p).reduce((s, j) => s + j.sp, 0);
  });

  const totalSP    = jiras.reduce((s, j) => s + j.sp, 0);
  const totalAvail = members.reduce((s, m) => s + m.availableDays, 0);
  const leaveCount = members.filter(m => m.leaveDates).length;

  // ── Render HTML ──────────────────────────────────────────
  dash.innerHTML = `
    <div class="dash-header">
      <div>
        <h1>Team Capacity Forecast</h1>
        <p class="subtitle">${new Date().toLocaleString('default',{month:'long',year:'numeric'})} &nbsp;·&nbsp; ${members.length} members &nbsp;·&nbsp; ${jiras.length} JIRAs</p>
      </div>
      <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap">
        <span class="dash-period">${getMonthRange(jiras)}</span>
        <button class="btn" onclick="reset()">↩ Upload new file</button>
      </div>
    </div>

    <!-- Metrics -->
    <div class="metrics-grid">
      <div class="metric">
        <div class="metric-label">Total capacity</div>
        <div class="metric-value">${totalAvail} <span>days</span></div>
        <div class="metric-sub">${members.length} members</div>
      </div>
      <div class="metric">
        <div class="metric-label">Total story points</div>
        <div class="metric-value" style="color:var(--blue)">${totalSP} <span>SP</span></div>
        <div class="metric-sub">${jiras.length} JIRAs</div>
      </div>
      <div class="metric">
        <div class="metric-label">Initiatives</div>
        <div class="metric-value" style="color:var(--green)">${initiatives.length}</div>
        <div class="metric-sub">active this month</div>
      </div>
      <div class="metric">
        <div class="metric-label">Members on leave</div>
        <div class="metric-value" style="color:var(--amber)">${leaveCount}</div>
        <div class="metric-sub">planned this month</div>
      </div>
    </div>

    <!-- Two-col: availability + donut -->
    <div class="two-col">
      <div class="card" style="margin-bottom:0">
        <div class="card-title">Member availability</div>
        ${members.map(m => {
          const pct = Math.min(100, Math.round((m.availableDays / 22) * 100));
          return `
          <div class="member-row">
            <div class="avatar" style="background:${m.bg};color:${m.color}">${initials(m.name)}</div>
            <div class="member-info">
              <div class="member-name">${m.name}</div>
              <div class="member-role">${m.leaveDates ? 'Leave: ' + m.leaveDates : 'No leave planned'}</div>
            </div>
            <div class="bar-wrap"><div class="bar-fill" style="width:${pct}%;background:${m.color}"></div></div>
            <div class="bar-days">${m.availableDays}d</div>
          </div>`;
        }).join('')}
      </div>
      <div class="card" style="margin-bottom:0">
        <div class="card-title">Initiative workload (story points)</div>
        <div class="chart-wrap"><canvas id="initChart"></canvas></div>
        <div style="display:flex;flex-wrap:wrap;gap:10px;margin-top:12px">
          ${initiatives.map(p => `
            <span style="display:flex;align-items:center;gap:5px;font-size:12px;color:var(--color-text-muted)">
              <span style="width:10px;height:10px;border-radius:2px;background:${projColorMap[p]};display:inline-block"></span>
              ${p} &nbsp;<strong style="color:var(--color-text)">${initTotalSP[p]} SP</strong>
            </span>`).join('')}
        </div>
      </div>
    </div>

    <!-- Workload by resource -->
    <div class="card">
      <div class="card-title">Project workload by resource — % of story points per initiative</div>
      <div class="tabs" id="workload-tabs">
        <button class="tab active" onclick="showWorkload('all', this)">All members</button>
        ${members.map(m => `<button class="tab" onclick="showWorkload('${m.name}', this)">${m.name}</button>`).join('')}
      </div>
      <div id="workload-content"></div>
    </div>

    <!-- JIRA Table -->
    <div class="card">
      <div class="card-title">JIRA list</div>
      <div class="table-scroll">
        <table>
          <thead>
            <tr>
              <th>JIRA ID</th><th>Initiative</th><th>Assignee</th>
              <th>Story Pts</th><th>Start</th><th>End</th>
            </tr>
          </thead>
          <tbody>
            ${jiras.map(j => `
              <tr>
                <td><span class="jira-id">${j.id}</span></td>
                <td>
                  <span class="badge" style="background:${projColorMap[j.initiative]}20;color:${projColorMap[j.initiative]}">
                    ${j.initiative}
                  </span>
                </td>
                <td>
                  <div style="display:flex;align-items:center;gap:7px">
                    ${(() => { const m = members.find(x => x.name === j.assignee); return m ? `<div class="avatar avatar-sm" style="background:${m.bg};color:${m.color}">${initials(m.name)}</div>` : ''; })()}
                    ${j.assignee}
                  </div>
                </td>
                <td><strong>${j.sp}</strong></td>
                <td style="color:var(--color-text-muted)">${fmtDate(j.startDate)}</td>
                <td style="color:var(--color-text-muted)">${fmtDate(j.endDate)}</td>
              </tr>`).join('')}
          </tbody>
        </table>
      </div>
    </div>
  `;

  // ── Initiative Donut Chart ────────────────────────────────
  const ic = new Chart(document.getElementById('initChart'), {
    type: 'doughnut',
    data: {
      labels: initiatives,
      datasets: [{
        data: initiatives.map(p => initTotalSP[p]),
        backgroundColor: initiatives.map(p => projColorMap[p]),
        borderWidth: 2,
        borderColor: 'transparent',
        hoverOffset: 4,
      }],
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      cutout: '62%',
      plugins: {
        legend: { display: false },
        tooltip: {
          callbacks: {
            label: ctx => ` ${ctx.label}: ${ctx.raw} SP (${Math.round(ctx.raw / totalSP * 100)}%)`,
          },
        },
      },
    },
  });
  charts.push(ic);

  // ── Store state for tab switching ────────────────────────
  window._dashState = { members, initiatives, projColorMap, memberInitSP, memberTotalSP, initTotalSP, totalSP };
  showWorkload('all', document.querySelector('.tab.active'));
}

// ── Workload Tab Renderer ─────────────────────────────────────
function showWorkload(filter, el) {
  document.querySelectorAll('#workload-tabs .tab').forEach(t => t.classList.remove('active'));
  el.classList.add('active');

  const { members, initiatives, projColorMap, memberInitSP, memberTotalSP, initTotalSP, totalSP } = window._dashState;
  const content = document.getElementById('workload-content');

  if (filter === 'all') {
    // Matrix table: rows = members, cols = initiatives
    let html = `
      <div class="table-scroll">
        <table>
          <thead>
            <tr>
              <th>Member</th>
              ${initiatives.map(p => `<th><span class="badge" style="background:${projColorMap[p]}20;color:${projColorMap[p]}">${p}</span></th>`).join('')}
              <th>Total SP</th>
            </tr>
          </thead>
          <tbody>
            ${members.map(m => {
              const tot = memberTotalSP[m.name];
              return `<tr>
                <td>
                  <div style="display:flex;align-items:center;gap:8px">
                    <div class="avatar avatar-sm" style="background:${m.bg};color:${m.color}">${initials(m.name)}</div>
                    <span style="font-weight:500">${m.name}</span>
                  </div>
                </td>
                ${initiatives.map(p => {
                  const sp  = memberInitSP[m.name][p] || 0;
                  const pct = tot > 0 ? Math.round(sp / tot * 100) : 0;
                  return `<td>${sp > 0
                    ? `<div class="mini-bar-wrap">
                         <div class="mini-bar" style="width:${Math.max(4, pct * 0.8)}px;background:${projColorMap[p]}"></div>
                         <span style="color:var(--color-text-muted)">${pct}%</span>
                         <span style="color:var(--color-text-hint);font-size:11px">(${sp} SP)</span>
                       </div>`
                    : '<span style="color:var(--color-border-strong)">—</span>'
                  }</td>`;
                }).join('')}
                <td><strong>${tot}</strong> <span style="color:var(--color-text-muted);font-size:11px">SP</span></td>
              </tr>`;
            }).join('')}
          </tbody>
          <tfoot>
            <tr>
              <td style="font-size:11px;color:var(--color-text-muted)">Initiative total</td>
              ${initiatives.map(p => `<td><strong>${initTotalSP[p]}</strong> <span style="color:var(--color-text-muted);font-size:11px">SP</span></td>`).join('')}
              <td><strong>${totalSP}</strong> <span style="color:var(--color-text-muted);font-size:11px">SP</span></td>
            </tr>
          </tfoot>
        </table>
      </div>`;
    content.innerHTML = html;

  } else {
    // Single member — tile per initiative
    const m   = members.find(x => x.name === filter);
    const tot = memberTotalSP[m.name];
    let html  = `<div class="wl-grid">`;
    initiatives.forEach(p => {
      const sp      = memberInitSP[m.name][p] || 0;
      const pct     = tot > 0 ? Math.round(sp / tot * 100) : 0;
      const ofInit  = initTotalSP[p] > 0 ? Math.round(sp / initTotalSP[p] * 100) : 0;
      html += `
        <div class="wl-tile" style="border-left-color:${projColorMap[p]}">
          <div class="wl-tile-project" style="color:${projColorMap[p]}">${p}</div>
          <div class="wl-tile-pct">${pct}%</div>
          <div class="wl-tile-sub">${sp} SP &nbsp;·&nbsp; ${ofInit}% of initiative</div>
        </div>`;
    });
    html += `</div>`;
    content.innerHTML = html;
  }
}

// ── Helpers ──────────────────────────────────────────────────
function getMonthRange(jiras) {
  const dates = jiras.flatMap(j => [j.startDate, j.endDate]).filter(Boolean);
  if (!dates.length) return 'This month';
  const min = new Date(Math.min(...dates));
  const max = new Date(Math.max(...dates));
  return `${fmtDate(min)} – ${fmtDate(max)}`;
}

// ── Reset ────────────────────────────────────────────────────
function reset() {
  destroyCharts();
  document.getElementById('upload-screen').style.display = 'block';
  document.getElementById('dashboard').style.display = 'none';
  document.getElementById('file-input').value = '';
  document.getElementById('error-box').style.display = 'none';
  window._dashState = null;
}
