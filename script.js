const revealTargets = document.querySelectorAll('.reveal, .reveal-stagger');
const revealObserver = new IntersectionObserver((entries) => {
  for (const entry of entries) {
    if (entry.isIntersecting) {
      entry.target.classList.add('is-visible');
      revealObserver.unobserve(entry.target);
    }
  }
}, { threshold: 0.12, rootMargin: '0px 0px -8% 0px' });
revealTargets.forEach(el => revealObserver.observe(el));

const progress = document.getElementById('scrollProgress');
const updateProgress = () => {
  const max = document.documentElement.scrollHeight - window.innerHeight;
  const pct = max > 0 ? (window.scrollY / max) * 100 : 0;
  progress.style.width = `${pct}%`;
};
window.addEventListener('scroll', updateProgress, { passive: true });
updateProgress();

// Generic PDF dialog.
const pdfDialog = document.getElementById('pdfDialog');
const pdfFrame = document.getElementById('pdfFrame');
const pdfTitle = document.getElementById('pdfTitle');
document.querySelectorAll('.preview-pdf').forEach(btn => {
  btn.addEventListener('click', () => {
    pdfTitle.textContent = btn.dataset.title || 'Source preview';
    pdfFrame.src = `${btn.dataset.pdf}#view=FitH`;
    pdfDialog.showModal();
  });
});
document.getElementById('closePdf').addEventListener('click', () => {
  pdfDialog.close();
  pdfFrame.src = '';
});
pdfDialog.addEventListener('click', (e) => {
  if (e.target === pdfDialog) {
    pdfDialog.close();
    pdfFrame.src = '';
  }
});

// Lease-set modal viewer.
const leaseDialog = document.getElementById('leaseDialog');
const leaseFrame = document.getElementById('leaseFrame');
document.getElementById('openLeaseViewer').addEventListener('click', () => {
  if (!leaseFrame.src) leaseFrame.src = 'assets/Foundation_Medicine_Original_Lease.pdf#view=FitH';
  leaseDialog.showModal();
});
document.getElementById('closeLease').addEventListener('click', () => leaseDialog.close());
leaseDialog.addEventListener('click', (e) => {
  if (e.target === leaseDialog) leaseDialog.close();
});
document.querySelectorAll('.lease-tab').forEach(tab => {
  tab.addEventListener('click', () => {
    document.querySelectorAll('.lease-tab').forEach(t => t.classList.remove('active'));
    tab.classList.add('active');
    leaseFrame.src = `${tab.dataset.src}#view=FitH`;
  });
});

// Read-only Excel modal viewer. SheetJS exposes the actual formulas through cell.f.
const excelDialog = document.getElementById('excelDialog');
const excelTable = document.getElementById('excelTable');
const excelStatus = document.getElementById('excelStatus');
let excelWorkbook = null;
let excelMode = 'values';

async function loadExcel() {
  if (excelWorkbook) return excelWorkbook;
  if (typeof XLSX === 'undefined') throw new Error('Spreadsheet viewer library did not load.');
  const response = await fetch('assets/Meridian_Point_Rent_Roll.xlsx');
  if (!response.ok) throw new Error('Could not load workbook.');
  const arrayBuffer = await response.arrayBuffer();
  excelWorkbook = XLSX.read(arrayBuffer, { type: 'array', cellFormula: true, cellDates: true });
  return excelWorkbook;
}

function colName(n) {
  let s = '';
  while (n >= 0) { s = String.fromCharCode((n % 26) + 65) + s; n = Math.floor(n / 26) - 1; }
  return s;
}

function renderExcel() {
  if (!excelWorkbook) return;
  const sheetName = excelWorkbook.SheetNames[0];
  const ws = excelWorkbook.Sheets[sheetName];
  const range = XLSX.utils.decode_range(ws['!ref']);
  const table = document.createElement('table');
  const thead = document.createElement('thead');
  const hr = document.createElement('tr');
  const corner = document.createElement('th');
  corner.textContent = '';
  hr.appendChild(corner);
  for (let c = range.s.c; c <= range.e.c; c++) {
    const th = document.createElement('th');
    th.textContent = colName(c);
    hr.appendChild(th);
  }
  thead.appendChild(hr);
  table.appendChild(thead);
  const tbody = document.createElement('tbody');
  for (let r = range.s.r; r <= range.e.r; r++) {
    const tr = document.createElement('tr');
    const rowHead = document.createElement('th');
    rowHead.textContent = r + 1;
    tr.appendChild(rowHead);
    for (let c = range.s.c; c <= range.e.c; c++) {
      const td = document.createElement('td');
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr];
      if (cell) {
        if (excelMode === 'formulas' && cell.f) {
          td.textContent = `=${cell.f}`;
          td.classList.add('formula');
          td.title = `Calculated value: ${cell.w ?? cell.v ?? ''}`;
        } else {
          td.textContent = cell.w ?? (cell.v ?? '');
          if (cell.f) td.title = `Formula: =${cell.f}`;
        }
      }
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  }
  table.appendChild(tbody);
  excelTable.replaceChildren(table);
  excelStatus.textContent = `${sheetName} · ${range.e.r - range.s.r + 1} rows · formulas ${excelMode === 'formulas' ? 'shown' : 'available on hover'}`;
}

document.getElementById('openExcel').addEventListener('click', async () => {
  excelDialog.showModal();
  try {
    await loadExcel();
    renderExcel();
  } catch (err) {
    excelStatus.textContent = 'Preview unavailable in this browser. The original XLSX can be downloaded from Source files below.';
    console.error(err);
  }
});
document.getElementById('closeExcel').addEventListener('click', () => excelDialog.close());
excelDialog.addEventListener('click', (e) => {
  if (e.target === excelDialog) excelDialog.close();
});

document.querySelectorAll('.toggle-btn').forEach(btn => {
  btn.addEventListener('click', () => {
    excelMode = btn.dataset.mode;
    document.querySelectorAll('.toggle-btn').forEach(b => b.classList.toggle('active', b === btn));
    renderExcel();
  });
});

// Load and switch the verbatim appendix transcripts inside one readable pane per case.
const transcriptCache = new Map();
async function getTranscript(src) {
  if (transcriptCache.has(src)) return transcriptCache.get(src);
  const res = await fetch(src);
  if (!res.ok) throw new Error(`Could not load transcript: ${src}`);
  const text = await res.text();
  transcriptCache.set(src, text);
  return text;
}

async function activateModel(comparison, tab) {
  const allTabs = comparison.querySelectorAll('.model-tab');
  allTabs.forEach(t => {
    const active = t === tab;
    t.classList.toggle('active', active);
    t.setAttribute('aria-selected', active ? 'true' : 'false');
  });

  const display = comparison.querySelector('.model-display');
  const pane = comparison.querySelector('.single-response-pane');
  const label = comparison.querySelector('.active-model-label');
  const title = comparison.querySelector('.active-model-title');
  const verdict = comparison.querySelector('.active-model-verdict');
  const tag = display.querySelector('.tag');
  const followup = comparison.querySelector('.followup-inline');

  comparison.classList.add('switching');
  label.textContent = tab.dataset.model;
  title.textContent = tab.dataset.title || '';
  verdict.textContent = tab.dataset.verdict || '';
  tag.textContent = tab.dataset.tag || '';
  tag.className = tab.dataset.tagClass || 'tag';
  display.classList.toggle('is-fifth', tab.dataset.model === 'FIFTH DIMENSION');

  if (tab.dataset.followupSrc) {
    followup.hidden = false;
    followup.dataset.src = tab.dataset.followupSrc;
    followup.dataset.title = tab.dataset.followupTitle || 'Follow-up';
  } else {
    followup.hidden = true;
    followup.removeAttribute('data-src');
  }

  pane.textContent = 'Loading exact response…';
  pane.scrollTop = 0;
  try {
    pane.textContent = await getTranscript(tab.dataset.src);
  } catch (err) {
    pane.textContent = 'Transcript unavailable. Open the full report appendix instead.';
    console.error(err);
  }
  requestAnimationFrame(() => comparison.classList.remove('switching'));
}

document.querySelectorAll('[data-comparison]').forEach(comparison => {
  const tabs = comparison.querySelectorAll('.model-tab');
  tabs.forEach(tab => tab.addEventListener('click', () => activateModel(comparison, tab)));
  const initial = comparison.querySelector('.model-tab.active') || tabs[0];
  if (initial) activateModel(comparison, initial);

  const followup = comparison.querySelector('.followup-inline');
  if (followup) {
    followup.addEventListener('click', async () => {
      const pane = comparison.querySelector('.single-response-pane');
      if (!followup.dataset.src) return;
      pane.textContent = 'Loading follow-up…';
      pane.scrollTop = 0;
      try {
        pane.textContent = await getTranscript(followup.dataset.src);
        comparison.querySelector('.active-model-title').textContent = followup.dataset.title || 'Follow-up';
        comparison.querySelector('.active-model-verdict').textContent = 'Follow-up prompt shown separately because it was not the identical first-pass instruction.';
        followup.hidden = true;
      } catch (err) {
        pane.textContent = 'Follow-up transcript unavailable.';
        console.error(err);
      }
    });
  }
});

// Floating full-report CTA. A click starts the download and permanently retires the reminder.
const reportCta = document.getElementById('reportCta');
const dismissReportCta = document.getElementById('dismissReportCta');
const heroReportDownload = document.querySelector('.hero-report-download');
const downloadedKey = 'fdTestedReportDownloaded_v9';
const dismissedKey = 'fdTestedReportCtaDismissed_v9';
let heroDownloadVisible = true;

function storageGet(key) {
  try { return localStorage.getItem(key); } catch (_) { return null; }
}
function storageSet(key, value='1') {
  try { localStorage.setItem(key, value); } catch (_) {}
}
function reportReminderRetired() {
  return storageGet(downloadedKey) === '1' || storageGet(dismissedKey) === '1';
}
function syncReportCta() {
  if (!reportCta) return;
  reportCta.hidden = reportReminderRetired() || heroDownloadVisible;
}

document.querySelectorAll('.report-download').forEach(link => {
  link.addEventListener('click', () => {
    storageSet(downloadedKey);
    if (reportCta) reportCta.hidden = true;
  });
});

if (dismissReportCta) {
  dismissReportCta.addEventListener('click', () => {
    storageSet(dismissedKey);
    reportCta.hidden = true;
  });
}

if (heroReportDownload && 'IntersectionObserver' in window) {
  const heroDownloadObserver = new IntersectionObserver(entries => {
    heroDownloadVisible = entries[0]?.isIntersecting ?? false;
    syncReportCta();
  }, { threshold: 0.15 });
  heroDownloadObserver.observe(heroReportDownload);
} else {
  heroDownloadVisible = false;
  syncReportCta();
}
