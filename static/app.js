// ===== DOM Elements =====
const dropZone = document.getElementById('drop-zone');
const fileInput = document.getElementById('file-input');
const browseBtn = document.getElementById('browse-btn');
const fileInfo = document.getElementById('file-info');
const fileName = document.getElementById('file-name');
const removeFile = document.getElementById('remove-file');
const processBtn = document.getElementById('process-btn');
const loadingSection = document.getElementById('loading-section');
const uploadSection = document.getElementById('upload-section');
const resultsSection = document.getElementById('results-section');
const errorToast = document.getElementById('error-toast');
const statsGrid = document.getElementById('stats-grid');
const subjectsGrid = document.getElementById('subjects-grid');
const toppersGrid = document.getElementById('toppers-grid');
const totalStudentsLabel = document.getElementById('total-students-label');

let selectedFile = null;
let resultData = null;

// ===== Grade Colors =====
const GRADE_COLORS = {
    'O':   '#10b981',
    'A++': '#34d399',
    'A+':  '#06b6d4',
    'A':   '#22d3ee',
    'B+':  '#8b5cf6',
    'B':   '#a78bfa',
    'C+':  '#f59e0b',
    'C':   '#fbbf24',
    'D':   '#ef4444',
};

const SUBJECT_FULL_NAMES = {
    'COI':  'Constitution of India',
    'DS':   'Data Structures',
    'DEMP': 'Digital Electronics & Microprocessor',
    'DMS':  'Discrete Mathematics',
    'BMFA': 'Business Mgmt & Financial Accounting',
};

// ===== Upload Logic =====
browseBtn.addEventListener('click', () => fileInput.click());
dropZone.addEventListener('click', (e) => {
    if (e.target === dropZone || e.target.closest('.drop-zone-icon') || e.target.tagName === 'H2' || e.target.tagName === 'P')
        fileInput.click();
});

fileInput.addEventListener('change', (e) => {
    if (e.target.files.length) handleFile(e.target.files[0]);
});

// Drag & drop
dropZone.addEventListener('dragover', (e) => { e.preventDefault(); dropZone.classList.add('drag-over'); });
dropZone.addEventListener('dragleave', () => dropZone.classList.remove('drag-over'));
dropZone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropZone.classList.remove('drag-over');
    if (e.dataTransfer.files.length) handleFile(e.dataTransfer.files[0]);
});

function handleFile(file) {
    if (!file.name.toLowerCase().endsWith('.csv')) {
        showError('Please upload a .csv file');
        return;
    }
    selectedFile = file;
    fileName.textContent = file.name;
    dropZone.classList.add('hidden');
    fileInfo.classList.remove('hidden');
}

removeFile.addEventListener('click', () => {
    selectedFile = null;
    fileInput.value = '';
    dropZone.classList.remove('hidden');
    fileInfo.classList.add('hidden');
});

// ===== Process =====
processBtn.addEventListener('click', async () => {
    if (!selectedFile) return;

    const btnText = processBtn.querySelector('.btn-text');
    const btnSpinner = processBtn.querySelector('.btn-spinner');
    btnText.textContent = 'Processing...';
    btnSpinner.classList.remove('hidden');
    processBtn.disabled = true;

    uploadSection.classList.add('hidden');
    loadingSection.classList.remove('hidden');
    resultsSection.classList.add('hidden');

    const formData = new FormData();
    formData.append('file', selectedFile);

    try {
        const res = await fetch('/upload', { method: 'POST', body: formData });
        const data = await res.json();

        if (!res.ok) throw new Error(data.error || 'Processing failed');

        resultData = data;
        loadingSection.classList.add('hidden');
        resultsSection.classList.remove('hidden');
        totalStudentsLabel.textContent = `${data.total_students} students processed`;
        renderSection('Combined');
    } catch (err) {
        loadingSection.classList.add('hidden');
        uploadSection.classList.remove('hidden');
        dropZone.classList.remove('hidden');
        fileInfo.classList.add('hidden');
        showError(err.message);
    } finally {
        btnText.textContent = 'Process & Analyze';
        btnSpinner.classList.add('hidden');
        processBtn.disabled = false;
    }
});

// ===== Error Toast =====
function showError(msg) {
    errorToast.textContent = msg;
    errorToast.classList.remove('hidden');
    errorToast.classList.add('visible');
    setTimeout(() => {
        errorToast.classList.remove('visible');
        setTimeout(() => errorToast.classList.add('hidden'), 300);
    }, 4000);
}

// ===== Tabs =====
document.querySelectorAll('.tab').forEach(tab => {
    tab.addEventListener('click', () => {
        document.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
        tab.classList.add('active');
        renderSection(tab.dataset.section);
    });
});

// ===== Render Dashboard =====
function renderSection(key) {
    if (!resultData) return;
    const sec = resultData.sections[key];

    // Stats cards
    statsGrid.innerHTML = '';
    const stats = [
        { label: 'Total Students', value: sec.total, cls: 'accent' },
        { label: 'Passed', value: sec.passed, cls: 'success', sub: `${sec.pass_pct}%` },
        { label: 'Failed', value: sec.failed, cls: 'danger' },
        { label: 'ATKT', value: sec.atkt, cls: 'warning' },
        { label: 'Distinction', value: sec.distinction, cls: 'purple' },
        { label: 'First Class', value: sec.first_class, cls: 'accent', sub: '' },
        { label: 'Second Class', value: sec.second_class, cls: '', sub: '' },
        { label: 'Pass % with ATKT', value: `${sec.pass_with_atkt_pct}%`, cls: 'success' },
    ];

    stats.forEach((s, i) => {
        const card = document.createElement('div');
        card.className = 'stat-card';
        card.style.animationDelay = `${i * 0.05}s`;
        card.innerHTML = `
            <div class="stat-label">${s.label}</div>
            <div class="stat-value ${s.cls}">${s.value}</div>
            ${s.sub ? `<div class="stat-sub">${s.sub}</div>` : ''}
        `;
        statsGrid.appendChild(card);
    });

    // Subject cards
    subjectsGrid.innerHTML = '';
    const subjects = sec.subjects;
    const subjectKeys = Object.keys(subjects);
    subjectKeys.forEach((subj, idx) => {
        const d = subjects[subj];
        const total = d.passed + d.failed;
        const maxCount = Math.max(...Object.values(d.grades), 1);

        const card = document.createElement('div');
        card.className = 'subject-card';
        card.style.animationDelay = `${idx * 0.08}s`;

        let gradeBars = '';
        for (const [g, count] of Object.entries(d.grades)) {
            const pct = (count / maxCount) * 100;
            const color = GRADE_COLORS[g] || '#64748b';
            gradeBars += `
                <div class="grade-row">
                    <span class="grade-label">${g}</span>
                    <div class="grade-bar-bg">
                        <div class="grade-bar" style="width:${pct}%;background:${color}"></div>
                    </div>
                    <span class="grade-count">${count}</span>
                </div>`;
        }

        let toppersMini = '';
        if (d.toppers && d.toppers.length) {
            toppersMini = `<div class="subject-toppers">
                <div class="subject-toppers-title">Top Scorers</div>
                ${d.toppers.slice(0, 3).map(t =>
                    `<div class="mini-topper">
                        <span class="mini-topper-name">${t.name}</span>
                        <span class="mini-topper-marks">${t.marks} (${t.grade})</span>
                    </div>`
                ).join('')}
            </div>`;
        }

        card.innerHTML = `
            <div class="subject-header">
                <span class="subject-name">${subj} — ${SUBJECT_FULL_NAMES[subj] || subj}</span>
                <span class="subject-badge pass">Pass: ${d.passed}</span>
            </div>
            <div class="grade-bars">${gradeBars}</div>
            ${toppersMini}
        `;
        subjectsGrid.appendChild(card);
    });

    // Class toppers
    toppersGrid.innerHTML = '';
    if (sec.class_toppers && sec.class_toppers.length) {
        sec.class_toppers.forEach((t, i) => {
            const rankClass = t.rank <= 3 ? `rank-${t.rank}` : '';
            const card = document.createElement('div');
            card.className = 'topper-card';
            card.style.animationDelay = `${i * 0.1}s`;
            card.innerHTML = `
                <div class="topper-rank ${rankClass}">#${t.rank}</div>
                <div class="topper-info">
                    <div class="topper-name">${t.name}</div>
                    <div class="topper-roll">${t.roll}</div>
                </div>
                <div class="topper-cgpa">
                    <div class="topper-cgpa-value">${t.cgpa}</div>
                    <div class="topper-cgpa-label">CGPA · ${t.grade}</div>
                </div>
            `;
            toppersGrid.appendChild(card);
        });
    }
}
