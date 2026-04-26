/* ═══════════════════════════════════════════════════════════════
   STATE
═══════════════════════════════════════════════════════════════ */
let allExams = [];          // Parsed exam records
let allProgrammes = [];     // Unique programme names
let currentSchedule = [];   // Filtered results for display/export

/* ═══════════════════════════════════════════════════════════════
   FILE UPLOAD
═══════════════════════════════════════════════════════════════ */
const dropZone = document.getElementById('dropZone');
const fileInput = document.getElementById('fileInput');

dropZone.addEventListener('dragover', e => { e.preventDefault(); dropZone.classList.add('drag-over'); });
dropZone.addEventListener('dragleave', () => dropZone.classList.remove('drag-over'));
dropZone.addEventListener('drop', e => {
    e.preventDefault();
    dropZone.classList.remove('drag-over');
    const file = e.dataTransfer.files[0];
    if (file) handleFile(file);
});
fileInput.addEventListener('change', e => {
    const file = e.target.files[0];
    if (file) handleFile(file);
});

function handleFile(file) {
    hideError();

    // Validate extension
    const ext = file.name.split('.').pop().toLowerCase();
    if (!['xlsx', 'xls'].includes(ext)) {
        showError('Unsupported file format. Please upload an .xlsx or .xls file.');
        return;
    }

    // Validate size (max 20MB)
    if (file.size > 20 * 1024 * 1024) {
        showError('File is too large (max 20 MB).');
        return;
    }

    document.getElementById('fileNameText').textContent = file.name;
    document.getElementById('fileNameDisplay').classList.add('show');
    document.getElementById('progressWrap').classList.add('show');
    document.getElementById('progressBar').style.width = '0%';

    setTimeout(() => setProgress(35), 80);

    const reader = new FileReader();
    reader.onload = e => {
        setProgress(60);
        try {
            const wb = XLSX.read(e.target.result, { type: 'binary', cellDates: true });
            setProgress(75);
            const { exams, programmes, log } = parseWorkbook(wb);
            setProgress(100);

            allExams = exams;
            allProgrammes = programmes;
            // Use extractProgrammes to rebuild with frequency cache
            const cleanProgrammes = extractProgrammes(exams);
            allProgrammes = cleanProgrammes;
            populateProgrammes(cleanProgrammes);
            showParseLog(log);

            document.getElementById('fileStats').textContent = `${exams.length} exams`;

            setTimeout(() => {
                document.getElementById('progressWrap').classList.remove('show');
            }, 500);

            showToast(`✓ Loaded ${exams.length} exams from ${wb.SheetNames.length} sheet(s)`);
        } catch (err) {
            document.getElementById('progressWrap').classList.remove('show');
            showError('Could not parse the file. Make sure it is a valid Excel timetable. (' + err.message + ')');
            console.error(err);
        }
    };
    reader.onerror = () => showError('Could not read the file. It may be corrupted.');
    reader.readAsBinaryString(file);
}

function setProgress(pct) {
    document.getElementById('progressBar').style.width = pct + '%';
}

/* ═══════════════════════════════════════════════════════════════
   CORE PARSER — ground-truth implementation for Kirinyaga University timetable
   ──────────────────────────────────────────────────────────────────────────────
   REAL LAYOUT (verified against actual Excel file):
     Row 1 : "KIRINYAGA UNIVERSITY"
     Row 2 : "UNDERGRADUATE/POSTGRADUATE - FINAL EXAMINATION TIMETABLE…"
     Row 3 : "DAY & DATE" | "7:30 A.M. - 9:30 A.M." | … (time slot headers, col A + cols 1,7,13,19)
     Row 4 : date label in col A (e.g. "MONDAY 13TH APRIL 2026")
             + column sub-headers: PROGRAMME | YEAR/SEM | UNIT CODE | UNIT NAME | VENUE | No. of Students
             repeated for each time-slot group
     Row 5+: data rows — col A is blank; each time-slot group is SELF-CONTAINED:
               col[base+0] = programme
               col[base+1] = year/sem  (e.g. "Y3S2")
               col[base+2] = unit code (e.g. "SSE 2209")
               col[base+3] = unit name
               col[base+4] = venue
               col[base+5] = student count (ignored)
             (base = 1, 7, 13, 19 for UG;  base = 1, 7 for PG)
   KEY INSIGHT: Every row is fully self-contained — NO context propagation needed.
                Each cell in the row has its own programme + year/sem.
═══════════════════════════════════════════════════════════════ */

// Words that identify a column-header or metadata row — never valid programme/code values
const INVALID_CELL_VALUES = new Set([
    'PROGRAMME', 'UNIT CODE', 'UNIT NAME', 'VENUE', 'YEAR/ SEM', 'YEAR/SEM',
    'NO. OF STUDENTS', 'NO. OF', 'DAY & DATE', '',
]);

const WEEKDAYS = ['MONDAY', 'TUESDAY', 'WEDNESDAY', 'THURSDAY', 'FRIDAY', 'SATURDAY', 'SUNDAY'];

/* ── str / clean helpers ─────────────────────────────────────── */
function str(v) {
    if (v === null || v === undefined) return '';
    return String(v).replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();
}
const clean = str; // alias

/* ── normalizeTime ───────────────────────────────────────────── */
function normalizeTime(raw) {
    return raw
        .replace(/A\.M\./gi, 'AM').replace(/P\.M\./gi, 'PM')
        .replace(/\s+/g, ' ')
        .replace(/(\d{1,2}:\d{2}\s*[AP]M)\s*[-–—.]+\s*(\d{1,2}:\d{2}\s*[AP]M)/i, '$1 – $2')
        .trim();
}

/* ── parseDate ───────────────────────────────────────────────── */
function parseDate(raw) {
    const s = raw.replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();
    const MONTHS = {
        JANUARY: 0, FEBRUARY: 1, MARCH: 2, APRIL: 3, MAY: 4, JUNE: 5,
        JULY: 6, AUGUST: 7, SEPTEMBER: 8, OCTOBER: 9, NOVEMBER: 10, DECEMBER: 11
    };
    const m = s.match(/(\d{1,2})(?:ST|ND|RD|TH)?\s+([A-Z]+)\s+(\d{4})/i);
    if (m) {
        const mon = MONTHS[m[2].toUpperCase()];
        if (mon !== undefined) return new Date(parseInt(m[3]), mon, parseInt(m[1]));
    }
    return new Date(s);
}

/* ── parseYearSem ────────────────────────────────────────────── */
// Input: "Y3S2" | "Y1T2" | "Y2S1" etc.
// Output: { year: "Y3", semester: "S2" }  (year = "Y"+digit, semester = ("S"|"T")+digit)
function parseYearSem(raw) {
    const s = str(raw).toUpperCase().replace(/\s+/g, '');
    const m = s.match(/^(Y\d)([ST]\d)$/);
    if (m) return { year: m[1], semester: m[2] };
    // Loose match for minor variants like "Y3 S2"
    const m2 = s.match(/(Y\d)[^A-Z0-9]*([ST]\d)/);
    if (m2) return { year: m2[1], semester: m2[2] };
    return { year: '', semester: '' };
}

/* ── isValidProgramme ────────────────────────────────────────── */
function isValidProgramme(v) {
    if (!v || v.length < 2) return false;
    const up = v.toUpperCase();
    if (INVALID_CELL_VALUES.has(up)) return false;
    if (!/[A-Za-z]{2}/.test(v)) return false;          // must have ≥2 letters
    if (/^\(For\)/i.test(v)) return false;             // approval footnote
    if (/^Approved/i.test(v)) return false;
    if (/^Dr\.?\s/i.test(v)) return false;             // person's name
    if (/^\d+$/.test(v.replace(/\s/g, ''))) return false;
    return true;
}

/* ── isValidUnitCode ─────────────────────────────────────────── */
// Must contain letters AND at least 3 digits  e.g. "SSE 2209", "BHSC 2121"
function isValidUnitCode(v) {
    if (!v || v.length < 4) return false;
    const s = v.replace(/\s+/g, '');
    return /[A-Za-z]{2,}/.test(s) && /\d{3,}/.test(s);
}

/* ── normalizeProgramme ──────────────────────────────────────── */
function normalizeProgramme(v) {
    return v.replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').replace(/[.,;]+$/, '').trim();
}

/* ── normalizeUnitCode ───────────────────────────────────────── */
function normalizeUnitCode(v) {
    // Collapse multiple spaces inside the code, uppercase, trim
    return v.replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim().toUpperCase();
}

/* ══════════════════════════════════════════════════════════════
   parseWorkbook — parses ALL sheets, deduplicates, returns clean data
══════════════════════════════════════════════════════════════ */
function parseWorkbook(wb) {
    const rawRecords = [];
    const log = [];

    wb.SheetNames.forEach(sheetName => {
        const ws = wb.Sheets[sheetName];
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, blankrows: true });
        const isPG = sheetName.toUpperCase().includes('POST') || sheetName.toUpperCase().includes('GRAD');

        log.push(`Sheet: "${sheetName}" (${rows.length} rows)`);

        // ── Pass 1: discover time-slot column bases by scanning for AM/PM header cells ──
        // Keep updating so repeated header blocks (PG sheet) always use the latest.
        let slotBases = [];   // [{ col, time }]

        rows.forEach(row => {
            if (!row) return;
            const found = [];
            row.forEach((cell, ci) => {
                if (cell && typeof cell === 'string' &&
                    /\d{1,2}:\d{2}\s*(A\.M\.|P\.M\.|AM|PM)/i.test(cell)) {
                    found.push({ col: ci, time: normalizeTime(cell) });
                }
            });
            if (found.length >= 2) slotBases = found;
        });

        // Fallback if detection failed (should not happen with this file)
        if (slotBases.length === 0) {
            slotBases = isPG
                ? [{ col: 1, time: '8:30 AM – 11:30 AM' }, { col: 7, time: '1:30 PM – 4:30 PM' }]
                : [
                    { col: 1, time: '7:30 AM – 9:30 AM' },
                    { col: 7, time: '10:30 AM – 12:30 PM' },
                    { col: 13, time: '1:30 PM – 3:30 PM' },
                    { col: 19, time: '4:30 PM – 6:30 PM' },
                ];
        }
        log.push(`  Time slots: ${slotBases.map(s => s.time).join(' | ')}`);

        // ── Pass 2: walk rows, track current date, extract records ──────────────────
        let currentDate = null;

        rows.forEach(row => {
            if (!row) return;
            const c0 = str(row[0]);

            // ── Date row: col A contains a weekday name ──────────────────
            if (c0 && WEEKDAYS.some(d => c0.toUpperCase().startsWith(d))) {
                currentDate = parseDate(c0);
                return; // the col-header sub-row that follows will be skipped by isValidProgramme
            }

            if (!currentDate) return;

            // ── Data row: extract one record per time-slot base ──────────
            slotBases.forEach(slot => {
                const b = slot.col;
                if (!row[b]) return;                          // blank slot

                const rawProg = str(row[b]);
                const rawYS = str(row[b + 1]);
                const rawCode = str(row[b + 2]);
                const rawName = str(row[b + 3]);
                const rawVenue = str(row[b + 4]);

                // ── Validation ────────────────────────────────────────────
                if (!isValidProgramme(rawProg)) return;
                if (!isValidUnitCode(rawCode)) return;

                // ── Parse year/semester ───────────────────────────────────
                const { year, semester } = parseYearSem(rawYS);

                rawRecords.push({
                    programme: normalizeProgramme(rawProg),
                    year,
                    semester,
                    unit_code: normalizeUnitCode(rawCode),
                    unit_name: rawName || '—',
                    date: currentDate,
                    time: slot.time,
                    venue: rawVenue || '—',
                    // internal key fields (not exposed to UI)
                    _dateLabel: c0,   // stable date string for dedup key
                });
            });
        });

        const fromSheet = rawRecords.filter(r => !r._counted).length;
        log.push(`  Raw records from sheet: ${rawRecords.length}`);
    });

    // ── Deduplication ────────────────────────────────────────────────────────────
    // True duplicate = identical programme (case-insensitive) + unit code + date + time.
    // NOTE: same unit code on the same day/time for DIFFERENT programmes is NOT a duplicate
    //       — those students sit the same paper but come from different programmes.
    const seen = new Set();
    const exams = [];
    let dupsRemoved = 0;

    rawRecords.forEach(r => {
        const key = [
            r.programme.toLowerCase().replace(/\s+/g, ''),
            r.unit_code.replace(/\s+/g, ''),
            r._dateLabel.toUpperCase().replace(/\s+/g, ''),
            r.time,
        ].join('|');

        if (seen.has(key)) { dupsRemoved++; return; }
        seen.add(key);

        // Clean up internal fields before storing
        const { _dateLabel, ...exam } = r;
        exams.push(exam);
    });

    // ── Programme list ───────────────────────────────────────────────────────────
    const progSet = new Set(exams.map(e => e.programme));
    const programmes = [...progSet].sort((a, b) => a.localeCompare(b));

    log.push(`Duplicates removed : ${dupsRemoved}`);
    log.push(`Clean exam records : ${exams.length}`);
    log.push(`Unique programmes  : ${programmes.length}`);

    return { exams, programmes, log };
}

function showParseLog(log) {
    const el = document.getElementById('parseLog');
    el.innerHTML = log.map(l =>
        `<div class="log-row"><div class="log-dot"></div><span>${escHtml(l)}</span></div>`
    ).join('');
    el.classList.add('show');
}

/* ═══════════════════════════════════════════════════════════════
   HYBRID PROGRAMME SELECTOR
   ─ extractProgrammes()   builds programme list from parsed exams
   ─ renderDropdown()      populates the list DOM
   ─ filterProgrammes()    narrows list by search query
   ─ handleSelection()     commits a choice
═══════════════════════════════════════════════════════════════ */

// ── DOM refs ──────────────────────────────────────────────────
const progSelector = document.getElementById('progSelector');
const progTrigger = document.getElementById('progTrigger');
const progInput = document.getElementById('progInput');
const progClearBtn = document.getElementById('progClearBtn');
const progChevron = document.getElementById('progChevron');
const progHint = document.getElementById('progHint');
const progSelectedPill = document.getElementById('progSelectedPill');
const progSelectedText = document.getElementById('progSelectedText');
const progDropdown = document.getElementById('progDropdown');
const progSearchInput = document.getElementById('progSearchInput');
const progCountBadge = document.getElementById('progCountBadge');
const progList = document.getElementById('progList');
const progEmpty = document.getElementById('progEmpty');

// ── Component state ───────────────────────────────────────────
let _selectedProg = '';   // currently committed value
let _focusedIndex = -1;   // keyboard-nav index inside prog-list
let _isOpen = false;
let _examCountCache = {};   // programme → number of exams

// ── 1. extractProgrammes ─────────────────────────────────────
function extractProgrammes(exams) {
    // Build a frequency map for badge display
    _examCountCache = {};
    exams.forEach(e => {
        const p = e.programme;
        _examCountCache[p] = (_examCountCache[p] || 0) + 1;
    });

    // Deduplicate, trim, preserve original casing
    const seen = new Set();
    const list = [];
    exams.forEach(e => {
        const p = e.programme.trim();
        if (p && !seen.has(p.toLowerCase())) {
            seen.add(p.toLowerCase());
            list.push(p);
        }
    });

    // Sort alphabetically
    list.sort((a, b) => a.localeCompare(b));
    return list;
}

// ── 2. populateProgrammes (called after file load) ────────────
function populateProgrammes(programmes) {
    if (!programmes || programmes.length === 0) return;

    // Enable the component
    progInput.disabled = false;
    progInput.placeholder = `Search from ${programmes.length} programme${programmes.length > 1 ? 's' : ''}…`;
    progChevron.disabled = false;
    progTrigger.classList.remove('disabled');
    progHint.classList.remove('visible');

    // Render full list
    renderDropdown(programmes, '');
    progCountBadge.textContent = programmes.length;
}

// ── 3. renderDropdown ─────────────────────────────────────────
function renderDropdown(programmes, query) {
    progList.innerHTML = '';
    progEmpty.classList.remove('visible');

    if (programmes.length === 0) {
        progEmpty.classList.add('visible');
        progCountBadge.textContent = '0';
        return;
    }

    progCountBadge.textContent = programmes.length;

    // Build virtual fragment for performance
    const frag = document.createDocumentFragment();

    programmes.forEach((prog, idx) => {
        const item = document.createElement('div');
        item.className = 'prog-option' +
            (prog === _selectedProg ? ' selected' : '') +
            (idx === _focusedIndex ? ' focused' : '');
        item.setAttribute('role', 'option');
        item.setAttribute('aria-selected', prog === _selectedProg ? 'true' : 'false');
        item.dataset.value = prog;
        item.dataset.idx = idx;

        // Icon: first 2 chars abbreviation
        const abbr = prog.replace(/[^a-zA-Z0-9\s]/g, '').trim().split(/\s+/).slice(0, 2).map(w => w[0] || '').join('').toUpperCase() || prog.slice(0, 2).toUpperCase();
        const count = _examCountCache[prog] || 0;

        const nameHtml = query
            ? prog.replace(new RegExp(escRegex(query), 'gi'), m => `<mark>${escHtml(m)}</mark>`)
            : escHtml(prog);

        item.innerHTML = `
      <div class="prog-option-icon">${abbr}</div>
      <div class="prog-option-text">
        <div class="prog-option-name">${nameHtml}</div>
        <div class="prog-option-exam-count">${count} exam${count !== 1 ? 's' : ''} in timetable</div>
      </div>
      <svg class="prog-check" viewBox="0 0 24 24"><path d="M9 16.17L4.83 12l-1.42 1.41L9 19 21 7l-1.41-1.41L9 16.17z"/></svg>
    `;

        item.addEventListener('mousedown', e => {
            e.preventDefault(); // prevent blur before commit
            handleSelection(prog);
        });

        frag.appendChild(item);
    });

    progList.appendChild(frag);

    // Scroll selected item into view
    const sel = progList.querySelector('.prog-option.selected');
    if (sel) sel.scrollIntoView({ block: 'nearest' });
}

// ── 4. filterProgrammes ───────────────────────────────────────
function filterProgrammes(query) {
    if (!query.trim()) {
        // No query → show all
        renderDropdown(allProgrammes, '');
        return;
    }

    const q = query.trim().toLowerCase();

    // Score each programme
    const scored = allProgrammes.map(p => {
        const pl = p.toLowerCase();
        let score = 0;
        if (pl === q) score = 100;
        else if (pl.startsWith(q)) score = 80;
        else if (pl.includes(q)) score = 50;
        else {
            // Token matching — every query token must match
            const tokens = q.split(/\s+/).filter(t => t.length > 0);
            const matched = tokens.filter(t => pl.includes(t));
            score = matched.length > 0 ? (matched.length / tokens.length) * 30 : 0;
        }
        return { p, score };
    }).filter(x => x.score > 0).sort((a, b) => b.score - a.score);

    renderDropdown(scored.map(x => x.p), q);
    _focusedIndex = scored.length > 0 ? 0 : -1;
    highlightFocused();
}

// ── 5. handleSelection ───────────────────────────────────────
function handleSelection(val) {
    _selectedProg = val;

    // Update trigger input (for filtering logic compatibility)
    progInput.value = val;

    // Show selected pill
    progSelectedText.textContent = val;
    progSelectedPill.classList.add('visible');

    // Show clear button
    progClearBtn.classList.add('visible');

    // Update list rendering (tick mark + highlight)
    const items = progList.querySelectorAll('.prog-option');
    items.forEach(el => {
        const isSelected = el.dataset.value === val;
        el.classList.toggle('selected', isSelected);
        el.setAttribute('aria-selected', isSelected ? 'true' : 'false');
    });

    closeDropdown();
}

// ── Open / Close ──────────────────────────────────────────────
function openDropdown() {
    if (_isOpen || progInput.disabled) return;
    _isOpen = true;
    progDropdown.classList.add('open');
    progTrigger.classList.add('open');
    progChevron.classList.add('rotated');
    progSearchInput.value = '';
    filterProgrammes('');
    // Focus search input inside dropdown
    requestAnimationFrame(() => progSearchInput.focus());
}

function closeDropdown() {
    if (!_isOpen) return;
    _isOpen = false;
    progDropdown.classList.remove('open');
    progTrigger.classList.remove('open');
    progChevron.classList.remove('rotated');
    _focusedIndex = -1;
}

function toggleDropdown() {
    _isOpen ? closeDropdown() : openDropdown();
}

// ── Keyboard navigation ──────────────────────────────────────
function highlightFocused() {
    const items = progList.querySelectorAll('.prog-option');
    items.forEach((el, i) => el.classList.toggle('focused', i === _focusedIndex));
    if (_focusedIndex >= 0 && items[_focusedIndex]) {
        items[_focusedIndex].scrollIntoView({ block: 'nearest' });
    }
}

// ── Trigger input: typing in the main field ──────────────────
progInput.addEventListener('focus', () => {
    if (!progInput.disabled && !_isOpen) openDropdown();
});

progInput.addEventListener('input', () => {
    const q = progInput.value;
    _selectedProg = ''; // typing clears confirmed selection
    progSelectedPill.classList.remove('visible');
    progClearBtn.classList.toggle('visible', q.length > 0);

    if (!_isOpen) openDropdown();
    // Mirror to in-dropdown search
    progSearchInput.value = q;
    filterProgrammes(q);
});

progInput.addEventListener('keydown', e => handleKeyNav(e, () => {
    if (!_isOpen) openDropdown();
}));

// ── In-dropdown search input ──────────────────────────────────
progSearchInput.addEventListener('input', () => {
    const q = progSearchInput.value;
    _focusedIndex = 0;
    filterProgrammes(q);
    // Mirror to trigger field for consistency
    progInput.value = q;
    progClearBtn.classList.toggle('visible', q.length > 0);
});

progSearchInput.addEventListener('keydown', e => handleKeyNav(e, () => { }));

function handleKeyNav(e, onArrow) {
    const items = progList.querySelectorAll('.prog-option');
    switch (e.key) {
        case 'ArrowDown':
            e.preventDefault();
            onArrow();
            _focusedIndex = Math.min(_focusedIndex + 1, items.length - 1);
            highlightFocused();
            break;
        case 'ArrowUp':
            e.preventDefault();
            _focusedIndex = Math.max(_focusedIndex - 1, 0);
            highlightFocused();
            break;
        case 'Enter':
            e.preventDefault();
            if (_focusedIndex >= 0 && items[_focusedIndex]) {
                handleSelection(items[_focusedIndex].dataset.value);
            } else if (progInput.value.trim()) {
                // Accept typed value directly
                handleSelection(progInput.value.trim());
            }
            break;
        case 'Escape':
            closeDropdown();
            progInput.focus();
            break;
        case 'Tab':
            closeDropdown();
            break;
    }
}

// ── Chevron toggle ────────────────────────────────────────────
progChevron.addEventListener('click', e => {
    e.stopPropagation();
    toggleDropdown();
    if (_isOpen) progSearchInput.focus();
    else progInput.focus();
});

// ── Clear button ──────────────────────────────────────────────
progClearBtn.addEventListener('click', e => {
    e.stopPropagation();
    _selectedProg = '';
    progInput.value = '';
    progSearchInput.value = '';
    progSelectedPill.classList.remove('visible');
    progClearBtn.classList.remove('visible');
    filterProgrammes('');
    progInput.focus();
    if (!_isOpen) openDropdown();
});

// ── Close on outside click ────────────────────────────────────
document.addEventListener('mousedown', e => {
    if (!progSelector.contains(e.target)) closeDropdown();
});

function escRegex(s) {
    return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/* ═══════════════════════════════════════════════════════════════
   GENERATE SCHEDULE
═══════════════════════════════════════════════════════════════ */
function generateSchedule() {
    const progQuery = progInput.value.trim();
    const yearQuery = document.getElementById('yearSelect').value;
    const semQuery = document.getElementById('semesterSelect').value;
    const unitQuery = document.getElementById('unitCodeInput').value.trim().toUpperCase();

    if (!progQuery) {
        showToast('Please select or type your programme name first.', true);
        if (!_isOpen) openDropdown();
        return;
    }

    if (allExams.length === 0) {
        showToast('Please upload your timetable Excel file first.', true);
        return;
    }

    const btn = document.getElementById('generateBtn');
    btn.classList.add('loading');
    btn.disabled = true;

    setTimeout(() => {
        const results = filterExams(progQuery, yearQuery, semQuery, unitQuery);
        results.sort(sortExams);
        currentSchedule = results;

        renderResults(results, { programme: progQuery, year: yearQuery, semester: semQuery, unitCode: unitQuery });

        btn.classList.remove('loading');
        btn.disabled = false;

        const card = document.getElementById('resultsCard');
        card.classList.add('visible');
        card.scrollIntoView({ behavior: 'smooth', block: 'start' });

        if (results.length === 0) {
            showToast('No exams matched your filters. Try broadening your search.', true);
        } else {
            showToast(`Found ${results.length} exam${results.length > 1 ? 's' : ''} in your schedule.`);
        }
    }, 400);
}

/* ─── FILTER LOGIC ────────────────────────── */
/* ══════════════════════════════════════════════════════════════
   FILTER — strict matching on all fields
   ─ Programme : exact match, case-insensitive
                 (user MUST select from the dropdown to get a clean value)
   ─ Year      : exact match  e.g. "Y2" === exam.year
   ─ Semester  : exact match  e.g. "S2" === exam.semester
   ─ Unit code : exact match on normalised code (spaces stripped, uppercase)
══════════════════════════════════════════════════════════════ */
function filterExams(progQuery, yearQuery, semQuery, unitQuery) {
    // Normalise filter inputs the same way we normalised stored data
    const pq = progQuery.trim().toLowerCase();
    const uq = unitQuery.replace(/\s+/g, '').toUpperCase();

    return allExams.filter(exam => {

        // ── 1. Programme — exact case-insensitive match ─────────────
        // The user always picks from the dropdown so this is a clean exact value.
        if (exam.programme.trim().toLowerCase() !== pq) return false;

        // ── 2. Year — exact match (optional) ────────────────────────
        // yearQuery comes from the <select>: "Y1" | "Y2" | "Y3" | "Y4" | ""
        if (yearQuery && exam.year !== yearQuery) return false;

        // ── 3. Semester — exact match (optional) ────────────────────
        // semQuery comes from the <select>: "S1" | "S2" | "T1" | "T2" | "T3" | ""
        if (semQuery && exam.semester !== semQuery) return false;

        // ── 4. Unit code — exact match on normalised value (optional) ─
        if (uq) {
            const ec = exam.unit_code.replace(/\s+/g, '').toUpperCase();
            if (ec !== uq) return false;
        }

        // ── 5. Final completeness check — reject records missing key fields ──
        if (!exam.unit_code || !exam.date || !exam.time) return false;

        return true;
    });
}

function sortExams(a, b) {
    // Sort by date then time
    const da = a.date instanceof Date ? a.date : new Date(a.date);
    const db = b.date instanceof Date ? b.date : new Date(b.date);
    if (da < db) return -1;
    if (da > db) return 1;
    // Same date: sort by time slot
    const ta = timeOrder(a.time);
    const tb = timeOrder(b.time);
    return ta - tb;
}

function timeOrder(t) {
    const m = t.match(/(\d+):(\d+)\s*(AM|PM)/i);
    if (!m) return 0;
    let h = parseInt(m[1]);
    const min = parseInt(m[2]);
    if (m[3].toUpperCase() === 'PM' && h !== 12) h += 12;
    return h * 60 + min;
}

/* ═══════════════════════════════════════════════════════════════
   RENDER
═══════════════════════════════════════════════════════════════ */
function renderResults(data, meta) {
    const tbody = document.getElementById('tableBody');
    const metaPills = document.getElementById('metaPills');
    const summaryStrip = document.getElementById('summaryStrip');

    // Pills
    const pillsHtml = [
        meta.programme,
        meta.year ? yearLabel(meta.year) : null,
        meta.semester ? semLabel(meta.semester) : null,
        meta.unitCode ? 'Code: ' + meta.unitCode : null,
    ].filter(Boolean).map(p => `<span class="meta-pill">${escHtml(p)}</span>`).join('');
    metaPills.innerHTML = pillsHtml;

    // Summary
    const uniqueDates = [...new Set(data.map(e => formatDate(e.date)))].filter(Boolean);
    const uniqueVenues = [...new Set(data.map(e => e.venue))].filter(v => v && v !== '—');
    summaryStrip.innerHTML = `
    <div class="summary-item"><div class="num">${data.length}</div><div class="lbl">Exams</div></div>
    <div class="summary-item"><div class="num">${uniqueDates.length}</div><div class="lbl">Exam Days</div></div>
    <div class="summary-item"><div class="num">${uniqueVenues.length}</div><div class="lbl">Venues</div></div>
  `;

    if (data.length === 0) {
        tbody.innerHTML = `
      <tr><td colspan="5">
        <div class="empty-state">
          <svg viewBox="0 0 24 24"><path d="M12 2C6.48 2 2 6.48 2 12s4.48 10 10 10 10-4.48 10-10S17.52 2 12 2zm1 15h-2v-2h2v2zm0-4h-2V7h2v6z"/></svg>
          <strong>No exams found</strong>
          <p>No results match your filter combination. Try a broader programme name or leave year/semester blank.</p>
        </div>
      </td></tr>`;
        return;
    }

    tbody.innerHTML = data.map(exam => `
    <tr>
      <td><span class="td-code">${escHtml(exam.unit_code)}</span></td>
      <td class="td-unit">${escHtml(exam.unit_name)}</td>
      <td class="td-date">${escHtml(formatDate(exam.date))}</td>
      <td class="td-time">${escHtml(exam.time)}</td>
      <td class="td-venue">${escHtml(exam.venue)}</td>
    </tr>
  `).join('');
}

function formatDate(d) {
    if (!d || d === '—') return '—';
    const dt = d instanceof Date ? d : new Date(d);
    if (isNaN(dt)) return String(d);
    return dt.toLocaleDateString('en-KE', { weekday: 'short', day: 'numeric', month: 'short', year: 'numeric' });
}

function yearLabel(y) {
    const map = { Y1: 'Year 1', Y2: 'Year 2', Y3: 'Year 3', Y4: 'Year 4' };
    return map[y] || y;
}
function semLabel(s) {
    const map = { S1: 'Sem 1', S2: 'Sem 2', T1: 'Trim 1', T2: 'Trim 2', T3: 'Trim 3' };
    return map[s] || s;
}

/* ═══════════════════════════════════════════════════════════════
   PDF EXPORT  — Landscape A4, fixed column widths, no overflow
═══════════════════════════════════════════════════════════════ */
function downloadPDF() {
    if (currentSchedule.length === 0) {
        showToast('Generate a schedule first.', true);
        return;
    }

    const { jsPDF } = window.jspdf;

    // ── Landscape A4: 297 × 210 mm ──────────────────────────────
    const doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });

    const PAGE_W = 297;   // landscape width
    const PAGE_H = 210;   // landscape height
    const MARGIN = 14;
    const USABLE = PAGE_W - MARGIN * 2;   // 269 mm

    const programme = progInput.value.trim();
    const yearVal = document.getElementById('yearSelect').value;
    const semVal = document.getElementById('semesterSelect').value;
    const yearTxt = yearVal ? yearLabel(yearVal) : 'All Years';
    const semTxt = semVal ? semLabel(semVal) : 'All Semesters';
    const generated = new Date().toLocaleDateString('en-KE',
        { day: 'numeric', month: 'long', year: 'numeric' });

    // ── GREEN HEADER BANNER ──────────────────────────────────────
    doc.setFillColor(20, 83, 45);
    doc.rect(0, 0, PAGE_W, 30, 'F');

    doc.setTextColor(255, 255, 255);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(18);
    doc.text('EXAM SCHEDULE', MARGIN, 12);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8.5);
    doc.text('Kirinyaga University  ·  Final Examination Timetable  ·  April 2026', MARGIN, 20);
    doc.text(`Generated: ${generated}`, PAGE_W - MARGIN, 20, { align: 'right' });

    // ── STUDENT DETAILS BLOCK ────────────────────────────────────
    doc.setTextColor(20, 83, 45);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(9.5);
    doc.text('Student Details', MARGIN, 40);

    doc.setDrawColor(187, 247, 208);
    doc.setLineWidth(0.4);
    doc.line(MARGIN, 42, PAGE_W - MARGIN, 42);

    doc.setTextColor(40, 40, 40);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(9);
    doc.text(`Programme:`, MARGIN, 49);
    doc.setFont('helvetica', 'bold');
    doc.text(programme, MARGIN + 28, 49);

    doc.setFont('helvetica', 'normal');
    doc.text(`Year of Study:`, MARGIN, 56);
    doc.setFont('helvetica', 'bold');
    doc.text(yearTxt, MARGIN + 28, 56);

    doc.setFont('helvetica', 'normal');
    doc.text(`Semester:`, MARGIN + 85, 56);
    doc.setFont('helvetica', 'bold');
    doc.text(semTxt, MARGIN + 85 + 22, 56);

    // ── TABLE ────────────────────────────────────────────────────
    // Landscape usable = 269 mm.  Column split:
    //   Code  28 | Name 107 | Date 46 | Time 50 | Venue 38  → 269
    const rows = currentSchedule.map(exam => [
        exam.unit_code,
        exam.unit_name,
        formatDate(exam.date),
        exam.time,
        exam.venue
    ]);

    doc.autoTable({
        startY: 62,
        head: [['Unit Code', 'Unit Name', 'Date', 'Time', 'Venue']],
        body: rows,
        headStyles: {
            fillColor: [20, 83, 45],
            textColor: 255,
            fontStyle: 'bold',
            fontSize: 8,
            cellPadding: 3.5,
            valign: 'middle',
        },
        bodyStyles: {
            fontSize: 7.5,
            cellPadding: 3,
            textColor: [25, 25, 25],
            overflow: 'linebreak',   // ← wraps long unit names; no cut-off warning
            valign: 'top',
        },
        alternateRowStyles: { fillColor: [240, 253, 244] },
        columnStyles: {
            0: { cellWidth: 28, fontStyle: 'bold', halign: 'left' },
            1: { cellWidth: 107, overflow: 'linebreak' },
            2: { cellWidth: 46, halign: 'left' },
            3: { cellWidth: 50, halign: 'left' },
            4: { cellWidth: 38, halign: 'left' },
        },
        margin: { left: MARGIN, right: MARGIN },
        tableLineColor: [187, 247, 208],
        tableLineWidth: 0.2,
        // ── Per-page footer ───────────────────────────────────────
        didDrawPage: (hookData) => {
            const totalPages = doc.internal.getNumberOfPages();
            const footerY = PAGE_H - 6;

            // Left: app + university credit
            doc.setFontSize(6.5);
            doc.setFont('helvetica', 'normal');
            doc.setTextColor(160, 160, 160);
            doc.text(
                'Exam Schedule Organizer  ·  Kirinyaga University  ·  April 2026',
                MARGIN, footerY
            );

            // Centre: "Built by Andrew"
            doc.setFontSize(6.5);
            doc.setTextColor(140, 140, 140);
            doc.text('Built by Andrew', PAGE_W / 2, footerY, { align: 'center' });

            // Right: page number
            doc.setFontSize(6.5);
            doc.setTextColor(160, 160, 160);
            doc.text(
                `Page ${hookData.pageNumber} of ${totalPages}`,
                PAGE_W - MARGIN, footerY, { align: 'right' }
            );
        }
    });

    const safeName = programme.replace(/[^a-z0-9]/gi, '-').toLowerCase().slice(0, 40);
    doc.save(`exam-schedule-${safeName}.pdf`);
    showToast('PDF downloaded successfully!');
}

/* ═══════════════════════════════════════════════════════════════
   UTILITIES
═══════════════════════════════════════════════════════════════ */
function escHtml(s) {
    return String(s)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

function showToast(msg, isError = false) {
    const toast = document.getElementById('toast');
    const toastMsg = document.getElementById('toastMsg');
    toast.classList.toggle('error', isError);
    toastMsg.textContent = msg;
    toast.classList.add('show');
    clearTimeout(toast._timer);
    toast._timer = setTimeout(() => toast.classList.remove('show'), 3400);
}

function showError(msg) {
    const el = document.getElementById('errorMsg');
    document.getElementById('errorText').textContent = msg;
    el.classList.add('show');
    document.getElementById('progressWrap').classList.remove('show');
}
function hideError() {
    document.getElementById('errorMsg').classList.remove('show');
}