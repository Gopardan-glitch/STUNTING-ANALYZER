const WHO_HEIGHT_STANDARDS = {
    L: [
        [49.9, 1.89, 1.89], [54.7, 1.95, 1.95], [58.4, 2.00, 2.00], [61.4, 2.04, 2.04], [63.9, 2.08, 2.08],
        [65.9, 2.11, 2.11], [67.6, 2.14, 2.14], [69.2, 2.17, 2.17], [70.6, 2.20, 2.20], [72.0, 2.23, 2.23],
        [73.3, 2.26, 2.26], [74.5, 2.29, 2.29], [75.7, 2.32, 2.32], [76.9, 2.35, 2.35], [78.0, 2.38, 2.38],
        [79.1, 2.41, 2.41], [80.2, 2.45, 2.45], [81.2, 2.48, 2.48], [82.3, 2.52, 2.52], [83.2, 2.55, 2.55],
        [84.2, 2.59, 2.59], [85.1, 2.62, 2.62], [86.0, 2.66, 2.66], [86.9, 2.70, 2.70], [87.1, 2.74, 2.74],
        [88.0, 2.78, 2.78], [88.8, 2.82, 2.82], [89.6, 2.86, 2.86], [90.4, 2.90, 2.90], [91.2, 2.94, 2.94],
        [91.9, 2.98, 2.98], [92.7, 3.02, 3.02], [93.4, 3.06, 3.06], [94.1, 3.10, 3.10], [94.8, 3.14, 3.14],
        [95.4, 3.18, 3.18], [96.1, 3.22, 3.22], [96.7, 3.26, 3.26], [97.4, 3.30, 3.30], [98.0, 3.34, 3.34],
        [98.6, 3.38, 3.38], [99.2, 3.42, 3.42], [99.9, 3.46, 3.46], [100.4, 3.50, 3.50], [101.0, 3.54, 3.54],
        [101.6, 3.58, 3.58], [102.2, 3.62, 3.62], [102.8, 3.66, 3.66], [103.3, 3.70, 3.70], [103.9, 3.74, 3.74],
        [104.4, 3.78, 3.78], [105.0, 3.82, 3.82], [105.6, 3.86, 3.86], [106.1, 3.90, 3.90], [106.7, 3.94, 3.94],
        [107.2, 3.98, 3.98], [107.8, 4.02, 4.02], [108.3, 4.06, 4.06], [108.9, 4.10, 4.10], [109.4, 4.14, 4.14],
        [110.0, 4.18, 4.18]
    ],
    P: [
        [49.1, 1.86, 1.86], [53.7, 1.93, 1.93], [57.1, 1.99, 1.99], [59.8, 2.04, 2.04], [62.1, 2.09, 2.09],
        [64.0, 2.13, 2.13], [65.7, 2.17, 2.17], [67.3, 2.21, 2.21], [68.7, 2.25, 2.25], [70.1, 2.29, 2.29],
        [71.5, 2.33, 2.33], [72.8, 2.37, 2.37], [74.0, 2.41, 2.41], [75.2, 2.45, 2.45], [76.4, 2.49, 2.49],
        [77.5, 2.53, 2.53], [78.6, 2.57, 2.57], [79.7, 2.61, 2.61], [80.7, 2.65, 2.65], [81.7, 2.69, 2.69],
        [82.7, 2.73, 2.73], [83.7, 2.77, 2.77], [84.6, 2.81, 2.81], [85.5, 2.85, 2.85], [85.7, 2.89, 2.89],
        [86.6, 2.93, 2.93], [87.4, 2.97, 2.97], [88.3, 3.01, 3.01], [89.1, 3.05, 3.05], [89.9, 3.09, 3.09],
        [90.7, 3.13, 3.13], [91.4, 3.17, 3.17], [92.2, 3.21, 3.21], [92.9, 3.25, 3.25], [93.6, 3.29, 3.29],
        [94.4, 3.33, 3.33], [95.1, 3.37, 3.37], [95.7, 3.41, 3.41], [96.4, 3.45, 3.45], [97.1, 3.49, 3.49],
        [97.7, 3.53, 3.53], [98.4, 3.57, 3.57], [99.0, 3.61, 3.61], [99.7, 3.65, 3.65], [100.3, 3.69, 3.69],
        [100.9, 3.73, 3.73], [101.5, 3.77, 3.77], [102.1, 3.81, 3.81], [102.7, 3.85, 3.85], [103.3, 3.89, 3.89],
        [103.9, 3.93, 3.93], [104.5, 3.97, 3.97], [105.0, 4.01, 4.01], [105.6, 4.05, 4.05], [106.2, 4.09, 4.09],
        [106.7, 4.13, 4.13], [107.3, 4.17, 4.17], [107.8, 4.21, 4.21], [108.4, 4.25, 4.25], [108.9, 4.29, 4.29],
        [109.4, 4.33, 4.33]
    ]
};

let rawExcelRows = [];
let excelHeaders = [];
let currentFilename = '';
let validBalitaList = [];
let excludedRowsList = [];
let pieChartInstance = null;
let barChartInstance = null;

function escapeHtml(val) {
    return String(val ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

function getTodayLocalInputValue() {
    const now = new Date();
    const y = now.getFullYear();
    const m = String(now.getMonth() + 1).padStart(2, '0');
    const d = String(now.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
}

function parseLocalDateInput(str) {
    if (!str) return null;
    const parts = str.split('-');
    if (parts.length !== 3) return null;
    const y = parseInt(parts[0], 10);
    const m = parseInt(parts[1], 10) - 1;
    const d = parseInt(parts[2], 10);
    const dt = new Date(y, m, d);
    return isNaN(dt.getTime()) ? null : dt;
}

function normalizeGender(val) {
    if (val === undefined || val === null) return null;
    const clean = String(val).trim().toLowerCase().replace(/[^a-z]/g, '');
    if (!clean) return null;

    const maleTokens = ['l', 'lakilaki', 'laki', 'pria', 'cowok', 'm', 'male', 'boy', 'putra'];
    const femaleTokens = ['p', 'perempuan', 'wanita', 'cewek', 'f', 'female', 'girl', 'putri'];

    if (maleTokens.includes(clean)) return 'L';
    if (femaleTokens.includes(clean)) return 'P';
    return null;
}

function parseExcelDate(val) {
    if (val === undefined || val === null || val === '') return null;

    if (val instanceof Date && !isNaN(val.getTime())) {
        return new Date(val.getFullYear(), val.getMonth(), val.getDate());
    }

    if (typeof val === 'number' && val > 20000 && val < 70000) {
        const utcDays = Math.floor(val - 25569);
        const d = new Date(utcDays * 86400 * 1000);
        return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
    }

    const str = String(val).trim();
    const dmyMatch = str.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
    if (dmyMatch) {
        const day = parseInt(dmyMatch[1], 10);
        const month = parseInt(dmyMatch[2], 10) - 1;
        const year = parseInt(dmyMatch[3], 10);
        const d = new Date(year, month, day);
        if (!isNaN(d.getTime())) return d;
    }

    const ymdMatch = str.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
    if (ymdMatch) {
        const year = parseInt(ymdMatch[1], 10);
        const month = parseInt(ymdMatch[2], 10) - 1;
        const day = parseInt(ymdMatch[3], 10);
        const d = new Date(year, month, day);
        if (!isNaN(d.getTime())) return d;
    }

    const fallback = new Date(str);
    if (isNaN(fallback.getTime())) return null;
    return new Date(fallback.getFullYear(), fallback.getMonth(), fallback.getDate());
}

function formatDateID(dateObj) {
    if (!dateObj || isNaN(dateObj.getTime())) return '-';
    const y = dateObj.getFullYear();
    const m = String(dateObj.getMonth() + 1).padStart(2, '0');
    const d = String(dateObj.getDate()).padStart(2, '0');
    return `${d}/${m}/${y}`;
}

function calculateAgeMonths(dob, refDate) {
    let months = (refDate.getFullYear() - dob.getFullYear()) * 12 + (refDate.getMonth() - dob.getMonth());
    if (refDate.getDate() < dob.getDate()) {
        months--;
    }
    return months;
}

function parseNumeric(val) {
    if (typeof val === 'number') return isNaN(val) ? null : val;
    if (val === undefined || val === null || val === '') return null;
    const cleaned = String(val).replace(',', '.').replace(/[^0-9.\-]/g, '');
    const num = parseFloat(cleaned);
    return isNaN(num) ? null : num;
}

function adjustHeightByMode(heightCm, ageMonths, mode) {
    if (mode === 'standing_all' && ageMonths < 24) {
        return Number((heightCm + 0.7).toFixed(1));
    }
    if (mode === 'supine_all' && ageMonths >= 24) {
        return Number((heightCm - 0.7).toFixed(1));
    }
    return Number(heightCm.toFixed(1));
}

function computeZScore(genderCode, ageMonths, heightCm) {
    const age = Math.max(0, Math.min(60, Math.round(ageMonths)));
    const table = WHO_HEIGHT_STANDARDS[genderCode] || WHO_HEIGHT_STANDARDS.L;
    const [median, sdNeg, sdPos] = table[age];

    const zScore = heightCm < median
        ? (heightCm - median) / sdNeg
        : (heightCm - median) / sdPos;

    let whoCategory = 'Normal';
    let isStunting = false;

    if (zScore < -3) {
        whoCategory = 'Sangat Pendek';
        isStunting = true;
    } else if (zScore >= -3 && zScore < -2) {
        whoCategory = 'Pendek';
        isStunting = true;
    } else if (zScore >= -2 && zScore <= 3) {
        whoCategory = 'Normal';
        isStunting = false;
    } else {
        whoCategory = 'Tinggi';
        isStunting = false;
    }

    return {
        zScore: Number(zScore.toFixed(2)),
        whoCategory,
        isStunting,
        classificationLabel: isStunting ? 'Stunting' : 'Tidak Stunting'
    };
}

function handleFileSelect(event) {
    const file = event.target.files[0];
    if (file) processExcelFile(file);
}

function processExcelFile(file) {
    currentFilename = file.name;
    const reader = new FileReader();

    reader.onload = function (e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array', cellDates: true });
            const firstSheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[firstSheetName];
            const jsonRows = XLSX.utils.sheet_to_json(worksheet, { defval: '' });

            if (!jsonRows || jsonRows.length === 0) {
                showToast('File Excel kosong atau tidak memiliki baris data.', 'error');
                return;
            }

            rawExcelRows = jsonRows;
            excelHeaders = Object.keys(jsonRows[0]);

            document.getElementById('file-info-badge').classList.remove('hidden');
            document.getElementById('loaded-filename').textContent = currentFilename;
            document.getElementById('loaded-rowcount').textContent = `${rawExcelRows.length} baris ditemukan`;
            document.getElementById('header-reset-btn').classList.remove('hidden');

            document.getElementById('s2-filename').textContent = currentFilename;
            document.getElementById('s2-total-cols').textContent = excelHeaders.length;

            setupColumnSelection(excelHeaders);
            document.getElementById('column-section').classList.remove('hidden');
            document.getElementById('result-section').classList.add('hidden');
            showToast(`File "${currentFilename}" dimuat. Silakan pilih kolom lalu klik Proses Data.`, 'success');
        } catch (err) {
            console.error(err);
            showToast('Gagal membaca file Excel. Pastikan format file valid (.xlsx, .xls, .csv).', 'error');
        }
    };

    reader.readAsArrayBuffer(file);
}

function setupColumnSelection(headers) {
    const selects = ['map-nama', 'map-gender', 'map-dob', 'map-tb', 'map-bb'];
    selects.forEach(id => {
        const el = document.getElementById(id);
        el.innerHTML = `<option value="">-- Pilih Kolom --</option>` +
            headers.map(h => `<option value="${escapeHtml(h)}">${escapeHtml(h)}</option>`).join('');
    });

    const findCol = (keywords) => {
        return headers.find(h => {
            const low = h.toLowerCase().trim();
            return keywords.some(kw => low.includes(kw));
        }) || '';
    };

    document.getElementById('map-nama').value = findCol(['nama anak', 'nama balita', 'nama', 'name']);
    document.getElementById('map-gender').value = findCol(['jenis kelamin', 'kelamin', 'gender', 'sex', 'jk', 'l/p']);
    document.getElementById('map-dob').value = findCol(['tanggal lahir', 'tgl lahir', 'tgl_lahir', 'lahir', 'dob', 'birth']);
    document.getElementById('map-tb').value = findCol(['tinggi', 'panjang', 'tb', 'pb', 'height']);
    document.getElementById('map-bb').value = findCol(['berat', 'bb', 'weight']);
}

function processData() {
    if (rawExcelRows.length === 0) {
        showToast('Silakan pilih file Excel terlebih dahulu.', 'error');
        return;
    }

    const colNama = document.getElementById('map-nama').value;
    const colGender = document.getElementById('map-gender').value;
    const colDob = document.getElementById('map-dob').value;
    const colTb = document.getElementById('map-tb').value;
    const colBb = document.getElementById('map-bb').value;

    if (!colNama || !colGender || !colDob || !colTb || !colBb) {
        showToast('Harap pilih ke-5 kolom inti yang dianalisis terlebih dahulu.', 'error');
        return;
    }

    const refDateStr = document.getElementById('reference-date-input').value;
    const refDate = parseLocalDateInput(refDateStr) || new Date();
    const measureMode = document.getElementById('measure-mode-select').value;

    validBalitaList = [];
    excludedRowsList = [];

    rawExcelRows.forEach((row, index) => {
        const excelRowNum = index + 2;
        const nama = String(row[colNama] || '').trim();
        const rawGender = row[colGender];
        const genderCode = normalizeGender(rawGender);
        const dobObj = parseExcelDate(row[colDob]);
        const rawTb = parseNumeric(row[colTb]);
        const rawBb = parseNumeric(row[colBb]);

        if (!nama) {
            excludedRowsList.push({
                excelRowNum, nama: '(Kosong)', rawGender: rawGender || '-', dobStr: '-',
                ageText: '-', tb: rawTb, bb: rawBb, reason: 'Nama anak kosong'
            });
            return;
        }

        if (!genderCode) {
            excludedRowsList.push({
                excelRowNum, nama, rawGender: rawGender || '(Kosong)',
                dobStr: dobObj ? formatDateID(dobObj) : String(row[colDob] || '-'),
                ageText: '-', tb: rawTb, bb: rawBb, reason: `Format Jenis Kelamin tidak dikenali ("${String(rawGender)}")`
            });
            return;
        }

        if (!dobObj) {
            excludedRowsList.push({
                excelRowNum, nama, rawGender: genderCode === 'L' ? 'Laki-laki (L)' : 'Perempuan (P)',
                dobStr: String(row[colDob] || '(Kosong)'),
                ageText: '-', tb: rawTb, bb: rawBb, reason: 'Format Tanggal Lahir tidak valid'
            });
            return;
        }

        const months = calculateAgeMonths(dobObj, refDate);

        if (months < 0) {
            excludedRowsList.push({
                excelRowNum, nama, rawGender: genderCode === 'L' ? 'Laki-laki (L)' : 'Perempuan (P)',
                dobStr: formatDateID(dobObj),
                ageText: `${months} bln`, tb: rawTb, bb: rawBb, reason: 'Tanggal lahir melebihi tanggal acuan'
            });
            return;
        }

        if (months > 60) {
            const yearsDisp = (months / 12).toFixed(1);
            excludedRowsList.push({
                excelRowNum, nama, rawGender: genderCode === 'L' ? 'Laki-laki (L)' : 'Perempuan (P)',
                dobStr: formatDateID(dobObj),
                ageText: `${months} bln (${yearsDisp} thn)`, tb: rawTb, bb: rawBb,
                reason: 'Usia melebihi 5 tahun (> 60 bulan) — Bukan kategori Balita'
            });
            return;
        }

        if (rawTb === null || rawTb < 35 || rawTb > 135 || rawBb === null || rawBb < 1.5 || rawBb > 40) {
            excludedRowsList.push({
                excelRowNum, nama, rawGender: genderCode === 'L' ? 'Laki-laki (L)' : 'Perempuan (P)',
                dobStr: formatDateID(dobObj),
                ageText: `${months} bln`, tb: rawTb, bb: rawBb,
                reason: 'Nilai TB/PB (35–135 cm) atau BB (1,5–40 kg) di luar rentang wajar balita'
            });
            return;
        }

        const adjustedTb = adjustHeightByMode(rawTb, months, measureMode);
        const calc = computeZScore(genderCode, months, adjustedTb);

        validBalitaList.push({
            excelRowNum,
            nama,
            genderCode,
            genderLabel: genderCode === 'L' ? 'Laki-laki' : 'Perempuan',
            dobObj,
            dobStr: formatDateID(dobObj),
            ageMonths: months,
            rawTb: Number(rawTb.toFixed(1)),
            tb: adjustedTb,
            bb: Number(rawBb.toFixed(1)),
            zScore: calc.zScore,
            whoCategory: calc.whoCategory,
            isStunting: calc.isStunting,
            classificationLabel: calc.classificationLabel
        });
    });

    updateSummaryAndCharts();
    renderValidTable();
    renderExcludedTable();

    const resSec = document.getElementById('result-section');
    resSec.classList.remove('hidden');
    resSec.scrollIntoView({ behavior: 'smooth', block: 'start' });
    showToast('Data berhasil diproses!', 'success');
}

function updateSummaryAndCharts() {
    const totalRaw = rawExcelRows.length;
    const totalValid = validBalitaList.length;
    const totalExcluded = excludedRowsList.length;

    document.getElementById('audit-raw-total').textContent = totalRaw;
    document.getElementById('audit-valid-total').textContent = totalValid;
    document.getElementById('audit-excluded-total').textContent = totalExcluded;

    document.getElementById('badge-valid-count').textContent = totalValid;
    document.getElementById('badge-excluded-count').textContent = totalExcluded;

    const boysCount = validBalitaList.filter(b => b.genderCode === 'L').length;
    const girlsCount = validBalitaList.filter(b => b.genderCode === 'P').length;

    const severelyCount = validBalitaList.filter(b => b.whoCategory === 'Sangat Pendek').length;
    const stuntedCount = validBalitaList.filter(b => b.whoCategory === 'Pendek').length;
    const totalStunting = severelyCount + stuntedCount;

    const normalCount = validBalitaList.filter(b => b.whoCategory === 'Normal').length;
    const tallCount = validBalitaList.filter(b => b.whoCategory === 'Tinggi').length;
    const totalNonStunting = normalCount + tallCount;

    const formatPct = (count) => totalValid > 0 ? ((count / totalValid) * 100).toFixed(1) + '%' : '0%';

    document.getElementById('stat-total-balita').textContent = totalValid;
    document.getElementById('stat-boys-count').textContent = boysCount;
    document.getElementById('stat-girls-count').textContent = girlsCount;

    document.getElementById('stat-stunting-count').textContent = totalStunting;
    document.getElementById('stat-stunting-pct').textContent = formatPct(totalStunting);
    document.getElementById('stat-severely-count').textContent = severelyCount;
    document.getElementById('stat-severely-pct').textContent = formatPct(severelyCount);
    document.getElementById('stat-stunted-count').textContent = stuntedCount;
    document.getElementById('stat-stunted-pct').textContent = formatPct(stuntedCount);

    document.getElementById('stat-nonstunting-count').textContent = totalNonStunting;
    document.getElementById('stat-nonstunting-pct').textContent = formatPct(totalNonStunting);
    document.getElementById('stat-normal-count').textContent = normalCount;
    document.getElementById('stat-normal-pct').textContent = formatPct(normalCount);
    document.getElementById('stat-tall-count').textContent = tallCount;
    document.getElementById('stat-tall-pct').textContent = formatPct(tallCount);

    const ctxPie = document.getElementById('stuntingPieChart').getContext('2d');
    if (pieChartInstance) pieChartInstance.destroy();

    const stuntingPctNum = totalValid > 0 ? Number(((totalStunting / totalValid) * 100).toFixed(1)) : 0;
    const nonStuntingPctNum = totalValid > 0 ? Number(((totalNonStunting / totalValid) * 100).toFixed(1)) : 0;

    pieChartInstance = new Chart(ctxPie, {
        type: 'doughnut',
        data: {
            labels: [
                `Stunting (${stuntingPctNum}%)`,
                `Tidak Stunting (${nonStuntingPctNum}%)`
            ],
            datasets: [{
                data: [totalStunting, totalNonStunting],
                backgroundColor: ['#e11d48', '#10b981'],
                borderWidth: 3,
                borderColor: '#ffffff',
                hoverOffset: 6
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            cutout: '62%',
            plugins: {
                legend: {
                    position: 'bottom',
                    labels: {
                        usePointStyle: true,
                        padding: 16,
                        font: { family: 'Inter', size: 12, weight: '600' }
                    }
                }
            }
        }
    });

    const ctxBar = document.getElementById('genderComparisonChart').getContext('2d');
    if (barChartInstance) barChartInstance.destroy();

    const boysStunting = validBalitaList.filter(b => b.genderCode === 'L' && b.isStunting).length;
    const boysNonStunting = validBalitaList.filter(b => b.genderCode === 'L' && !b.isStunting).length;
    const girlsStunting = validBalitaList.filter(b => b.genderCode === 'P' && b.isStunting).length;
    const girlsNonStunting = validBalitaList.filter(b => b.genderCode === 'P' && !b.isStunting).length;

    barChartInstance = new Chart(ctxBar, {
        type: 'bar',
        data: {
            labels: ['Laki-laki (L)', 'Perempuan (P)'],
            datasets: [
                {
                    label: 'Stunting (Pendek & Sangat Pendek)',
                    data: [boysStunting, girlsStunting],
                    backgroundColor: '#e11d48',
                    borderRadius: 6,
                    barPercentage: 0.55
                },
                {
                    label: 'Tidak Stunting (Normal & Tinggi)',
                    data: [boysNonStunting, girlsNonStunting],
                    backgroundColor: '#10b981',
                    borderRadius: 6,
                    barPercentage: 0.55
                }
            ]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            scales: {
                y: {
                    beginAtZero: true,
                    ticks: { stepSize: 1, font: { family: 'Inter', size: 11 } },
                    grid: { color: '#f1f5f9' }
                },
                x: {
                    ticks: { font: { family: 'Inter', size: 12, weight: '600' } },
                    grid: { display: false }
                }
            },
            plugins: {
                legend: {
                    position: 'top',
                    align: 'end',
                    labels: { usePointStyle: true, font: { family: 'Inter', size: 12 } }
                }
            }
        }
    });
}

function switchSubTab(tab) {
    document.getElementById('subtab-panel-valid').classList.toggle('hidden', tab !== 'valid');
    document.getElementById('subtab-panel-excluded').classList.toggle('hidden', tab !== 'excluded');

    document.getElementById('subtab-btn-valid').classList.toggle('tab-active', tab === 'valid');
    document.getElementById('subtab-btn-excluded').classList.toggle('tab-active', tab === 'excluded');
}

function renderValidTable() {
    const query = document.getElementById('search-valid-input').value.toLowerCase().trim();
    const classFilter = document.getElementById('filter-classification').value;
    const genderFilter = document.getElementById('filter-gender').value;

    const filtered = validBalitaList.filter(b => {
        const matchName = !query || b.nama.toLowerCase().includes(query);
        const matchGender = genderFilter === 'ALL' || b.genderCode === genderFilter;

        let matchClass = true;
        if (classFilter === 'STUNTING') matchClass = b.isStunting;
        else if (classFilter === 'TIDAK_STUNTING') matchClass = !b.isStunting;
        else if (classFilter !== 'ALL') matchClass = b.whoCategory === classFilter;

        return matchName && matchGender && matchClass;
    });

    const tbody = document.getElementById('valid-table-body');
    if (filtered.length === 0) {
        tbody.innerHTML = `
            <tr>
                <td colspan="9" class="py-8 text-center text-xs text-slate-500">
                    Tidak ada data balita yang sesuai dengan filter pencarian.
                </td>
            </tr>
        `;
        return;
    }

    tbody.innerHTML = filtered.map((b, idx) => {
        const genderBadge = b.genderCode === 'L'
            ? `<span class="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-xs font-bold bg-sky-100 text-sky-700"><i class="fa-solid fa-mars text-[10px]"></i> L</span>`
            : `<span class="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-xs font-bold bg-pink-100 text-pink-700"><i class="fa-solid fa-venus text-[10px]"></i> P</span>`;

        const whoBadgeMap = {
            'Sangat Pendek': 'bg-rose-100 text-rose-700 border-rose-200',
            'Pendek': 'bg-amber-100 text-amber-800 border-amber-200',
            'Normal': 'bg-emerald-100 text-emerald-700 border-emerald-200',
            'Tinggi': 'bg-sky-100 text-sky-700 border-sky-200'
        };

        const classBadge = b.isStunting
            ? `<span class="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-extrabold bg-rose-600 text-white shadow-2xs">STUNTING</span>`
            : `<span class="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-bold bg-emerald-600 text-white shadow-2xs">TIDAK STUNTING</span>`;

        const zSign = b.zScore > 0 ? '+' : '';
        const tbNote = b.tb !== b.rawTb ? `<div class="text-[11px] text-slate-400">Awal: ${b.rawTb} cm</div>` : '';

        return `
            <tr class="hover:bg-teal-50/30 transition">
                <td class="py-3 px-4 text-xs text-slate-500 font-mono">${idx + 1}</td>
                <td class="py-3 px-4 font-bold text-slate-800">${escapeHtml(b.nama)}</td>
                <td class="py-3 px-4 text-center">${genderBadge}</td>
                <td class="py-3 px-4">
                    <div class="text-xs font-semibold text-slate-700">${escapeHtml(b.dobStr)}</div>
                    <div class="text-[11px] text-teal-700 font-medium">${b.ageMonths} bulan (${(b.ageMonths / 12).toFixed(1)} thn)</div>
                </td>
                <td class="py-3 px-4 text-right font-semibold text-slate-800">
                    ${b.tb} cm
                    ${tbNote}
                </td>
                <td class="py-3 px-4 text-right text-slate-600">${b.bb} kg</td>
                <td class="py-3 px-4 text-center font-mono text-xs font-bold ${b.isStunting ? 'text-rose-600' : 'text-emerald-700'}">
                    ${zSign}${b.zScore.toFixed(2)} SD
                </td>
                <td class="py-3 px-4 text-center">
                    <span class="inline-block px-2.5 py-0.5 rounded-full text-xs font-semibold border ${whoBadgeMap[b.whoCategory]}">${escapeHtml(b.whoCategory)}</span>
                </td>
                <td class="py-3 px-4 text-center">${classBadge}</td>
            </tr>
        `;
    }).join('');
}

function renderExcludedTable() {
    const tbody = document.getElementById('excluded-table-body');
    if (excludedRowsList.length === 0) {
        tbody.innerHTML = `
            <tr>
                <td colspan="7" class="py-8 text-center text-xs text-slate-500">
                    Semua baris dari file Excel lolos filter usia balita (≤ 5 tahun).
                </td>
            </tr>
        `;
        return;
    }

    tbody.innerHTML = excludedRowsList.map(item => `
        <tr class="hover:bg-amber-50/40 transition">
            <td class="py-3 px-4 font-mono text-xs text-slate-500">Baris #${item.excelRowNum}</td>
            <td class="py-3 px-4 font-semibold text-slate-700">${escapeHtml(item.nama)}</td>
            <td class="py-3 px-4 text-xs text-slate-600">${escapeHtml(item.rawGender)}</td>
            <td class="py-3 px-4 text-xs text-slate-600">${escapeHtml(item.dobStr)}</td>
            <td class="py-3 px-4 text-xs font-bold text-amber-700">${escapeHtml(item.ageText)}</td>
            <td class="py-3 px-4 text-right text-xs text-slate-600">${item.tb ?? '-'} cm / ${item.bb ?? '-'} kg</td>
            <td class="py-3 px-4">
                <span class="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-medium bg-amber-100 text-amber-900">
                    <i class="fa-solid fa-filter text-[10px]"></i> ${escapeHtml(item.reason)}
                </span>
            </td>
        </tr>
    `).join('');
}

function exportProcessedExcel() {
    if (validBalitaList.length === 0 && excludedRowsList.length === 0) {
        showToast('Belum ada data yang diproses untuk diekspor.', 'error');
        return;
    }

    const totalValid = validBalitaList.length;
    const totalStunting = validBalitaList.filter(b => b.isStunting).length;
    const totalNonStunting = totalValid - totalStunting;
    const severelyCount = validBalitaList.filter(b => b.whoCategory === 'Sangat Pendek').length;
    const stuntedCount = validBalitaList.filter(b => b.whoCategory === 'Pendek').length;
    const normalCount = validBalitaList.filter(b => b.whoCategory === 'Normal').length;
    const tallCount = validBalitaList.filter(b => b.whoCategory === 'Tinggi').length;

    const boysTotal = validBalitaList.filter(b => b.genderCode === 'L').length;
    const boysStunting = validBalitaList.filter(b => b.genderCode === 'L' && b.isStunting).length;
    const girlsTotal = validBalitaList.filter(b => b.genderCode === 'P').length;
    const girlsStunting = validBalitaList.filter(b => b.genderCode === 'P' && b.isStunting).length;

    const pct = (n) => totalValid > 0 ? ((n / totalValid) * 100).toFixed(2) + '%' : '0.00%';
    const pctOf = (n, d) => d > 0 ? ((n / d) * 100).toFixed(2) + '%' : '0.00%';

    const summarySheetData = [
        { 'Keterangan': 'File Sumber Excel', 'Jumlah': currentFilename, 'Persentase': '-' },
        { 'Keterangan': 'Tanggal Acuan Pengukuran', 'Jumlah': document.getElementById('reference-date-input').value, 'Persentase': '-' },
        { 'Keterangan': 'Total Baris Awal di Excel', 'Jumlah': rawExcelRows.length, 'Persentase': '-' },
        { 'Keterangan': 'Data Difilter Keluar (> 5 Tahun / Invalid)', 'Jumlah': excludedRowsList.length, 'Persentase': '-' },
        { 'Keterangan': 'Total Balita Valid (0 - 60 Bulan)', 'Jumlah': totalValid, 'Persentase': totalValid > 0 ? '100.00%' : '0.00%' },
        { 'Keterangan': 'TOTAL STUNTING (Sangat Pendek + Pendek)', 'Jumlah': totalStunting, 'Persentase': pct(totalStunting) },
        { 'Keterangan': '  - Sangat Pendek (< -3 SD)', 'Jumlah': severelyCount, 'Persentase': pct(severelyCount) },
        { 'Keterangan': '  - Pendek (-3 SD s/d < -2 SD)', 'Jumlah': stuntedCount, 'Persentase': pct(stuntedCount) },
        { 'Keterangan': '  - Stunting Laki-laki (dari total L)', 'Jumlah': `${boysStunting} / ${boysTotal}`, 'Persentase': pctOf(boysStunting, boysTotal) },
        { 'Keterangan': '  - Stunting Perempuan (dari total P)', 'Jumlah': `${girlsStunting} / ${girlsTotal}`, 'Persentase': pctOf(girlsStunting, girlsTotal) },
        { 'Keterangan': 'TOTAL TIDAK STUNTING (Normal + Tinggi)', 'Jumlah': totalNonStunting, 'Persentase': pct(totalNonStunting) },
        { 'Keterangan': '  - Normal (-2 SD s/d +3 SD)', 'Jumlah': normalCount, 'Persentase': pct(normalCount) },
        { 'Keterangan': '  - Tinggi (> +3 SD)', 'Jumlah': tallCount, 'Persentase': pct(tallCount) }
    ];

    const validSheetData = validBalitaList.map((b, idx) => ({
        'No': idx + 1,
        'Nama Anak': b.nama,
        'Jenis Kelamin': b.genderCode,
        'Keterangan Kelamin': b.genderLabel,
        'Tanggal Lahir': b.dobStr,
        'Umur (Bulan)': b.ageMonths,
        'TB/PB Awal (cm)': b.rawTb,
        'TB/PB Terkoreksi (cm)': b.tb,
        'Berat Badan (kg)': b.bb,
        'Z-Score TB/U': b.zScore,
        'Kategori WHO': b.whoCategory,
        'Klasifikasi Akhir': b.classificationLabel
    }));

    const excludedSheetData = excludedRowsList.map(item => ({
        'Baris Excel': item.excelRowNum,
        'Nama Anak': item.nama,
        'Jenis Kelamin': item.rawGender,
        'Tanggal Lahir': item.dobStr,
        'Usia Terhitung': item.ageText,
        'Tinggi Badan (cm)': item.tb ?? '-',
        'Berat Badan (kg)': item.bb ?? '-',
        'Alasan Difilter': item.reason
    }));

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summarySheetData), 'Ringkasan_Persentase');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(validSheetData), 'Hasil_Klasifikasi_Balita');
    if (excludedSheetData.length > 0) {
        XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(excludedSheetData), 'Terfilter_Usia_Diatas_5Thn');
    }

    const today = getTodayLocalInputValue();
    XLSX.writeFile(wb, `Hasil_Klasifikasi_Stunting_${today}.xlsx`);
    showToast('Laporan Excel hasil klasifikasi berhasil diunduh!', 'success');
}

function resetAllData() {
    rawExcelRows = [];
    excelHeaders = [];
    currentFilename = '';
    validBalitaList = [];
    excludedRowsList = [];

    document.getElementById('excel-file-input').value = '';
    document.getElementById('file-info-badge').classList.add('hidden');
    document.getElementById('header-reset-btn').classList.add('hidden');
    document.getElementById('column-section').classList.add('hidden');
    document.getElementById('result-section').classList.add('hidden');

    if (pieChartInstance) { pieChartInstance.destroy(); pieChartInstance = null; }
    if (barChartInstance) { barChartInstance.destroy(); barChartInstance = null; }

    window.scrollTo({ top: 0, behavior: 'smooth' });
    showToast('Data direset.', 'info');
}

function showToast(message, type = 'success') {
    const container = document.getElementById('toast-container');
    const toast = document.createElement('div');

    const colors = {
        success: 'bg-teal-700 text-white border-teal-500',
        error: 'bg-rose-600 text-white border-rose-400',
        info: 'bg-slate-800 text-white border-slate-600'
    };
    const icons = {
        success: 'fa-circle-check',
        error: 'fa-circle-exclamation',
        info: 'fa-circle-info'
    };

    toast.className = `${colors[type] || colors.success} pointer-events-auto px-4 py-3 rounded-xl shadow-lg border flex items-center gap-3 text-xs sm:text-sm font-medium transition-all duration-300`;
    toast.innerHTML = `
        <i class="fa-solid ${icons[type] || icons.success} text-base"></i>
        <span class="flex-grow">${escapeHtml(message)}</span>
    `;

    container.appendChild(toast);
    setTimeout(() => {
        toast.classList.add('opacity-0', '-translate-y-2');
        setTimeout(() => toast.remove(), 300);
    }, 3800);
}

function setupDragAndDrop() {
    const dropzone = document.getElementById('excel-dropzone');
    if (!dropzone) return;

    let dragCounter = 0;
    const fileInput = document.getElementById('excel-file-input');

    dropzone.addEventListener('click', (event) => {
        if (!event.target.closest('button, input, select, a')) fileInput.click();
    });
    dropzone.addEventListener('keydown', (event) => {
        if (event.target === dropzone && (event.key === 'Enter' || event.key === ' ')) {
            event.preventDefault();
            fileInput.click();
        }
    });

    ['dragenter', 'dragover', 'dragleave', 'drop'].forEach(eventName => {
        window.addEventListener(eventName, (e) => {
            e.preventDefault();
            e.stopPropagation();
        }, false);
    });

    window.addEventListener('dragenter', (e) => {
        if (e.dataTransfer && Array.from(e.dataTransfer.types).includes('Files')) {
            dragCounter++;
            dropzone.classList.add('dropzone-active');
        }
    });

    window.addEventListener('dragleave', () => {
        dragCounter = Math.max(0, dragCounter - 1);
        if (dragCounter === 0) {
            dropzone.classList.remove('dropzone-active');
        }
    });

    window.addEventListener('drop', (e) => {
        dragCounter = 0;
        dropzone.classList.remove('dropzone-active');

        const files = e.dataTransfer ? e.dataTransfer.files : null;
        if (files && files.length > 0) {
            const file = files[0];
            const validExt = /\.(xlsx|xls|csv)$/i.test(file.name);
            if (!validExt) {
                showToast('Harap seret file Excel berformat .xlsx, .xls, atau .csv.', 'error');
                return;
            }
            processExcelFile(file);
        }
    });
}

window.addEventListener('DOMContentLoaded', () => {
    document.getElementById('reference-date-input').value = getTodayLocalInputValue();
    document.getElementById('header-reset-btn').addEventListener('click', resetAllData);
    document.getElementById('excel-file-input').addEventListener('change', handleFileSelect);
    document.getElementById('process-data-btn').addEventListener('click', processData);
    document.getElementById('export-excel-btn').addEventListener('click', exportProcessedExcel);
    document.getElementById('subtab-btn-valid').addEventListener('click', () => switchSubTab('valid'));
    document.getElementById('subtab-btn-excluded').addEventListener('click', () => switchSubTab('excluded'));
    document.getElementById('search-valid-input').addEventListener('input', renderValidTable);
    document.getElementById('filter-classification').addEventListener('change', renderValidTable);
    document.getElementById('filter-gender').addEventListener('change', renderValidTable);
    setupDragAndDrop();
});
