
'use strict';

// ==========================================
// PURCHASE EXCEL PRINT
// ==========================================

let workbook = null;
let headers = [];
let sourceRows = [];
let selectedColumns = [];
let gpColumn = null;
let currentFileName = '';

const $ = id => document.getElementById(id);


// ==========================================
// REQUIRED COLUMNS AND PRINT ORDER
// ==========================================

const REQUIRED_HEADERS = [
    'Item.Code',
    'Item.Name',
    'Qty',
    'Unit Rate',
    'Gross.Amt',
    'Net.Amt',
    'Cost',
    'RSP',
    'VAT RSP',
    'GP.%',
    'Vari.%',
    '90Sales',
    'LP.Rate',
    'PurUnitRSP'
];


// ==========================================
// BASIC FUNCTIONS
// ==========================================

function normalize(value) {
    return String(value ?? '')
        .toLowerCase()
        .replace(/[^a-z0-9]/g, '');
}


function setStatus(message, error = false) {
    const status = $('status');

    status.textContent = message;
    status.classList.toggle('error', error);
}


function escapeHtml(value) {
    return String(value ?? '').replace(/[&<>"']/g, char => ({
        '&': '&amp;',
        '<': '&lt;',
        '>': '&gt;',
        '"': '&quot;',
        "'": '&#39;'
    })[char]);
}


function toNumber(value) {

    if (typeof value === 'number' && Number.isFinite(value)) {
        return value;
    }

    if (
        value === null ||
        value === undefined ||
        String(value).trim() === ''
    ) {
        return null;
    }

    const number = Number(
        String(value)
            .replace(/,/g, '')
            .replace(/%/g, '')
            .trim()
    );

    return Number.isFinite(number) ? number : null;
}


// ==========================================
// FIND EXCEL HEADER ROW
// ==========================================

function findHeaderRow(matrix) {

    const limit = Math.min(matrix.length, 30);

    for (let i = 0; i < limit; i++) {

        const row = matrix[i] || [];

        const values = row.filter(value =>
            String(value ?? '').trim() !== ''
        );

        const names = values.map(normalize);

        if (
            names.includes('itemcode') &&
            names.includes('itemname')
        ) {
            return i;
        }
    }

    return -1;
}


// ==========================================
// DETECT GP COLUMN
// ==========================================

function detectGPColumn(names) {

    return names.find(name =>
        ['gp', 'gppercent', 'gppercentage',
         'grossprofit', 'grossprofitpercent']
            .includes(normalize(name))
    ) || null;
}


// ==========================================
// MATCH REQUIRED COLUMN
// ==========================================

function findMatchingHeader(requiredName) {

    return headers.find(header =>
        normalize(header) === normalize(requiredName)
    ) || null;
}


// ==========================================
// READ WORKSHEET
// ==========================================

function readWorksheet(sheetName) {

    const sheet = workbook.Sheets[sheetName];

    const matrix = XLSX.utils.sheet_to_json(sheet, {
        header: 1,
        defval: '',
        raw: true,
        cellDates: true,
        blankrows: false
    });

    const headerIndex = findHeaderRow(matrix);

    if (headerIndex < 0) {
        throw new Error(
            'Could not find Item.Code and Item.Name headings.'
        );
    }

    const headerRow = matrix[headerIndex] || [];

    const width = Math.max(
        headerRow.length,
        ...matrix.slice(headerIndex + 1).map(row => row.length),
        0
    );

    const seen = new Map();

    headers = Array.from({ length: width }, (_, index) => {

        const name = String(
            headerRow[index] ?? ''
        ).trim() || `Column ${index + 1}`;

        const count = (seen.get(name) || 0) + 1;

        seen.set(name, count);

        return count === 1
            ? name
            : `${name} (${count})`;
    });

    sourceRows = matrix
        .slice(headerIndex + 1)
        .filter(row =>
            row.some(value =>
                value !== '' &&
                value !== null &&
                value !== undefined
            )
        )
        .map(row =>
            headers.map((_, index) => row[index] ?? '')
        );

    gpColumn = detectGPColumn(headers);

    // Select all columns by default.
    selectedColumns = headers.slice();

    $('sortSelect').value = gpColumn ? 'asc' : 'none';

    renderColumnChoices();
    renderPreview();

    $('downloadExcel').disabled = false;
    $('printButton').disabled = false;

    setStatus(
        `Loaded ${currentFileName} | ${headers.length} columns | ${sourceRows.length} rows`
    );
}


// ==========================================
// GET ACTIVE COLUMNS
// ==========================================

function activeColumns() {

    // Keep the selection order.
    return selectedColumns.filter(header =>
        headers.includes(header)
    );
}


// ==========================================
// SORT GP LOW TO HIGH
// ==========================================

function sortedRows() {

    const rows = sourceRows.map((row, index) => ({
        row,
        index
    }));

    const mode = $('sortSelect').value;

    if (!gpColumn || mode === 'none') {
        return rows.map(item => item.row);
    }

    const gpIndex = headers.indexOf(gpColumn);

    const direction = mode === 'desc' ? -1 : 1;

    rows.sort((a, b) => {

        const valueA = toNumber(a.row[gpIndex]);
        const valueB = toNumber(b.row[gpIndex]);

        if (valueA === null && valueB === null) {
            return a.index - b.index;
        }

        if (valueA === null) return 1;
        if (valueB === null) return -1;

        return (
            (valueA - valueB) * direction ||
            a.index - b.index
        );
    });

    return rows.map(item => item.row);
}


// ==========================================
// GP TEXT COLORS
// ==========================================

function gpClass(header, value) {

    if (normalize(header) !== normalize(gpColumn)) {
        return '';
    }

    const number = toNumber(value);

    if (number === null) return '';

    if (number < 5) return 'gp-low';

    if (number < 10) return 'gp-mid';

    return '';
}


// ==========================================
// RENDER COLUMN CHECKBOXES
// ==========================================

function renderColumnChoices() {

    const host = $('columnList');

    host.innerHTML = '';

    headers.forEach(header => {

        const label = document.createElement('label');

        label.className = 'column-item';

        const checkbox = document.createElement('input');

        checkbox.type = 'checkbox';

        checkbox.checked = selectedColumns.includes(header);

        checkbox.addEventListener('change', () => {

            if (checkbox.checked) {

                selectedColumns.push(header);

            } else {

                selectedColumns = selectedColumns.filter(
                    item => item !== header
                );

            }

            renderPreview();
        });

        const text = document.createElement('span');

        text.textContent = header;

        label.append(checkbox, text);

        host.appendChild(label);
    });

    $('selectRequired').disabled = headers.length === 0;
    $('selectAll').disabled = headers.length === 0;
    $('selectNone').disabled = headers.length === 0;
}


// ==========================================
// NEED VALUE BUTTON
// ==========================================

function selectRequiredValues() {

    if (!headers.length) {
        setStatus('Please upload an Excel file first.', true);
        return;
    }

    const matchedColumns = REQUIRED_HEADERS
        .map(name => findMatchingHeader(name))
        .filter(Boolean);

    const missing = REQUIRED_HEADERS.filter(name =>
        !findMatchingHeader(name)
    );

    // Select columns in the exact required order.
    selectedColumns = matchedColumns;

    renderColumnChoices();
    renderPreview();

    if (missing.length) {

        setStatus(
            'Some columns were not found: ' + missing.join(', '),
            true
        );

    } else {

        setStatus(
            'SUCCESS! All 14 required columns selected in the correct order.'
        );
    }
}


// ==========================================
// SELECT ALL
// ==========================================

function selectAllColumns() {

    selectedColumns = headers.slice();

    renderColumnChoices();
    renderPreview();

    setStatus('All columns selected.');
}


// ==========================================
// CLEAR ALL
// ==========================================

function clearAllColumns() {

    selectedColumns = [];

    renderColumnChoices();
    renderPreview();

    setStatus('All columns cleared.');
}


// ==========================================
// PRINT COLUMN WIDTHS
// ==========================================

function applyPrintColumnWidths(table, columns) {

    table.classList.remove('report-14');

    // Apply the special layout only to the 14 required columns.
    if (
        columns.length === REQUIRED_HEADERS.length &&
        columns.every((header, index) =>
            normalize(header) === normalize(REQUIRED_HEADERS[index])
        )
    ) {

        table.classList.add('report-14');

        const widths = [
            9, 22,
            5.75, 5.75, 5.75, 5.75,
            5.75, 5.75, 5.75, 5.75,
            5.75, 5.75, 5.75, 5.75
        ];

        const colgroup = document.createElement('colgroup');

        widths.forEach(width => {

            const col = document.createElement('col');

            col.style.width = width + '%';

            colgroup.appendChild(col);
        });

        table.prepend(colgroup);
    }
}


// ==========================================
// PREVIEW REPORT
// ==========================================

function renderPreview() {

    const columns = activeColumns();

    const rows = sortedRows();

    $('rowCount').textContent =
        `${rows.length} data rows | ${columns.length} selected columns`;

    $('printTitle').textContent =
        $('reportTitle').value.trim() || 'PURCHASE REPORT';

    $('printInfo').textContent =
        `File: ${currentFileName} | Rows: ${rows.length}`;

    if (!columns.length) {

        $('preview').innerHTML =
            '<div class="empty">Select at least one column.</div>';

        return;
    }

    const indexes = columns.map(header =>
        headers.indexOf(header)
    );

    let html = '<table><thead><tr>';

    columns.forEach(header => {

        html += `<th>${escapeHtml(header)}</th>`;

    });

    html += '</tr></thead><tbody>';

    rows.forEach(row => {

        html += '<tr>';

        indexes.forEach((index, columnIndex) => {

            const value = row[index];

            const displayValue = value instanceof Date
                ? value.toLocaleDateString()
                : value;

            const cssClass = gpClass(
                columns[columnIndex],
                value
            );

            html += `
                <td class="${cssClass}">
                    ${escapeHtml(displayValue)}
                </td>
            `;

        });

        html += '</tr>';

    });

    html += '</tbody></table>';

    $('preview').innerHTML = html;

    const table = $('preview').querySelector('table');

    applyPrintColumnWidths(table, columns);

    document.documentElement.style.setProperty(
        '--print-font',
        `${$('fontSize').value}pt`
    );
}


// ==========================================
// PROCESS EXCEL FILE
// ==========================================

async function processFile() {

    const file = $('fileInput').files?.[0];

    if (!file) {

        setStatus('Please choose an Excel file.', true);

        return;
    }

    if (typeof XLSX === 'undefined') {

        setStatus(
            'Excel library not loaded. Check your internet connection.',
            true
        );

        return;
    }

    $('processButton').disabled = true;

    $('downloadExcel').disabled = true;
    $('printButton').disabled = true;

    setStatus(`Reading ${file.name}...`);

    try {

        currentFileName = file.name;

        const buffer = await file.arrayBuffer();

        workbook = XLSX.read(buffer, {
            type: 'array',
            cellDates: true
        });

        if (!workbook.SheetNames.length) {
            throw new Error('No worksheets found.');
        }

        const select = $('sheetSelect');

        select.innerHTML = '';

        workbook.SheetNames.forEach(name => {

            const option = document.createElement('option');

            option.value = name;
            option.textContent = name;

            select.appendChild(option);

        });

        select.disabled = false;

        readWorksheet(workbook.SheetNames[0]);

    } catch (error) {

        console.error(error);

        setStatus('ERROR: ' + error.message, true);

    } finally {

        $('processButton').disabled = false;

    }
}


// ==========================================
// DOWNLOAD CLEAN EXCEL
// ==========================================

function downloadExcel() {

    if (!headers.length) return;

    const columns = activeColumns();

    if (!columns.length) {

        setStatus('Select at least one column.', true);

        return;
    }

    const indexes = columns.map(header =>
        headers.indexOf(header)
    );

    const rows = sortedRows();

    const outputData = [
        columns,
        ...rows.map(row =>
            indexes.map(index => row[index])
        )
    ];

    const sheet = XLSX.utils.aoa_to_sheet(outputData);

    // Column widths.
    sheet['!cols'] = columns.map((header, index) => ({
        wch: index === 1 ? 28 : index === 0 ? 13 : 11
    }));

    // GP text colours in Excel.
    const gpIndex = columns.findIndex(header =>
        normalize(header) === normalize(gpColumn)
    );

    if (gpIndex !== -1) {

        rows.forEach((row, rowIndex) => {

            const gpValue = toNumber(
                row[headers.indexOf(gpColumn)]
            );

            if (gpValue === null) return;

            const address = XLSX.utils.encode_cell({
                r: rowIndex + 1,
                c: gpIndex
            });

            if (!sheet[address]) return;

            let color = '000000';

            if (gpValue < 5) {
                color = 'FF0000';
            } else if (gpValue < 10) {
                color = 'E87500';
            }

            sheet[address].s = {
                font: {
                    bold: true,
                    color: {
                        rgb: color
                    }
                }
            };
        });
    }

    // Create clean workbook.
    const newWorkbook = XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(
        newWorkbook,
        sheet,
        'Purchase Report'
    );

    XLSX.writeFile(
        newWorkbook,
        'Purchase_Report_Clean.xlsx'
    );

    setStatus('Clean Excel downloaded successfully.');
}


// ==========================================
// PRINT / SAVE PDF
// ==========================================

function printReport() {

    if (!activeColumns().length) {

        setStatus('Select columns before printing.', true);

        return;
    }

    window.print();
}


// ==========================================
// EVENT LISTENERS
// ==========================================

// File selection.
$('fileInput').addEventListener('change', () => {

    const file = $('fileInput').files?.[0];

    if (!file) {

        setStatus('No file selected.');

        $('processButton').disabled = true;

        return;
    }

    setStatus(`Selected: ${file.name}`);

    $('processButton').disabled = false;

    processFile();
});


// Process file button.
$('processButton').addEventListener(
    'click',
    processFile
);


// Worksheet selection.
$('sheetSelect').addEventListener('change', () => {

    if (!workbook) return;

    try {

        readWorksheet($('sheetSelect').value);

    } catch (error) {

        setStatus(error.message, true);

    }
});


// NEED VALUE.
$('selectRequired').addEventListener(
    'click',
    selectRequiredValues
);


// SELECT ALL.
$('selectAll').addEventListener(
    'click',
    selectAllColumns
);


// CLEAR ALL.
$('selectNone').addEventListener(
    'click',
    clearAllColumns
);


// GP sorting.
$('sortSelect').addEventListener(
    'change',
    renderPreview
);


// Print title.
$('reportTitle').addEventListener(
    'input',
    renderPreview
);


// Font size.
$('fontSize').addEventListener(
    'change',
    renderPreview
);


// Download Excel.
$('downloadExcel').addEventListener(
    'click',
    downloadExcel
);


// Print report.
$('printButton').addEventListener(
    'click',
    printReport
);
