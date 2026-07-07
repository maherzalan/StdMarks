let allFiles = [];
let selectedColumns = [];
let splitColumns = [];
let columnWidths = {};
let allStudents = [];
let dataTable;

const today = new Date().toISOString().split('T')[0];

const REGION_COLUMN_NAMES = ['المنطقة التعليمية', 'المنطقة', 'منطقة'];
const REGION_KEYWORDS = ['منطقة', 'region'];
const STAGE_COLUMN_NAMES = [
    'مرحلة طالب',
    'مرحلة الطالب',
    'مرحلة',
    'المرحلة',
    'المرحلة الدراسية',
    'CycleName',
    'StudentStage',
    'Stage'
];
const STAGE_KEYWORDS = ['مرحلة', 'مرح', 'stage', 'cycle', 'مستوى', 'level'];

function loadColumns() {
    const fileInput = document.getElementById('fileInput');
    const columnSelector = document.getElementById('columnSelector');
    const columnList = document.getElementById('columnList');
    const splitColumnList = document.getElementById('splitColumnList');
    const searchSection = document.getElementById('searchSection');

    if (!fileInput.files[0]) {
        alert('اختر ملف Excel أولاً');
        return;
    }

    columnList.innerHTML = '';
    splitColumnList.innerHTML = '';

    const reader = new FileReader();
    reader.readAsArrayBuffer(fileInput.files[0]);

    reader.onload = function (e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        allStudents = XLSX.utils.sheet_to_json(sheet, { defval: '' });
        searchSection.style.display = 'block';

        const range = XLSX.utils.decode_range(sheet['!ref']);
        const columns = [];
        for (let C = range.s.c; C <= range.e.c; ++C) {
            const cellAddress = XLSX.utils.encode_cell({ r: range.s.r, c: C });
            const cell = sheet[cellAddress];
            columns.push(cell ? String(cell.v).trim() : `Column ${C + 1}`);
        }

        columnSelector.style.display = 'block';
        populateRandomSampleControls(columns);

        columns.forEach((column, index) => {
            const li = document.createElement('li');
            li.setAttribute('data-column', column);

            const checkbox = document.createElement('input');
            checkbox.type = 'checkbox';
            checkbox.checked = true;
            checkbox.addEventListener('change', () => {
                updateSelectedColumns();
            });

            const label = document.createElement('span');
            label.textContent = column || `Column ${index + 1}`;

            const widthInput = document.createElement('input');
            widthInput.type = 'number';
            widthInput.placeholder = 'العرض';
            widthInput.value = 15;
            widthInput.addEventListener('input', (e) => {
                columnWidths[column] = e.target.value;
            });

            li.appendChild(checkbox);
            li.appendChild(label);
            li.appendChild(widthInput);
            columnList.appendChild(li);

            const splitLi = document.createElement('li');
            splitLi.setAttribute('data-column', column);

            const splitCheckbox = document.createElement('input');
            splitCheckbox.type = 'checkbox';
            splitCheckbox.addEventListener('change', () => {
                updateSplitColumns();
            });

            const splitLabel = document.createElement('span');
            splitLabel.textContent = column || `Column ${index + 1}`;

            const splitTypeSelect = document.createElement('select');
            splitTypeSelect.innerHTML = `
                <option value="folder">مجلد</option>
                <option value="file">ملف Excel</option>
                <option value="sheet">ورقة داخل ملف</option>
            `;
            splitLi.appendChild(splitCheckbox);
            splitLi.appendChild(splitLabel);
            splitLi.appendChild(splitTypeSelect);
            splitColumnList.appendChild(splitLi);
        });

        Sortable.create(columnList, {
            animation: 150,
            onEnd: () => {
                updateSelectedColumns();
            }
        });

        Sortable.create(splitColumnList, {
            animation: 150,
            onEnd: () => {
                updateSplitColumns();
            }
        });

        updateSelectedColumns();
        updateSplitColumns();
    };
}

function searchStudent() {
    const searchTerm = document.getElementById('searchInput').value.trim().toLowerCase();
    const searchSection = document.getElementById('searchSection');

    if (!searchTerm) {
        alert('⚠️ الرجاء إدخال مصطلح البحث.');
        return;
    }

    updateSelectedColumns();

    if (dataTable) {
        dataTable.destroy(true);
        dataTable = null;
    }

    const oldWrapper = document.getElementById('searchResults_wrapper');
    if (oldWrapper) {
        oldWrapper.remove();
    }

    const oldTable = document.getElementById('searchResults');
    if (oldTable) {
        oldTable.remove();
    }

    const newTable = document.createElement('table');
    newTable.id = 'searchResults';
    newTable.className = 'display';
    newTable.style.width = '100%';

    const thead = document.createElement('thead');
    const tbody = document.createElement('tbody');

    const headerRow = document.createElement('tr');
    selectedColumns.forEach(column => {
        const th = document.createElement('th');
        th.textContent = column;
        headerRow.appendChild(th);
    });
    thead.appendChild(headerRow);

    const filteredStudents = allStudents.filter(student => {
        const searchTerms = searchTerm.split(/\s+/);
        return searchTerms.every(term => {
            return selectedColumns.some(column => {
                const value = student[column] ? student[column].toString().toLowerCase() : '';
                return value.includes(term);
            });
        });
    });

    if (filteredStudents.length === 0) {
        const row = document.createElement('tr');
        const cell = document.createElement('td');
        cell.setAttribute('colspan', selectedColumns.length);
        cell.style.textAlign = 'center';
        cell.textContent = 'لا توجد نتائج';
        row.appendChild(cell);
        tbody.appendChild(row);
    } else {
        filteredStudents.forEach(student => {
            const row = document.createElement('tr');
            selectedColumns.forEach(column => {
                const td = document.createElement('td');
                td.textContent = student[column] || '';
                row.appendChild(td);
            });
            tbody.appendChild(row);
        });
    }

    newTable.appendChild(thead);
    newTable.appendChild(tbody);
    searchSection.appendChild(newTable);

    dataTable = $(newTable).DataTable({
        dom: 'Bfrtip',
        buttons: [
            {
                extend: 'excel',
                text: 'تنزيل النتائج كملف Excel',
                className: 'btn btn-primary',
                title: 'نتائج البحث',
                exportOptions: {
                    columns: ':visible'
                }
            }
        ],
        language: {
            url: '//cdn.datatables.net/plug-ins/1.13.6/i18n/ar.json'
        },
        order: [],
        columnDefs: [
            { orderable: true, targets: '_all' }
        ]
    });
}

function updateSelectedColumns() {
    const columnList = document.getElementById('columnList');
    selectedColumns = Array.from(columnList.children)
        .filter(li => li.querySelector('input[type="checkbox"]').checked)
        .map(li => li.getAttribute('data-column'));
}

function updateSplitColumns() {
    const splitColumnList = document.getElementById('splitColumnList');
    splitColumns = Array.from(splitColumnList.children)
        .filter(li => li.querySelector('input[type="checkbox"]').checked)
        .map(li => ({
            column: li.getAttribute('data-column'),
            type: li.querySelector('select').value
        }));
}

function pickRandomItems(items, count) {
    const shuffled = [...items];
    for (let i = shuffled.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [shuffled[i], shuffled[j]] = [shuffled[j], shuffled[i]];
    }
    return shuffled.slice(0, Math.min(count, shuffled.length));
}

function getRowValue(row, keys, fallback) {
    for (const key of keys) {
        const value = row[key];
        if (value !== undefined && value !== null && String(value).trim() !== '') {
            return String(value).trim();
        }
    }
    return fallback;
}

function findColumnFromList(columns, preferredNames, keywords) {
    for (const name of preferredNames) {
        const exact = columns.find(column => column === name);
        if (exact) {
            return exact;
        }
    }

    for (const name of preferredNames) {
        const partial = columns.find(column => column.includes(name) || name.includes(column));
        if (partial) {
            return partial;
        }
    }

    const lowerKeywords = keywords.map(keyword => keyword.toLowerCase());
    return columns.find(column => {
        const lowerColumn = column.toLowerCase();
        return lowerKeywords.some(keyword => lowerColumn.includes(keyword));
    }) || null;
}

function populateRandomSampleControls(columns) {
    const controls = document.getElementById('randomSampleControls');
    const regionSelect = document.getElementById('randomSampleRegionColumn');
    const stageSelect = document.getElementById('randomSampleStageColumn');

    regionSelect.innerHTML = '';
    stageSelect.innerHTML = '';

    columns.forEach(column => {
        const regionOption = document.createElement('option');
        regionOption.value = column;
        regionOption.textContent = column;
        regionSelect.appendChild(regionOption);

        const stageOption = document.createElement('option');
        stageOption.value = column;
        stageOption.textContent = column;
        stageSelect.appendChild(stageOption);
    });

    const detectedRegion = findColumnFromList(columns, REGION_COLUMN_NAMES, REGION_KEYWORDS);
    const detectedStage = findColumnFromList(columns, STAGE_COLUMN_NAMES, STAGE_KEYWORDS);

    if (detectedRegion) {
        regionSelect.value = detectedRegion;
    }

    if (detectedStage) {
        stageSelect.value = detectedStage;
    }

    controls.style.display = 'block';
}

function normalizeRows(rows) {
    return rows.map(row => {
        const normalized = {};
        Object.entries(row).forEach(([key, value]) => {
            normalized[String(key).trim()] = value;
        });
        return normalized;
    });
}

function filterRowBySelectedColumns(row) {
    const filteredRow = {};
    selectedColumns.forEach(column => {
        filteredRow[column] = row[column] ?? '';
    });
    return filteredRow;
}

function applyColumnWidths(sheet) {
    sheet['!cols'] = selectedColumns.map(column => ({
        wch: columnWidths[column] || 15
    }));
}

function processFile2() {
    const fileInput = document.getElementById('fileInput');
    const downloadLinksDiv = document.getElementById('downloadLinks');
    const downloadAllButton = document.getElementById('downloadAllButton');
    downloadLinksDiv.innerHTML = '⏳ جارٍ إنشاء الروابط...';
    downloadAllButton.style.display = 'none';

    updateSelectedColumns();

    if (selectedColumns.length === 0) {
        alert('⚠️ الرجاء تحديد الأعمدة المراد تصديرها.');
        return;
    }

    const reader = new FileReader();
    reader.readAsArrayBuffer(fileInput.files[0]);

    reader.onload = function (e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet);

        const regions = {};
        rows.forEach(row => {
            const region = row['المنطقة التعليمية'] || 'غير محددة';
            const school = row['المدرسة'] || 'مدرسة غير معروفة';
            const grade = row['الصف'] || 'غير محدد';
            const section = row['الشعبة'] || 'غير محدد';

            if (!regions[region]) regions[region] = {};
            if (!regions[region][school]) regions[region][school] = {};
            if (!regions[region][school][grade]) regions[region][school][grade] = {};
            if (!regions[region][school][grade][section]) regions[region][school][grade][section] = [];

            regions[region][school][grade][section].push(filterRowBySelectedColumns(row));
        });

        downloadLinksDiv.innerHTML = '';
        allFiles = [];

        const zip = new JSZip();

        for (const region in regions) {
            const regionFolder = zip.folder(region.replace(/[\\/:*?\[\]]/g, '_'));

            for (const school in regions[region]) {
                const schoolWorkbook = XLSX.utils.book_new();

                schoolWorkbook.Props = {
                    Title: `تقرير ${school}`,
                    Author: 'Mr. Maher Zalan',
                    Company: 'مدرسة ' + school,
                    CreatedDate: new Date(),
                    Comments: 'تم إنشاء هذا الملف بواسطة Mr. Maher Zalan. حقوق النشر محفوظة.'
                };

                for (const grade in regions[region][school]) {
                    for (const section in regions[region][school][grade]) {
                        const sheetName = `${grade}_${section}`;
                        const sheetData = regions[region][school][grade][section];
                        const outputSheet = XLSX.utils.json_to_sheet(sheetData, {
                            header: selectedColumns,
                            skipHeader: false
                        });

                        applyColumnWidths(outputSheet);
                        XLSX.utils.book_append_sheet(schoolWorkbook, outputSheet, sheetName);
                    }
                }

                const fileName = `${school.replace(/[\\/:*?\[\]]/g, '_')}.xlsx`;
                const arrayBuffer = XLSX.write(schoolWorkbook, { bookType: 'xlsx', type: 'array' });
                regionFolder.file(fileName, arrayBuffer);
            }
        }

        zip.generateAsync({ type: 'blob' })
            .then(content => {
                const url = URL.createObjectURL(content);
                const link = document.createElement('a');
                link.href = url;
                link.download = `الملفات_المصنفة_${today}.zip`;
                link.textContent = 'تنزيل الأرشيف الكامل';
                link.classList.add('download-link');
                downloadLinksDiv.appendChild(link);
                downloadAllButton.style.display = 'inline-block';
            });
    };
}

function processFile1() {
    const fileInput = document.getElementById('fileInput');
    const downloadLinksDiv = document.getElementById('downloadLinks');
    const downloadAllButton = document.getElementById('downloadAllButton');
    downloadLinksDiv.innerHTML = '⏳ جارٍ إنشاء الروابط...';
    downloadAllButton.style.display = 'none';

    updateSelectedColumns();

    if (selectedColumns.length === 0) {
        alert('⚠️ الرجاء تحديد الأعمدة المراد تصديرها.');
        return;
    }

    const reader = new FileReader();
    reader.readAsArrayBuffer(fileInput.files[0]);

    reader.onload = function (e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });

        const groupedData = {};
        rows.forEach(row => {
            const region = row['المنطقة التعليمية'] || 'غير محددة';
            const grade = row['الصف'] || 'غير محدد';

            if (!groupedData[region]) groupedData[region] = {};
            if (!groupedData[region][grade]) groupedData[region][grade] = [];

            groupedData[region][grade].push(filterRowBySelectedColumns(row));
        });

        const zip = new JSZip();
        Object.entries(groupedData).forEach(([region, grades]) => {
            const outputWorkbook = XLSX.utils.book_new();
            Object.entries(grades).forEach(([grade, gradeRows]) => {
                const outputSheet = XLSX.utils.json_to_sheet(gradeRows, { header: selectedColumns });
                applyColumnWidths(outputSheet);
                XLSX.utils.book_append_sheet(outputWorkbook, outputSheet, grade);
            });
            const arrayBuffer = XLSX.write(outputWorkbook, { bookType: 'xlsx', type: 'array' });
            zip.file(`${region}.xlsx`, arrayBuffer);
        });

        downloadLinksDiv.innerHTML = '';
        zip.generateAsync({ type: 'blob' }).then(content => {
            const url = URL.createObjectURL(content);
            const link = document.createElement('a');
            link.href = url;
            link.download = `التقسيم_حسب_المنطقة_${today}.zip`;
            link.textContent = 'تنزيل الأرشيف الكامل';
            link.classList.add('download-link');
            downloadLinksDiv.appendChild(link);
            downloadAllButton.style.display = 'inline-block';
        });
    };
}

function processFile3() {
    const fileInput = document.getElementById('fileInput');
    const downloadLinksDiv = document.getElementById('downloadLinks');
    const downloadAllButton = document.getElementById('downloadAllButton');
    downloadLinksDiv.innerHTML = '⏳ جارٍ إنشاء الروابط...';
    downloadAllButton.style.display = 'none';

    updateSelectedColumns();

    if (selectedColumns.length === 0) {
        alert('⚠️ الرجاء تحديد الأعمدة المراد تصديرها.');
        return;
    }

    const reader = new FileReader();
    reader.readAsArrayBuffer(fileInput.files[0]);

    reader.onload = function (e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });

        const groupedData = {};
        rows.forEach(row => {
            const region = row['deliveredToRep'] || 'غير محددة';
            const grade = row['CycleName'] || 'غير محدد';

            if (!groupedData[region]) groupedData[region] = {};
            if (!groupedData[region][grade]) groupedData[region][grade] = [];

            groupedData[region][grade].push(filterRowBySelectedColumns(row));
        });

        const zip = new JSZip();
        Object.entries(groupedData).forEach(([region, grades]) => {
            const outputWorkbook = XLSX.utils.book_new();
            Object.entries(grades).forEach(([grade, gradeRows]) => {
                const outputSheet = XLSX.utils.json_to_sheet(gradeRows, { header: selectedColumns });
                applyColumnWidths(outputSheet);
                XLSX.utils.book_append_sheet(outputWorkbook, outputSheet, grade);
            });
            const arrayBuffer = XLSX.write(outputWorkbook, { bookType: 'xlsx', type: 'array' });
            zip.file(`${region}_${today}.xlsx`, arrayBuffer);
        });

        downloadLinksDiv.innerHTML = '';
        zip.generateAsync({ type: 'blob' }).then(content => {
            const url = URL.createObjectURL(content);
            const link = document.createElement('a');
            link.href = url;
            link.download = `التقسيم_حسب_مركز_التوزيع_${today}.zip`;
            link.textContent = 'تنزيل الأرشيف الكامل';
            link.classList.add('download-link');
            downloadLinksDiv.appendChild(link);
            downloadAllButton.style.display = 'inline-block';
        });
    };
}

function processFile() {
    const fileInput = document.getElementById('fileInput');
    const downloadLinksDiv = document.getElementById('downloadLinks');
    const downloadAllButton = document.getElementById('downloadAllButton');
    downloadLinksDiv.innerHTML = '⏳ جارٍ إنشاء الروابط...';
    downloadAllButton.style.display = 'none';

    updateSelectedColumns();
    updateSplitColumns();

    if (selectedColumns.length === 0) {
        alert('⚠️ الرجاء تحديد الأعمدة المراد تصديرها.');
        return;
    }

    if (splitColumns.length === 0) {
        alert('⚠️ الرجاء تحديد الأعمدة التي سيتم التقسيم بناءً عليها.');
        return;
    }

    const reader = new FileReader();
    reader.readAsArrayBuffer(fileInput.files[0]);

    reader.onload = function (e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });

        const sanitizeName = (name) => name.replace(/[\\/:*?"<>|]/g, '').replace(/\s+/g, ' ').trim();

        const groupedData = {};
        rows.forEach(row => {
            let currentLevel = groupedData;
            splitColumns.forEach(({ column }) => {
                const value = sanitizeName(row[column] || 'غير محدد');
                if (!currentLevel[value]) {
                    currentLevel[value] = {};
                }
                currentLevel = currentLevel[value];
            });

            if (!currentLevel.rows) {
                currentLevel.rows = [];
            }
            currentLevel.rows.push(filterRowBySelectedColumns(row));
        });

        const zip = new JSZip();

        const processGroup = (group, path, depth = 0) => {
            for (const key in group) {
                if (key === 'rows') {
                    if (group.rows.length > 0) {
                        const outputWorkbook = XLSX.utils.book_new();
                        const outputSheet = XLSX.utils.json_to_sheet(group.rows, {
                            header: selectedColumns,
                            skipHeader: false
                        });

                        applyColumnWidths(outputSheet);
                        XLSX.utils.book_append_sheet(outputWorkbook, outputSheet, 'Data');
                        const arrayBuffer = XLSX.write(outputWorkbook, { bookType: 'xlsx', type: 'array' });
                        const fileName = `${path.join('_')}.xlsx`;
                        zip.file(fileName, arrayBuffer);
                    }
                } else {
                    const { type } = splitColumns[depth];
                    if (type === 'folder') {
                        processGroup(group[key], [], depth + 1);
                    } else if (type === 'file') {
                        processGroup(group[key], [...path, key], depth + 1);
                    } else if (type === 'sheet') {
                        const outputWorkbook = XLSX.utils.book_new();
                        let hasSheets = false;

                        for (const subKey in group[key]) {
                            if (subKey !== 'rows' && group[key][subKey].rows.length > 0) {
                                const outputSheet = XLSX.utils.json_to_sheet(group[key][subKey].rows, {
                                    header: selectedColumns,
                                    skipHeader: false
                                });

                                applyColumnWidths(outputSheet);
                                XLSX.utils.book_append_sheet(outputWorkbook, outputSheet, subKey);
                                hasSheets = true;
                            }
                        }

                        if (hasSheets) {
                            const arrayBuffer = XLSX.write(outputWorkbook, { bookType: 'xlsx', type: 'array' });
                            const fileName = `${path.join('_')}.xlsx`;
                            zip.file(fileName, arrayBuffer);
                        }
                    }
                }
            }
        };

        processGroup(groupedData, []);

        downloadLinksDiv.innerHTML = '';
        zip.generateAsync({ type: 'blob' })
            .then(content => {
                const url = URL.createObjectURL(content);
                const link = document.createElement('a');
                link.href = url;
                link.download = `الملفات_المصنفة_${today}.zip`;
                link.textContent = 'تنزيل الأرشيف الكامل';
                link.classList.add('download-link');
                downloadLinksDiv.appendChild(link);
                downloadAllButton.style.display = 'inline-block';
            });
    };
}

function downloadAll() {
    const zip = new JSZip();

    allFiles.forEach(file => {
        zip.file(file.fileName, file.blob);
    });

    zip.generateAsync({ type: 'blob' })
        .then(content => {
            saveAs(content, `الملفات_المصنفة_${today}.zip`);
        });
}

function processRandomSampleFile() {
    const fileInput = document.getElementById('fileInput');
    const downloadLinksDiv = document.getElementById('downloadLinks');
    const downloadAllButton = document.getElementById('downloadAllButton');

    updateSelectedColumns();

    if (selectedColumns.length === 0) {
        alert('⚠️ الرجاء تحديد الأعمدة المراد تصديرها.');
        return;
    }

    if (!fileInput.files[0]) {
        alert('⚠️ الرجاء تحميل ملف Excel أولاً.');
        return;
    }

    const sampleCount = parseInt(document.getElementById('randomSampleCount').value, 10) || 1;
    if (sampleCount < 1) {
        alert('⚠️ عدد الطلاب يجب أن يكون 1 على الأقل.');
        return;
    }

    downloadLinksDiv.innerHTML = '⏳ جارٍ إنشاء العينة العشوائية...';
    downloadAllButton.style.display = 'none';

    const reader = new FileReader();
    reader.readAsArrayBuffer(fileInput.files[0]);

    reader.onload = function (e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const rows = normalizeRows(XLSX.utils.sheet_to_json(sheet, { defval: '' }));

        const regionColumn = document.getElementById('randomSampleRegionColumn').value;
        const stageColumn = document.getElementById('randomSampleStageColumn').value;

        if (!regionColumn) {
            downloadLinksDiv.innerHTML = '';
            alert('⚠️ الرجاء اختيار عمود المنطقة التعليمية.');
            return;
        }

        if (!stageColumn) {
            downloadLinksDiv.innerHTML = '';
            alert('⚠️ الرجاء اختيار عمود المرحلة من القائمة.');
            return;
        }

        const regions = {};
        rows.forEach(row => {
            const region = getRowValue(row, [regionColumn], 'غير محددة');
            const stage = getRowValue(row, [stageColumn], 'غير محددة');

            if (!regions[region]) {
                regions[region] = {};
            }
            if (!regions[region][stage]) {
                regions[region][stage] = [];
            }
            regions[region][stage].push(row);
        });

        const sampledRows = [];
        let shortGroups = 0;

        Object.keys(regions).sort().forEach(region => {
            Object.keys(regions[region]).sort().forEach(stage => {
                const groupRows = regions[region][stage];

                if (groupRows.length < sampleCount) {
                    shortGroups++;
                }

                pickRandomItems(groupRows, sampleCount).forEach(row => {
                    sampledRows.push(filterRowBySelectedColumns(row));
                });
            });
        });

        if (shortGroups > 0) {
            alert(`⚠️ ${shortGroups} مجموعة تحتوي على عدد طلاب أقل من ${sampleCount}، تم اختيار جميع الطلاب المتاحين فيها.`);
        }

        if (sampledRows.length === 0) {
            downloadLinksDiv.innerHTML = '';
            alert('⚠️ لا توجد بيانات للعينة.');
            return;
        }

        const outputWorkbook = XLSX.utils.book_new();
        const outputSheet = XLSX.utils.json_to_sheet(sampledRows, {
            header: selectedColumns,
            skipHeader: false
        });
        applyColumnWidths(outputSheet);
        XLSX.utils.book_append_sheet(outputWorkbook, outputSheet, 'عينة عشوائية');

        const arrayBuffer = XLSX.write(outputWorkbook, { bookType: 'xlsx', type: 'array' });
        const blob = new Blob([arrayBuffer], { type: 'application/octet-stream' });
        const url = URL.createObjectURL(blob);

        downloadLinksDiv.innerHTML = '';
        const link = document.createElement('a');
        link.href = url;
        link.download = `عينة_عشوائية_${sampleCount}_من_كل_مرحلة_${today}.xlsx`;
        link.textContent = `تنزيل العينة العشوائية (${sampledRows.length} سجل - ${sampleCount} طالب من كل مرحلة في ${Object.keys(regions).length} منطقة)`;
        link.classList.add('download-link');
        downloadLinksDiv.appendChild(link);
    };
}
