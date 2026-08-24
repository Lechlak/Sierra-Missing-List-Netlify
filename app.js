// Initial structure for app.js

let table; // Tabulator instance
let originalFileName = "";
let isClaimOrCleanup = false;

document.addEventListener("DOMContentLoaded", () => {
    const fileInput = document.getElementById("file-input");
    const processBtn = document.getElementById("process-btn");
    const exportBtn = document.getElementById("export-btn");
    const statusMsg = document.getElementById("status-message");
    const actionsSection = document.querySelector(".actions-section");

    fileInput.addEventListener("change", (e) => {
        if (e.target.files.length > 0) {
            processBtn.disabled = false;
        } else {
            processBtn.disabled = true;
        }
    });

    processBtn.addEventListener("click", () => {
        const file = fileInput.files[0];
        if (!file) return;

        originalFileName = file.name;
        isClaimOrCleanup = /claim|cleanup/i.test(originalFileName);
        statusMsg.textContent = "Processing file...";
        statusMsg.className = "";
        actionsSection.style.display = "none";
        
        if (table) {
            table.destroy();
        }

        const reader = new FileReader();

        reader.onload = (e) => {
            try {
                let data = [];
                const extension = originalFileName.split('.').pop().toLowerCase();
                
                if (extension === 'csv' || extension === 'txt') {
                    // Use PapaParse
                    const text = e.target.result;
                    const result = Papa.parse(text, {
                        header: true,
                        skipEmptyLines: true,
                    });
                    data = result.data;
                    processData(data);
                } else if (extension === 'xlsx' || extension === 'xls') {
                    // Use SheetJS
                    const dataBuffer = new Uint8Array(e.target.result);
                    const workbook = XLSX.read(dataBuffer, { type: 'array' });
                    const firstSheetName = workbook.SheetNames[0];
                    const worksheet = workbook.Sheets[firstSheetName];
                    data = XLSX.utils.sheet_to_json(worksheet, { defval: "" }); // defval to handle empty cells
                    processData(data);
                } else {
                    throw new Error("Unsupported file format.");
                }
            } catch (err) {
                console.error(err);
                statusMsg.textContent = `Error: ${err.message}`;
                statusMsg.className = "error-message";
            }
        };

        reader.onerror = () => {
            statusMsg.textContent = "Error reading file.";
            statusMsg.className = "error-message";
        };

        if (originalFileName.endsWith('.csv') || originalFileName.endsWith('.txt')) {
            reader.readAsText(file);
        } else {
            reader.readAsArrayBuffer(file);
        }
    });

    const apiKeyInput = document.getElementById("api-key");
    const apiSecretInput = document.getElementById("api-secret");
    const fetchReportsBtn = document.getElementById("fetch-reports-btn");
    const reportSelection = document.getElementById("report-selection");
    const reportDropdown = document.getElementById("report-dropdown");
    const processReportBtn = document.getElementById("process-report-btn");

    let apiToken = "";
    const apiBaseUrl = "https://sandbox.iii.com/iii/sierra-api/v6";

    fetchReportsBtn.addEventListener("click", async () => {
        const apiKey = apiKeyInput.value.trim();
        const apiSecret = apiSecretInput.value.trim();
        if (!apiKey || !apiSecret) {
            statusMsg.textContent = "Please provide both API Key and API Secret.";
            statusMsg.className = "error-message";
            return;
        }

        statusMsg.textContent = "Authenticating...";
        statusMsg.className = "";

        try {
            const authString = btoa(`${apiKey}:${apiSecret}`);
            const tokenResponse = await fetch(`${apiBaseUrl}/token`, {
                method: 'POST',
                headers: {
                    'Authorization': `Basic ${authString}`,
                    'Content-Type': 'application/x-www-form-urlencoded'
                },
                body: 'grant_type=client_credentials'
            });

            if (!tokenResponse.ok) {
                throw new Error(`Authentication failed: ${tokenResponse.status} ${tokenResponse.statusText}`);
            }

            const tokenData = await tokenResponse.json();
            apiToken = tokenData.access_token;

            statusMsg.textContent = "Fetching reports...";

            const reportsResponse = await fetch(`${apiBaseUrl}/titlepaging/reports/`, {
                headers: {
                    'Authorization': `Bearer ${apiToken}`
                }
            });

            if (!reportsResponse.ok) {
                throw new Error(`Failed to fetch reports: ${reportsResponse.status} ${reportsResponse.statusText}`);
            }

            const reportsData = await reportsResponse.json();

            if (reportsData.entries && reportsData.entries.length > 0) {
                reportDropdown.innerHTML = '';
                reportsData.entries.forEach(report => {
                    const option = document.createElement("option");
                    option.value = report.id;
                    option.textContent = `Report ID: ${report.id} - Created: ${new Date(report.createdDate).toLocaleString()}`;
                    reportDropdown.appendChild(option);
                });

                reportSelection.style.display = "block";
                statusMsg.textContent = "Reports fetched successfully.";
            } else {
                statusMsg.textContent = "No paging reports found.";
                reportSelection.style.display = "none";
            }

        } catch (err) {
            console.error(err);
            statusMsg.textContent = `API Error: ${err.message}`;
            statusMsg.className = "error-message";
            reportSelection.style.display = "none";
        }
    });

    processReportBtn.addEventListener("click", async () => {
        const reportId = reportDropdown.value;
        if (!reportId) return;

        statusMsg.textContent = "Fetching report entries...";
        statusMsg.className = "";
        actionsSection.style.display = "none";

        if (table) {
            table.destroy();
        }

        try {
            const reportResponse = await fetch(`${apiBaseUrl}/titlepaging/reports/${reportId}`, {
                headers: {
                    'Authorization': `Bearer ${apiToken}`
                }
            });

            if (!reportResponse.ok) {
                throw new Error(`Failed to fetch report entries: ${reportResponse.status} ${reportResponse.statusText}`);
            }

            const reportData = await reportResponse.json();

            if (!reportData.entries || reportData.entries.length === 0) {
                statusMsg.textContent = "The selected report contains no entries.";
                return;
            }

            const bibIds = new Set();
            const itemIds = new Set();

            reportData.entries.forEach(entry => {
                if (entry.id && entry.id.recordId && entry.id.recordType) {
                    if (entry.id.recordType.toLowerCase() === 'bib' || entry.id.recordType.toLowerCase() === 'b') {
                         bibIds.add(entry.id.recordId);
                    }
                }

                if (entry.availableItems && Array.isArray(entry.availableItems)) {
                    entry.availableItems.forEach(itemId => itemIds.add(itemId));
                }
            });

            const bibIdsArray = Array.from(bibIds);
            const itemIdsArray = Array.from(itemIds);

            originalFileName = `TitlePagingReport-${reportId}.csv`;
            isClaimOrCleanup = false;

            await fetchDetailsAndMapData(bibIdsArray, itemIdsArray);

        } catch(err) {
            console.error(err);
            statusMsg.textContent = `API Error: ${err.message}`;
            statusMsg.className = "error-message";
        }
    });

    exportBtn.addEventListener("click", async () => {
        if (!table) return;
        
        exportBtn.disabled = true;
        statusMsg.textContent = "Generating export files...";
        statusMsg.className = "";
        
        try {
            await exportData();
            statusMsg.textContent = "Export complete!";
            statusMsg.className = "";
        } catch (err) {
            console.error(err);
            statusMsg.textContent = `Export Error: ${err.message}`;
            statusMsg.className = "error-message";
        } finally {
            exportBtn.disabled = false;
        }
    });
});

const locationMap = {
    'aa': 'Main', 'bi': 'Birmingham', 'he': 'Heatherdowns', 'ho': 'Holland',
    'ke': 'Kent', 'kr': 'King Road', 'kt': 'Kent Tatum', 'la': 'Lagrange',
    'lo': 'Locke', 'ma': 'Maumee', 'mo': 'Mott', 'or': 'Oregon',
    'os': 'Outreach Services', 'pp': 'Point Place', 'rc': 'Reynolds Corners',
    'sa': 'Sanger', 'so': 'South', 'sy': 'Sylvania', 'th': 'Toledo Heights',
    'ts': 'Technical Services', 'wa': 'Washington', 'wt': 'West Toledo',
    'wv': 'Waterville'
};

async function styleWorksheet(worksheet, headerText) {
    // Landscape orientation and margins
    worksheet.pageSetup = {
        orientation: 'landscape',
        margins: {
            left: 0.25, right: 0.25,
            top: 0.75, bottom: 0.75,
            header: 0.3, footer: 0.3
        }
    };
    worksheet.headerFooter = {
        oddHeader: `&C${headerText}`,
        oddFooter: '&CPage &P of &N'
    };

    const authorColName = 'Author';
    const titleColName = 'Title';
    const callColName = 'Call';

    const headerRow = worksheet.getRow(1);
    const colNames = [];
    headerRow.eachCell((cell, colNumber) => {
        colNames[colNumber] = cell.value;
    });

    worksheet.columns.forEach((column, index) => {
        const colNumber = index + 1;
        const colNameInFile = colNames[colNumber];
        if (!colNameInFile) return;

        let maxLength = 0;
        column.eachCell({ includeEmpty: true }, (cell) => {
            const val = cell.value ? cell.value.toString() : '';
            if (val.length > maxLength) maxLength = val.length;
            
            // Add borders
            cell.border = {
                top: {style:'thin'},
                left: {style:'thin'},
                bottom: {style:'thin'},
                right: {style:'thin'}
            };

            // Small font for Author/Title data cells
            if (cell.row !== 1 && (colNameInFile === authorColName || colNameInFile === titleColName)) {
                cell.font = { size: 10 };
            }
        });

        let adjustedWidth = maxLength + 2;
        if (colNameInFile === authorColName || colNameInFile === titleColName) {
            adjustedWidth = 28;
        } else if (colNameInFile === callColName) {
            adjustedWidth = 15;
        }
        column.width = adjustedWidth;
    });
}

async function exportData() {
    const data = table.getData(); // Get current state of table, including reorders and edits
    
    // Extract month from original filename
    const filenameWithoutExt = originalFileName.substring(0, originalFileName.lastIndexOf('.'));
    const month = filenameWithoutExt.split('-')[0].trim() || 'Unknown';

    const zip = new JSZip();

    if (isClaimOrCleanup) {
        const workbook = new ExcelJS.Workbook();
        const sheet = workbook.addWorksheet('Sheet1');
        
        if (data.length > 0) {
            sheet.columns = Object.keys(data[0]).map(key => ({ header: key, key: key }));
            sheet.addRows(data);
        }
        
        const outputFilename = `${filenameWithoutExt}.xlsx`;
        await styleWorksheet(sheet, outputFilename);
        
        const buffer = await workbook.xlsx.writeBuffer();
        zip.file(outputFilename, buffer);
    } else {
        // Group by LOC prefix (first 2 chars)
        const grouped = {};
        
        data.forEach(row => {
            let loc = (row['LOC'] || '').toString().trim();
            // Default to 'Unknown' if LOC is missing or empty
            let prefix = loc ? loc.substring(0, 2).toLowerCase() : 'Unknown';
            // Group 'ss' codes with 'aa' as part of the 'Main' library
            if (prefix === 'ss') {
                prefix = 'aa';
            }
            if (!grouped[prefix]) grouped[prefix] = [];
            grouped[prefix].push(row);
        });

        for (const groupName in grouped) {
            const groupData = grouped[groupName];
            const translatedGroupName = locationMap[groupName] || groupName;
            
            if (groupName === 'aa') { // Handle Main variants
                const workbook = new ExcelJS.Workbook();
                const sheets = {
                    'TECH SERVICES FILE': groupData.filter(r => r['LOC'] === 'aaao'),
                    'FACT & FICTION': groupData.filter(r => r['LOC'] === 'aaa' || r['LOC'] === 'aaat' || (r['LOC'] && r['LOC'].startsWith('ss'))),
                    "CHILDREN'S LIBRARY": groupData.filter(r => r['LOC'] && r['LOC'].startsWith('aaj')),
                    'TEEN': groupData.filter(r => r['LOC'] && r['LOC'].startsWith('aat') && r['LOC'] !== 'aaat'), // assuming aaat goes to FACT & FICTION based on memory
                    'MEDIA': groupData.filter(r => r['LOC'] && r['LOC'].startsWith('aav'))
                };

                let hasData = false;
                for (const sheetName in sheets) {
                    const sheetData = sheets[sheetName];
                    if (sheetData.length > 0) {
                        hasData = true;
                        const sheet = workbook.addWorksheet(sheetName);
                        sheet.columns = Object.keys(sheetData[0]).map(key => ({ header: key, key: key }));
                        sheet.addRows(sheetData);
                        await styleWorksheet(sheet, `${sheetName} - ${month}`);
                    }
                }

                if (hasData) {
                    const outputFilename = `Main - ${month}.xlsx`;
                    const buffer = await workbook.xlsx.writeBuffer();
                    zip.file(outputFilename, buffer);
                }
            } else {
                const safeGroupName = translatedGroupName.replace(/[^a-zA-Z0-9 ]/g, "").trim();
                const outputFilename = `${safeGroupName} - ${month}.xlsx`;
                
                const workbook = new ExcelJS.Workbook();
                const sheet = workbook.addWorksheet('Sheet1');
                if (groupData.length > 0) {
                    sheet.columns = Object.keys(groupData[0]).map(key => ({ header: key, key: key }));
                    sheet.addRows(groupData);
                }
                await styleWorksheet(sheet, outputFilename);
                
                const buffer = await workbook.xlsx.writeBuffer();
                zip.file(outputFilename, buffer);
            }
        }
    }

    const zipBuffer = await zip.generateAsync({ type: "blob" });
    const locationName = isClaimOrCleanup ? 'BARCODE' : 'LOC';
    const zipFilename = `${locationName} - ${month}.zip`;
    
    saveAs(zipBuffer, zipFilename);
}

async function fetchDetailsAndMapData(bibIds, itemIds) {
    document.getElementById("status-message").textContent = "Fetching Bib and Item details...";

    try {
        const bibMap = new Map();
        const itemMap = new Map();

        // Fetch Bibs in batches of 50 to avoid long URLs
        for (let i = 0; i < bibIds.length; i += 50) {
            const batch = bibIds.slice(i, i + 50);
            const queryParams = new URLSearchParams({
                id: batch.join(','),
                fields: 'author,title'
            });

            const res = await fetch(`https://sandbox.iii.com/iii/sierra-api/v6/bibs?${queryParams}`, {
                headers: { 'Authorization': `Bearer ${apiToken}` }
            });
            if (res.ok) {
                const data = await res.json();
                if (data.entries) {
                    data.entries.forEach(bib => {
                        bibMap.set(bib.id, bib);
                    });
                }
            }
        }

        // Fetch Items in batches of 50
        for (let i = 0; i < itemIds.length; i += 50) {
            const batch = itemIds.slice(i, i + 50);
            const queryParams = new URLSearchParams({
                id: batch.join(','),
                fields: 'barcode,callNumber,location,createdDate,bibIds'
            });

            const res = await fetch(`https://sandbox.iii.com/iii/sierra-api/v6/items?${queryParams}`, {
                headers: { 'Authorization': `Bearer ${apiToken}` }
            });
            if (res.ok) {
                const data = await res.json();
                if (data.entries) {
                    data.entries.forEach(item => {
                        itemMap.set(item.id, item);
                    });
                }
            }
        }

        const mappedData = [];

        // Loop over items to build the mappedData, matching with their corresponding Bibs
        itemMap.forEach(item => {
            let author = '';
            let title = '';

            if (item.bibIds && item.bibIds.length > 0) {
                const bib = bibMap.get(item.bibIds[0]); // Take the first bib if multiple exist
                if (bib) {
                    author = bib.author || '';
                    title = bib.title || '';
                }
            }

            mappedData.push({
                'Call': item.callNumber || '',
                'Author': author,
                'Title': title,
                'LOC': item.location && item.location.code ? item.location.code : '',
                'BARCODE': item.barcode || '',
                'DATE CREATED': item.createdDate || ''
            });
        });

        if (mappedData.length > 0) {
            processData(mappedData);
        } else {
            document.getElementById("status-message").textContent = "No item details found for this report.";
            document.getElementById("status-message").className = "";
        }

    } catch (err) {
        console.error(err);
        document.getElementById("status-message").textContent = `Error fetching details: ${err.message}`;
        document.getElementById("status-message").className = "error-message";
    }
}

function processData(rawData) {
    // Standardize column names
    const renamedData = rawData.map(row => {
        const newRow = {};
        for (let key in row) {
            let newKey = key.trim();
            if (newKey === 'CALL #(ITEM)') newKey = 'Call';
            else if (newKey === 'AUTHOR') newKey = 'Author';
            else if (newKey === '245|a' || newKey === 'TITLE') newKey = 'Title';
            else if (newKey === 'LOCATION') newKey = 'LOC';
            else if (newKey === 'CREATED(ITEM)') newKey = 'DATE CREATED';
            
            newRow[newKey] = row[key];
        }
        return newRow;
    });

    // Clean data: retain I TYPE, DATE CREATED, pad BARCODE, strip LOC
    const processedData = renamedData.map(row => {
        if (row['BARCODE'] !== undefined && row['BARCODE'] !== null) {
            let barcodeStr = String(row['BARCODE']).trim();
            // Pad if strictly numerical
            if (/^\d+$/.test(barcodeStr) && barcodeStr.length < 10) {
                barcodeStr = barcodeStr.padStart(10, '0');
            }
            row['BARCODE'] = barcodeStr;
        }

        if (row['LOC'] !== undefined && row['LOC'] !== null) {
            row['LOC'] = String(row['LOC']).trim();
        }

        return row;
    });

    // Determine sorting
    const sortedData = applySortLogic(processedData);

    renderTable(sortedData);
}

function getSortKeys(row) {
    const call = String(row['Call'] || '').trim();
    const author = String(row['Author'] || '').trim();
    const title = String(row['Title'] || '').trim();
    const loc = String(row['LOC'] || '').trim();
    
    let sortGroup = 99;
    let sortKey1 = call;
    let sortKey2 = author;
    
    const callLower = call.toLowerCase();
    
    if (callLower === 'fiction' || callLower.startsWith('fiction ')) {
        sortGroup = 1;
        sortKey1 = author;
        sortKey2 = title;
    } else if (call && (call[0] >= '0' && call[0] <= '9' || call.startsWith('92'))) {
        sortGroup = 2;
        sortKey1 = call;
        sortKey2 = author;
    } else if (callLower.startsWith('je') || callLower.startsWith('fje') || callLower.startsWith('j e')) {
        sortGroup = 3;
        sortKey1 = author;
        sortKey2 = title;
    } else if (callLower === 'jf' || callLower === 'fjf') {
        sortGroup = 4;
        sortKey1 = author;
        sortKey2 = title;
    } else if (callLower.includes('reader') || callLower.startsWith('jreader')) {
        sortGroup = 5;
        sortKey1 = author;
        sortKey2 = title;
    } else if (callLower.startsWith('j') && callLower.length > 1 && callLower[1] >= '0' && callLower[1] <= '9') {
        sortGroup = 6;
        sortKey1 = call;
        sortKey2 = author;
    } else if (callLower.includes('series')) {
        sortGroup = 7;
        sortKey1 = title;
        sortKey2 = author;
    } else if (loc.startsWith('aat') || callLower.includes('teen')) {
        sortGroup = 8;
        sortKey1 = author;
        sortKey2 = title;
    } else if (callLower.includes('graphic') || callLower.split(' ').includes('gn')) {
        sortGroup = 9;
        sortKey1 = title;
        sortKey2 = author;
    } else if (callLower.startsWith('dvd')) {
        sortGroup = 10;
        sortKey1 = title;
        sortKey2 = author;
    } else if (callLower.startsWith('cd') || ['jazz', 'blues', 'country', 'pop/rock', 'international', 'new age', 'shows', 'soundtrack', 'classical'].includes(callLower)) {
        sortGroup = 11;
        sortKey1 = author;
        sortKey2 = title;
    } else if (['science fiction', 'mystery', 'urban', 'western', 'romance', 'fantasy'].includes(callLower)) {
        sortGroup = 12;
        sortKey1 = call;
        sortKey2 = author;
    }
    
    return { sortGroup, sortKey1, sortKey2, title };
}

function applySortLogic(data) {
    // Add sort keys
    let enhancedData = data.map(row => {
        const keys = getSortKeys(row);
        return {
            ...row,
            _sortGroup: keys.sortGroup,
            _sortKey1: keys.sortKey1,
            _sortKey2: keys.sortKey2,
            _titleKey: keys.title
        };
    });

    const isAA = (loc) => typeof loc === 'string' && loc.startsWith('aa');

    let aaData = enhancedData.filter(row => isAA(row['LOC']));
    let otherData = enhancedData.filter(row => !isAA(row['LOC']));

    // Sort function
    const sortFn = (a, b, includeLoc) => {
        if (includeLoc) {
            const locA = (a['LOC'] || '').toLowerCase();
            const locB = (b['LOC'] || '').toLowerCase();
            if (locA < locB) return -1;
            if (locA > locB) return 1;
        }

        if (a._sortGroup !== b._sortGroup) return a._sortGroup - b._sortGroup;
        
        const k1A = (a._sortKey1 || '').toLowerCase();
        const k1B = (b._sortKey1 || '').toLowerCase();
        if (k1A < k1B) return -1;
        if (k1A > k1B) return 1;

        const k2A = (a._sortKey2 || '').toLowerCase();
        const k2B = (b._sortKey2 || '').toLowerCase();
        if (k2A < k2B) return -1;
        if (k2A > k2B) return 1;

        const tA = (a._titleKey || '').toLowerCase();
        const tB = (b._titleKey || '').toLowerCase();
        if (tA < tB) return -1;
        if (tA > tB) return 1;

        return 0;
    };

    aaData.sort((a, b) => sortFn(a, b, true));
    otherData.sort((a, b) => sortFn(a, b, false));

    const finalData = [...aaData, ...otherData];
    
    // Remove temporary sort keys
    finalData.forEach(row => {
        delete row._sortGroup;
        delete row._sortKey1;
        delete row._sortKey2;
        delete row._titleKey;
    });

    return finalData;
}

function renderTable(data) {
    if (data.length === 0) {
        document.getElementById("status-message").textContent = "No data found.";
        return;
    }

    // Generate columns based on the first row
    const columns = Object.keys(data[0]).map(key => ({
        title: key,
        field: key,
        editor: "input",
        headerFilter: "input",
    }));

    // Prepend a row handle column for dragging
    columns.unshift({
        rowHandle: true,
        formatter: "handle",
        headerSort: false,
        frozen: true,
        width: 30,
        minWidth: 30
    });

    table = new Tabulator("#data-table", {
        data: data,
        columns: columns,
        layout: "fitData",
        movableRows: true, // Allow user to drag and drop rows to reorder
        height: "500px",
        pagination: "local",
        paginationSize: 50,
    });

    table.on("tableBuilt", () => {
        document.getElementById("status-message").textContent = "Data loaded. You can modify cells or reorder rows.";
        document.querySelector(".actions-section").style.display = "block";
    });
}
