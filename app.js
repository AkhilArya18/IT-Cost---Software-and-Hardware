/**
 * IT Cost Tracker Dashboard - Enterprise Logic
 * Developed for professional organizational spend tracking.
 */

// Global state
let hardwareData = [];
let softwareData = [];
let chartInstances = {};

// Initialize application
document.addEventListener('DOMContentLoaded', () => {
    loadDataFromStorage();
    initUploadListener();
    renderAll();
});

// --- DATA PERSISTENCE ---

function loadDataFromStorage() {
    const storedHw = localStorage.getItem('aqr_hw_data');
    const storedSw = localStorage.getItem('aqr_sw_data');
    
    if (storedHw && storedSw) {
        hardwareData = JSON.parse(storedHw);
        softwareData = JSON.parse(storedSw);
    }
}

function saveDataToStorage() {
    localStorage.setItem('aqr_hw_data', JSON.stringify(hardwareData));
    localStorage.setItem('aqr_sw_data', JSON.stringify(softwareData));
}

function clearStoredData() {
    if (confirm('Are you sure you want to clear all imported data? This action cannot be undone.')) {
        localStorage.removeItem('aqr_hw_data');
        localStorage.removeItem('aqr_sw_data');
        hardwareData = [];
        softwareData = [];
        renderAll();
    }
}

// --- EXCEL IMPORT LOGIC ---

function initUploadListener() {
    const uploader = document.getElementById('excel-upload');
    uploader.addEventListener('change', handleFileUpload);
}

function handleFileUpload(e) {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = function(event) {
        const data = new Uint8Array(event.target.result);
        const workbook = XLSX.read(data, { type: 'array', cellDates: true });
        
        processWorkbook(workbook);
    };
    reader.readAsArrayBuffer(file);
}

function processWorkbook(wb) {
    try {
        // 1. Process Hardware Register (Data starts at Row 2 - index 1)
        const hwSheetName = wb.SheetNames.find(s => s.toLowerCase().includes('hardware'));
        if (hwSheetName) {
            const hwSheet = wb.Sheets[hwSheetName];
            const rawHw = XLSX.utils.sheet_to_json(hwSheet, { header: 1 });
            
            // Extract headers from Row 2 and data from Row 3 onwards
            const headers = rawHw[1]; 
            hardwareData = rawHw.slice(2)
                .map(row => {
                    const obj = {};
                    headers.forEach((h, i) => { if(h) obj[h] = row[i]; });
                    return obj;
                })
                .filter(item => (item['Asset ID'] || item['Category'] || item['Brand / Model'])); // More robust filter
        }

        // 2. Process Software Register (Data starts at Row 4 - index 3)
        const swSheetName = wb.SheetNames.find(s => s.toLowerCase().includes('software'));
        if (swSheetName) {
            const swSheet = wb.Sheets[swSheetName];
            const rawSw = XLSX.utils.sheet_to_json(swSheet, { header: 1 });
            
            const headers = rawSw[3];
            softwareData = rawSw.slice(4)
                .map(row => {
                    const obj = {};
                    headers.forEach((h, i) => { if(h) obj[h] = row[i]; });
                    return obj;
                })
                .filter(item => (item['Tool Name'] && String(item['Tool Name']).trim() !== '')); // Essential Software identifier
        }

        if (hardwareData.length === 0 && softwareData.length === 0) {
            alert('No valid data found. Please ensure your Excel file matches the required template.');
        } else {
            saveDataToStorage();
            renderAll();
            alert(`Success! Imported ${hardwareData.length} Hardware assets and ${softwareData.length} Software licenses.`);
        }
    } catch (err) {
        console.error(err);
        alert('Error parsing Excel file. Check browser console for details.');
    }
}

// --- CORE RENDERING ---

function renderAll() {
    const hasData = hardwareData.length > 0 || softwareData.length > 0;
    
    document.getElementById('charts-container').style.display = hasData ? 'grid' : 'none';
    document.getElementById('no-data-state').style.display = hasData ? 'none' : 'block';

    updateKPIs();
    updateTables();
    updateCharts();
}

function updateKPIs() {
    // Hardware Spend sum
    const totalHw = hardwareData.reduce((acc, item) => acc + (parseFloat(item['Total Cost']) || 0), 0);
    
    // Software Annualized Cost sum
    const totalSw = softwareData.reduce((acc, item) => acc + (parseFloat(item['Annualized Cost']) || 0), 0);
    
    // Active Licenses
    const activeSw = softwareData.filter(item => {
        const s = String(item.Status || '').toLowerCase();
        return s === 'active';
    }).length;

    // Renewals < 30 days
    const today = new Date();
    const nextLimit = new Date();
    nextLimit.setDate(today.getDate() + 30);
    
    const nearRenewals = softwareData.filter(item => {
        if (!item['Renewal Date']) return false;
        const d = new Date(item['Renewal Date']);
        return d >= today && d <= nextLimit;
    }).length;

    document.getElementById('kpi-hw-spend').innerText = '$' + Math.round(totalHw).toLocaleString();
    document.getElementById('kpi-sw-spend').innerText = '$' + Math.round(totalSw).toLocaleString();
    document.getElementById('kpi-active-sw').innerText = activeSw;
    document.getElementById('kpi-renewals').innerText = nearRenewals;
}

function updateTables() {
    const hwTbody = document.getElementById('hw-tbody');
    hwTbody.innerHTML = hardwareData.map(item => `
        <tr>
            <td style="font-weight:700; color:var(--accent-blue)">${item['Asset ID'] || 'N/A'}</td>
            <td>${item.Category || '-'}</td>
            <td>${item.Vendor || '-'}</td>
            <td>${item['Assigned To'] || '-'}</td>
            <td>$${(parseFloat(item['Total Cost']) || 0).toLocaleString()}</td>
            <td><span class="status-pills status-${String(item.Status || 'Active').toLowerCase()}">${item.Status || 'Active'}</span></td>
        </tr>
    `).join('');

    const swTbody = document.getElementById('sw-tbody');
    swTbody.innerHTML = softwareData.map(item => `
        <tr>
            <td style="font-weight:700; color:var(--accent-orange)">${item['License ID'] || 'N/A'}</td>
            <td>${item['Tool Name'] || '-'}</td>
            <td>${item.Department || '-'}</td>
            <td>${item['Seats Used'] || 0} / ${item['Seats Purchased'] || 0}</td>
            <td>$${(parseFloat(item['Annualized Cost']) || 0).toLocaleString()}</td>
            <td><span class="status-pills status-${String(item.Status || 'Active').replace(' ', '-').toLowerCase()}">${item.Status || 'Active'}</span></td>
        </tr>
    `).join('');
}

// --- VISUALIZATIONS ---

// Register the data labels plugin globally
Chart.register(ChartDataLabels);

function updateCharts() {
    if (hardwareData.length === 0 && softwareData.length === 0) return;

    // Helper: Destroy existing chart to prevent ghosting
    const resetChart = (id) => {
        if (chartInstances[id]) chartInstances[id].destroy();
    };

    // Constant for label styling
    const labelOptions = {
        anchor: 'end',
        align: 'end',
        color: '#64748b',
        font: { size: 10, weight: 'bold' },
        formatter: (value) => value.toLocaleString()
    };

    // 1. Detailed HW vs SW Split (Primary Bar)
    resetChart('chartTypeRatio');
    const hwTotal = hardwareData.reduce((a, b) => a + (parseFloat(b['Total Cost']) || 0), 0);
    const swTotal = softwareData.reduce((a, b) => a + (parseFloat(b['Annualized Cost']) || 0), 0);

    chartInstances['chartTypeRatio'] = new Chart(document.getElementById('chartTypeRatio'), {
        type: 'bar',
        data: {
            labels: ['Hardware Assets', 'Software Annual Run-rate'],
            datasets: [{
                data: [hwTotal, swTotal],
                backgroundColor: ['#2563eb', '#f97316'],
                borderRadius: 8,
                barThickness: 35
            }]
        },
        options: {
            maintainAspectRatio: false,
            layout: { padding: { top: 25 } },
            scales: { 
                y: { beginAtZero: true, grid: { display: false }, ticks: { display: false }, border: { display: false } },
                x: { grid: { display: false }, border: { display: false }, ticks: { font: { weight: 'bold' } } }
            },
            plugins: { 
                legend: { display: false },
                datalabels: {
                    ...labelOptions,
                    formatter: (value) => '$' + Math.round(value).toLocaleString()
                }
            }
        }
    });

    // 2. Asset Status (Horizontal Bar - Replaced Polar)
    resetChart('chartHwStatus');
    const statusMap = {};
    hardwareData.forEach(d => {
        const s = d.Status || 'Active';
        statusMap[s] = (statusMap[s] || 0) + 1;
    });

    chartInstances['chartHwStatus'] = new Chart(document.getElementById('chartHwStatus'), {
        type: 'bar',
        data: {
            labels: Object.keys(statusMap),
            datasets: [{
                data: Object.values(statusMap),
                backgroundColor: ['rgba(37, 99, 235, 0.7)', 'rgba(249, 115, 22, 0.7)', 'rgba(220, 38, 38, 0.7)'],
                borderRadius: 6
            }]
        },
        options: {
            indexAxis: 'y',
            maintainAspectRatio: false,
            layout: { padding: { right: 35 } },
            scales: { 
                x: { display: false },
                y: { grid: { display: false }, border: { display: false } }
            },
            plugins: { 
                legend: { display: false },
                datalabels: labelOptions
            }
        }
    });

    // 3. Software License Compliance (Detailed Bar)
    resetChart('chartSwUtilization');
    const sortedSw = [...softwareData].sort((a, b) => (b['Annualized Cost'] || 0) - (a['Annualized Cost'] || 0)).slice(0, 10);
    const names = sortedSw.map(d => d['Tool Name']);
    const used = sortedSw.map(d => parseInt(d['Seats Used']) || 0);
    const total = sortedSw.map(d => parseInt(d['Seats Purchased']) || 0);

    chartInstances['chartSwUtilization'] = new Chart(document.getElementById('chartSwUtilization'), {
        type: 'bar',
        data: {
            labels: names,
            datasets: [
                { label: 'Seats Used', data: used, backgroundColor: '#16a34a', borderRadius: 4 },
                { label: 'Total Capacity', data: total, backgroundColor: '#e2e8f0', borderRadius: 4 }
            ]
        },
        options: {
            indexAxis: 'y',
            maintainAspectRatio: false,
            layout: { padding: { right: 50 } },
            scales: {
                x: { display: false },
                y: { grid: { display: false }, border: { display: false }, ticks: { font: { size: 11 } } }
            },
            plugins: {
                legend: { position: 'bottom', labels: { boxWidth: 12, font: { size: 10 } } },
                datalabels: {
                    anchor: 'end',
                    align: 'end',
                    color: '#475569',
                    font: { size: 10, weight: 'bold' },
                    formatter: (value, context) => {
                        const idx = context.dataIndex;
                        if (context.datasetIndex === 0) return ''; // Only show on the second bar
                        return used[idx] + ' / ' + total[idx];
                    }
                }
            }
        }
    });
}

// --- UTILS ---

function switchTab(view) {
    document.querySelectorAll('.view-section').forEach(v => v.style.display = 'none');
    document.querySelectorAll('.nav-links li').forEach(l => l.classList.remove('active'));
    
    document.getElementById('view-' + view).style.display = 'block';
    document.getElementById('nav-' + view).classList.add('active');

    const titles = { dashboard: 'Executive Overview', hardware: 'Hardware Register', software: 'Software Subscriptions' };
    document.getElementById('page-title').innerText = titles[view];
}

function filterTable(tbodyId, query) {
    const q = query.toLowerCase();
    const rows = document.getElementById(tbodyId).getElementsByTagName('tr');
    for (let row of rows) {
        row.style.display = row.innerText.toLowerCase().includes(q) ? '' : 'none';
    }
}

async function exportToExcel() {
    if (hardwareData.length === 0 && softwareData.length === 0) {
        alert('No data available to export.');
        return;
    }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(hardwareData), "Hardware_Register");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(softwareData), "Software_Register");
    XLSX.writeFile(wb, "IT_Cost_Report_Export.xlsx");
}
