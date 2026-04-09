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

function updateCharts() {
    if (hardwareData.length === 0 && softwareData.length === 0) return;

    // Helper: Destroy existing chart to prevent ghosting
    const resetChart = (id) => {
        if (chartInstances[id]) chartInstances[id].destroy();
    };

    // 1. Spend by Dept (Doughnut)
    resetChart('chartDeptSpend');
    const deptMap = {};
    const process = (arr, costField) => {
        arr.forEach(d => {
            const dept = d.Department || 'Unassigned';
            const cost = parseFloat(d[costField]) || 0;
            deptMap[dept] = (deptMap[dept] || 0) + cost;
        });
    };
    process(hardwareData, 'Total Cost');
    process(softwareData, 'Annualized Cost');

    chartInstances['chartDeptSpend'] = new Chart(document.getElementById('chartDeptSpend'), {
        type: 'doughnut',
        data: {
            labels: Object.keys(deptMap),
            datasets: [{
                data: Object.values(deptMap),
                backgroundColor: ['#2563eb', '#f97316', '#16a34a', '#8b5cf6', '#ef4444', '#06b6d4'],
                hoverOffset: 15
            }]
        },
        options: { 
            maintainAspectRatio: false,
            plugins: { legend: { position: 'right' } },
            cutout: '65%'
        }
    });

    // 2. HW vs SW (Bar)
    resetChart('chartTypeRatio');
    const hwTotal = hardwareData.reduce((a, b) => a + (parseFloat(b['Total Cost']) || 0), 0);
    const swTotal = softwareData.reduce((a, b) => a + (parseFloat(b['Annualized Cost']) || 0), 0);

    chartInstances['chartTypeRatio'] = new Chart(document.getElementById('chartTypeRatio'), {
        type: 'bar',
        data: {
            labels: ['Hardware', 'Software'],
            datasets: [{
                label: 'Investment',
                data: [hwTotal, swTotal],
                backgroundColor: ['#2563eb', '#f97316'],
                borderRadius: 12
            }]
        },
        options: {
            maintainAspectRatio: false,
            scales: { y: { beginAtZero: true } },
            plugins: { legend: { display: false } }
        }
    });

    // 3. Status (Radar)
    resetChart('chartHwStatus');
    const statusMap = {};
    hardwareData.forEach(d => {
        const s = d.Status || 'Active';
        statusMap[s] = (statusMap[s] || 0) + 1;
    });
    chartInstances['chartHwStatus'] = new Chart(document.getElementById('chartHwStatus'), {
        type: 'polarArea',
        data: {
            labels: Object.keys(statusMap),
            datasets: [{
                data: Object.values(statusMap),
                backgroundColor: ['rgba(37, 99, 235, 0.5)', 'rgba(249, 115, 22, 0.5)', 'rgba(220, 38, 38, 0.5)']
            }]
        },
        options: { maintainAspectRatio: false }
    });

    // 4. Compliance (Stacked Bar)
    resetChart('chartSwUtilization');
    const names = softwareData.slice(0, 8).map(d => d['Tool Name']);
    const used = softwareData.slice(0, 8).map(d => parseInt(d['Seats Used']) || 0);
    const total = softwareData.slice(0, 8).map(d => parseInt(d['Seats Purchased']) || 0);
    const unused = total.map((t, i) => Math.max(0, t - used[i]));

    chartInstances['chartSwUtilization'] = new Chart(document.getElementById('chartSwUtilization'), {
        type: 'bar',
        data: {
            labels: names,
            datasets: [
                { label: 'Used Assets', data: used, backgroundColor: '#16a34a' },
                { label: 'Idle Capacity', data: unused, backgroundColor: '#e2e8f0' }
            ]
        },
        options: {
            indexAxis: 'y',
            maintainAspectRatio: false,
            scales: { x: { stacked: true }, y: { stacked: true } }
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
