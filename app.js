// Accessing global window variables populated by data.js
document.addEventListener('DOMContentLoaded', () => {
    if (window.OKR_DATA && window.EMPLOYEES) {
        initMindmap();
        setupEvents();
    } else {
        console.error("Data.js failed to load properly on window object.");
        document.body.innerHTML += "<div style='color:red; padding:20px;'>Error: data.js failed to load.</div>";
    }
});

function setupEvents() {
    document.getElementById('close-panel').onclick = () => {
        document.getElementById('side-panel').classList.remove('open');
    };

    // View Toggles
    const btnMindmap = document.getElementById('btn-mindmap');
    const btnList = document.getElementById('btn-list');
    const btnSpreadsheet = document.getElementById('btn-spreadsheet');
    const mindmapWrapper = document.querySelector('.mindmap-canvas-wrapper');
    const listContainer = document.getElementById('list-container');
    const spreadsheetContainer = document.getElementById('spreadsheet-container');

    const switchView = (activeBtn, showContainer) => {
        [btnMindmap, btnList, btnSpreadsheet].forEach(b => b.classList.remove('active'));
        [mindmapWrapper, listContainer, spreadsheetContainer].forEach(c => {
            if (c) c.classList.add('hidden');
        });

        activeBtn.classList.add('active');
        showContainer.classList.remove('hidden');
    };

    btnMindmap.onclick = () => {
        switchView(btnMindmap, mindmapWrapper);
        initMindmap();
    };

    btnList.onclick = () => {
        switchView(btnList, listContainer);
        renderListView();
    };

    if (btnSpreadsheet) {
        btnSpreadsheet.onclick = () => {
            switchView(btnSpreadsheet, spreadsheetContainer);
            renderSpreadsheetView();
        };
    }

    const btnExport = document.getElementById('btn-export-excel');
    if (btnExport) {
        btnExport.onclick = exportToExcel;
    }

    window.addEventListener('resize', () => {
        if (!mindmapWrapper.classList.contains('hidden')) {
            initMindmap();
        }
    });
}

function exportToExcel() {
    const dataForExport = [];

    // Flatten data for a clean spreadsheet structure
    window.OKR_DATA.forEach(p => {
        p.keyResults.forEach(kr => {
            kr.assignedTo.forEach(assign => {
                dataForExport.push({
                    "Йўналиш (Pillar)": p.pillar,
                    "Калит Натижа (KR)": kr.text,
                    "Умумий мақсад (Target)": kr.target + " " + (kr.unit || ""),
                    "Масъул ходим": assign.name,
                    "Ижрочи типи": assign.type === 'principal' ? 'Асосий' : 'Кўмакчи',
                    "Шахсий квота / Режа": assign.quota ? `${assign.quota} ${assign.quotaUnit}` : "Умумий мақсад доирасида"
                });
            });
        });
    });

    try {
        // Create XLSX sheet
        const worksheet = XLSX.utils.json_to_sheet(dataForExport);
        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, "KPI Data");

        // Column widths for professional look
        worksheet["!cols"] = [
            { wch: 25 }, // Pillar
            { wch: 60 }, // KR Text
            { wch: 15 }, // Target
            { wch: 25 }, // Employee
            { wch: 15 }, // Type
            { wch: 25 }  // Quota
        ];

        // Generate binary data
        const excelBuffer = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
        const blob = new Blob([excelBuffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });

        // Robust download trigger
        const url = window.URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = "KPI_Dashboard_KR_Data.xlsx";
        document.body.appendChild(a);
        a.click();

        // Cleanup
        setTimeout(() => {
            document.body.removeChild(a);
            window.URL.revokeObjectURL(url);
        }, 0);

    } catch (error) {
        console.error("Excel Export Error:", error);
        alert("Excel юклашда хатолик юз берди. Илтимос, саҳифани янгиланг.");
    }
}

function renderSpreadsheetView() {
    const content = document.getElementById('spreadsheet-content');
    content.innerHTML = `
        <table class="kpi-table">
            <thead>
                <tr>
                    <th>Йўналиш</th>
                    <th>Калит Натижа (KR)</th>
                    <th>Масъул</th>
                    <th>Роли</th>
                    <th>Ойлик Режа</th>
                </tr>
            </thead>
            <tbody id="spreadsheet-body"></tbody>
        </table>
    `;

    const body = document.getElementById('spreadsheet-body');
    window.OKR_DATA.forEach(p => {
        p.keyResults.forEach(kr => {
            kr.assignedTo.forEach(assign => {
                const row = document.createElement('tr');
                const emp = window.EMPLOYEES.find(e => e.name === assign.name) || { avatar: '👤' };

                row.innerHTML = `
                    <td style="font-weight:700; color:var(--primary)">${p.pillar}</td>
                    <td style="color:var(--text-main)">${kr.text}</td>
                    <td>
                        <div class="owner-chip">
                            <span style="font-size:1.2rem">${emp.avatar}</span>
                            <span>${assign.name}</span>
                        </div>
                    </td>
                    <td>
                        <span class="status-badge status-${assign.type}">
                            ${assign.type === 'principal' ? 'Асосий' : 'Кўмакчи'}
                        </span>
                    </td>
                    <td style="font-weight:700; color:var(--text-main)">
                        ${assign.quota ? `${assign.quota} ${assign.quotaUnit}` : `${kr.target} ${kr.unit}`}
                    </td>
                `;
                body.appendChild(row);
            });
        });
    });
}


function renderListView() {
    const listContent = document.getElementById('list-content');
    listContent.innerHTML = '';

    window.EMPLOYEES.forEach(emp => {
        const kpis = [];
        window.OKR_DATA.forEach(p => {
            p.keyResults.forEach(kr => {
                const assignment = kr.assignedTo.find(a => a.name === emp.name);
                if (assignment) {
                    kpis.push({
                        ...kr,
                        pillar: p.pillar,
                        type: assignment.type,
                        contribution: assignment.contribution,
                        quota: assignment.quota,
                        quotaUnit: assignment.quotaUnit
                    });
                }
            });
        });

        const card = document.createElement('div');
        card.className = 'employee-list-card';

        let kpisHtml = '';
        kpis.forEach(k => {
            const isHelping = k.type === 'helping';
            const progress = Math.floor(Math.random() * 40) + 40;

            kpisHtml += `
                <div class="list-kpi-item ${k.type}">
                    <div class="kpi-header" style="display:flex; justify-content:space-between; margin-bottom:12px;">
                        <span class="pillar">${k.pillar}</span>
                        <span class="type-tag ${k.type}">${k.type === 'principal' ? 'Асосий' : 'Кўмакчи'}</span>
                    </div>
                    <p style="font-weight:700; margin-bottom:12px;">${k.text}</p>
                    ${k.quota ? `
                        <div class="quota-tag" style="background:var(--primary-soft); color:var(--primary); padding:4px 10px; border-radius:8px; display:inline-block; font-size:0.8rem; font-weight:700; margin-bottom:12px;">
                            📆 Ойлик Режа: ${k.quota} ${k.quotaUnit}
                        </div>
                    ` : ''}
                    <div class="progress-wrap">
                        <div class="progress-fill" style="width: ${progress}%; background: ${isHelping ? '#10b981' : 'var(--primary)'}"></div>
                    </div>
                </div>
            `;
        });

        card.innerHTML = `
            <div class="emp-card-header">
                <div class="emp-card-avatar">${emp.avatar}</div>
                <div class="emp-card-info">
                    <h3>${emp.name}</h3>
                    <p>${emp.role}</p>
                </div>
            </div>
            <div class="kpi-grid">
                ${kpisHtml || '<p class="empty-state">KPI бириктирилмаган.</p>'}
            </div>
        `;
        listContent.appendChild(card);
    });
}

function initMindmap() {
    const canvas = document.getElementById('mindmap-canvas');
    const svg = document.getElementById('mindmap-svg');
    const existingSvg = document.getElementById('mindmap-svg');

    // Clear keeping the template
    canvas.innerHTML = '';
    canvas.appendChild(existingSvg);
    existingSvg.innerHTML = '';

    // Set a large fixed canvas size to allow scrolling if viewport is small
    const canvasWidth = Math.max(window.innerWidth * 1.5, 1200);
    const canvasHeight = Math.max(window.innerHeight * 1.5, 900);

    canvas.style.width = `${canvasWidth}px`;
    canvas.style.height = `${canvasHeight}px`;
    svg.setAttribute('width', canvasWidth);
    svg.setAttribute('height', canvasHeight);

    const centerX = canvasWidth / 2;
    const centerY = canvasHeight / 2;

    // Center Node
    const centerNode = createNode('center', 'Рақамли Стратегия', 'KPI Харитаси', '🏛️', centerX, centerY, true);
    canvas.appendChild(centerNode);

    // Employee Nodes
    const radius = 420;
    window.EMPLOYEES.forEach((emp, index) => {
        const angle = (index / window.EMPLOYEES.length) * (2 * Math.PI);
        const currentRadius = index % 2 === 0 ? radius - 60 : radius + 60;

        const x = centerX + currentRadius * Math.cos(angle);
        const y = centerY + currentRadius * Math.sin(angle);

        const node = createNode(emp.id, emp.name, emp.role, emp.avatar, x, y, false);
        node.onclick = () => openEmployeeDetails(emp);
        canvas.appendChild(node);

        drawConnection(centerX, centerY, x, y);
    });

    // Auto-scroll to center on initial load
    canvas.parentElement.scrollLeft = (canvasWidth - window.innerWidth) / 2;
    canvas.parentElement.scrollTop = (canvasHeight - window.innerHeight) / 2;
}

function createNode(id, title, sub, icon, x, y, isCenter) {
    const div = document.createElement('div');
    div.className = `node ${isCenter ? 'node-center' : ''}`;
    div.style.left = `${x}px`;
    div.style.top = `${y}px`;
    div.style.transform = 'translate(-50%, -50%)';

    div.innerHTML = `
        <div class="node-avatar">${icon}</div>
        <h4>${title}</h4>
        <div class="node-sub">${sub}</div>
    `;
    return div;
}

function drawConnection(x1, y1, x2, y2) {
    const svg = document.getElementById('mindmap-svg');
    const line = document.createElementNS('http://www.w3.org/2000/svg', 'line');
    line.setAttribute('x1', x1); line.setAttribute('y1', y1);
    line.setAttribute('x2', x2); line.setAttribute('y2', y2);
    line.setAttribute('stroke', '#cbd5e1');
    line.setAttribute('stroke-width', '1.5');
    line.setAttribute('stroke-dasharray', '5,5');
    svg.appendChild(line);
}

function openEmployeeDetails(employee) {
    const panel = document.getElementById('side-panel');
    const body = document.getElementById('panel-body');
    const title = document.getElementById('panel-title');

    title.textContent = employee.name;

    body.innerHTML = `
        <div class="role-badge-main" style="background:var(--primary-soft); color:var(--primary); padding:10px 20px; border-radius:12px; display:inline-block; font-weight:800; margin-bottom:20px; font-size:0.9rem;">${employee.role}</div>
        <div class="legend" style="margin-bottom:30px; border-bottom:1px solid #f1f5f9; padding-bottom:20px;">
            <div style="display:flex; align-items:center; gap:8px; margin-bottom:8px; font-size:0.8rem; font-weight:600; color:var(--text-soft);">
                <span style="width:12px; height:12px; border-radius:3px; background:var(--primary); display:block;"></span> Асосий масъул
            </div>
            <div style="display:flex; align-items:center; gap:8px; font-size:0.8rem; font-weight:600; color:var(--text-soft);">
                <span style="width:12px; height:12px; border-radius:3px; background:#10b981; display:block;"></span> Кўмакчи ходим
            </div>
        </div>
    `;

    const kpis = [];
    window.OKR_DATA.forEach(p => {
        p.keyResults.forEach(kr => {
            const assignment = kr.assignedTo.find(a => a.name === employee.name);
            if (assignment) {
                kpis.push({ ...kr, pillar: p.pillar, type: assignment.type, contribution: assignment.contribution, quota: assignment.quota, quotaUnit: assignment.quotaUnit });
            }
        });
    });

    if (kpis.length === 0) {
        body.innerHTML += '<p class="empty-state">KPI бириктирилмаган.</p>';
    } else {
        kpis.forEach(k => {
            const isHelping = k.type === 'helping';
            const item = document.createElement('div');
            item.className = `kpi-item ${isHelping ? 'helping-kpi' : 'principal-kpi'}`;
            item.style.padding = "20px";
            item.style.borderRadius = "20px";
            item.style.background = "#f8fafc";
            item.style.border = "1px solid #e2e8f0";
            item.style.borderLeft = `6px solid ${isHelping ? '#10b981' : 'var(--primary)'}`;
            item.style.marginBottom = "20px";

            const progress = Math.floor(Math.random() * 40) + 40;

            item.innerHTML = `
                <div class="kpi-header" style="display:flex; justify-content:space-between; margin-bottom:12px;">
                    <span class="pillar">${k.pillar}</span>
                    <span class="type-tag ${k.type}">${k.type === 'principal' ? 'Асосий' : 'Кўмакчи'}</span>
                </div>
                <p style="font-weight:700; margin-bottom:15px; color:var(--text-main); font-size:0.95rem;">${k.text}</p>
                ${k.quota ? `
                    <div class="quota-badge" style="background:white; border:1px solid #e2e8f0; padding:6px 12px; border-radius:10px; font-size:0.8rem; font-weight:700; color:var(--primary); margin-bottom:15px; display:inline-block;">
                        📆 Ойлик Режа: ${k.quota} ${k.quotaUnit}
                    </div>
                ` : ''}
                <div class="progress-wrap">
                    <div class="progress-fill" style="width: ${progress}%; background: ${isHelping ? '#10b981' : 'var(--primary)'}"></div>
                </div>
            `;
            body.appendChild(item);
        });
    }
    panel.classList.add('open');
}
