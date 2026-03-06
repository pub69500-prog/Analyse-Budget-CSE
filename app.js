// ============================================
// ANALYSE COMPTEURS DE POINTS CSE/OD
// Application JavaScript
// ============================================

let raw = [];
let dos = [];
let charts = {};

// Utility functions
const fmt = n => new Intl.NumberFormat('fr-FR', { maximumFractionDigits: 2 }).format(n);
const fK = n => n >= 1000 ? (n / 1000).toFixed(1) + 'K' : fmt(n);
const cols = ['#f43f5e', '#ec4899', '#d946ef', '#a855f7', '#8b5cf6', '#6366f1', '#3b82f6', '#06b6d4', '#10b981', '#f59e0b'];

// ============================================
// FILE UPLOAD HANDLING
// ============================================

const dropZone = document.getElementById('drop-zone');
const fileInput = document.getElementById('file-input');
const uploadZone = document.getElementById('upload-zone');
const loading = document.getElementById('loading');
const app = document.getElementById('app');

// Drag and drop events
['dragenter', 'dragover', 'dragleave', 'drop'].forEach(eventName => {
    dropZone.addEventListener(eventName, e => {
        e.preventDefault();
        e.stopPropagation();
    });
});

['dragenter', 'dragover'].forEach(eventName => {
    dropZone.addEventListener(eventName, () => dropZone.classList.add('dragover'));
});

['dragleave', 'drop'].forEach(eventName => {
    dropZone.addEventListener(eventName, () => dropZone.classList.remove('dragover'));
});

dropZone.addEventListener('drop', e => {
    const files = e.dataTransfer.files;
    if (files.length) handleFile(files[0]);
});

fileInput.addEventListener('change', e => {
    if (e.target.files.length) handleFile(e.target.files[0]);
});

function handleFile(file) {
    if (!file.name.match(/\.(xlsx|xls)$/i)) {
        alert('Veuillez sélectionner un fichier Excel (.xlsx ou .xls)');
        return;
    }

    dropZone.style.display = 'none';
    loading.classList.add('show');

    const reader = new FileReader();
    reader.onload = e => {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
            const jsonData = XLSX.utils.sheet_to_json(firstSheet);
            
            // Map column names
            raw = jsonData.map(row => ({
                "Numéro du dossier": row["Numéro du dossier"] || row["Numéro_du_dossier"] || Object.values(row)[0],
                "Modèle": row["Modèle"] || row["Modele"] || Object.values(row)[1],
                "Catégorie": row["Catégorie"] || row["Categorie"] || Object.values(row)[2],
                "Code court de la prestation": row["Code court de la prestation"] || row["Code_court_de_la_prestation"] || Object.values(row)[3],
                "Matricule": row["Matricule"] || Object.values(row)[4],
                "Nom bénéficiaire": row["Nom bénéficiaire"] || row["Nom_beneficiaire"] || Object.values(row)[5],
                "Prénom bénéficiaire": row["Prénom bénéficiaire"] || row["Prenom_beneficiaire"] || Object.values(row)[6],
                "Catégorie d'imposition OD 2026": row["Catégorie d'imposition OD 2026"] || row["Categorie_imposition_OD_2026"] || Object.values(row)[7],
                "Identité du participant": row["Identité du participant"] || row["Identite_du_participant"] || Object.values(row)[8],
                "Date de début": formatDate(row["Date de début"] || row["Date_de_debut"] || Object.values(row)[9]),
                "Date de fin": formatDate(row["Date de fin"] || row["Date_de_fin"] || Object.values(row)[10]),
                "Part OD": parseFloat(row["Part OD"] || row["Part_OD"] || Object.values(row)[11]) || 0,
                "Part CSE": parseFloat(row["Part CSE"] || row["Part_CSE"] || Object.values(row)[12]) || 0,
                "Montant total": parseFloat(row["Montant total"] || row["Montant_total"] || Object.values(row)[13]) || 0,
                "Contrôle Évaluation points": parseFloat(row["Contrôle Évaluation points"] || row["Controle_Evaluation_points"] || Object.values(row)[14]) || 0,
                "Points imputés au dossier": parseFloat(row["Points imputés au dossier"] || row["Points_imputes_au_dossier"] || Object.values(row)[15]) || 0
            }));

            processData();
            
            loading.classList.remove('show');
            uploadZone.style.display = 'none';
            app.classList.add('show');
            
            initApp();
        } catch (error) {
            console.error('Erreur lors du chargement:', error);
            alert('Erreur lors du chargement du fichier. Vérifiez le format.');
            loading.classList.remove('show');
            dropZone.style.display = 'block';
        }
    };
    reader.readAsArrayBuffer(file);
}

function formatDate(date) {
    if (!date) return '';
    if (typeof date === 'number') {
        // Excel date serial number
        const d = new Date((date - 25569) * 86400 * 1000);
        return d.toISOString().split('T')[0];
    }
    if (date instanceof Date) {
        return date.toISOString().split('T')[0];
    }
    return String(date);
}

function processData() {
    const dMap = new Map();
    raw.forEach(r => {
        const k = r["Numéro du dossier"];
        if (!dMap.has(k)) {
            dMap.set(k, { ...r, parts: [r], np: 1, ctrlEval: r["Contrôle Évaluation points"] || 0 });
        } else {
            const e = dMap.get(k);
            e.parts.push(r);
            e.np++;
            e["Part OD"] += r["Part OD"];
            e["Part CSE"] += r["Part CSE"];
            e["Montant total"] += r["Montant total"];
        }
    });
    dos = Array.from(dMap.values());
}

function resetApp() {
    // Destroy existing charts
    Object.values(charts).forEach(chart => chart.destroy());
    charts = {};
    
    // Reset data
    raw = [];
    dos = [];
    
    // Reset UI
    app.classList.remove('show');
    uploadZone.style.display = 'flex';
    dropZone.style.display = 'block';
    fileInput.value = '';
    
    // Reset filters
    document.getElementById('flt-cat').innerHTML = '<option value="">Toutes catégories</option>';
    document.getElementById('flt-prest').innerHTML = '<option value="">Toutes prestations</option>';
    document.getElementById('flt-imp').innerHTML = '<option value="">Toutes impositions</option>';
}

// ============================================
// MAIN APPLICATION
// ============================================

function initApp() {
    const tOD = dos.reduce((s, d) => s + d["Part OD"], 0);
    const tCSE = dos.reduce((s, d) => s + d["Part CSE"], 0);
    const tMont = dos.reduce((s, d) => s + d["Montant total"], 0);
    const tPts = dos.reduce((s, d) => s + d["Points imputés au dossier"], 0);
    const tPart = raw.length;

    // Update date badge
    document.getElementById('date-badge').textContent = new Date().toLocaleDateString('fr-FR');

    // KPIs
    document.getElementById('k-dos').textContent = dos.length;
    document.getElementById('k-part').textContent = tPart;
    document.getElementById('k-od').textContent = fK(tOD);
    document.getElementById('k-cse').textContent = fK(tCSE);
    document.getElementById('k-tot').textContent = fK(tMont);
    document.getElementById('k-pts').textContent = fK(tPts);

    // Tabs
    document.querySelectorAll('.tab').forEach(t => t.onclick = () => {
        document.querySelectorAll('.tab').forEach(x => x.classList.remove('active'));
        document.querySelectorAll('.section').forEach(x => x.classList.remove('active'));
        t.classList.add('active');
        document.getElementById(t.dataset.t).classList.add('active');
    });

    // Aggregations
    const byCat = {};
    dos.forEach(d => {
        const c = d["Catégorie"];
        if (!byCat[c]) byCat[c] = { n: 0, od: 0, cse: 0, tot: 0, np: 0, pts: 0 };
        byCat[c].n++;
        byCat[c].od += d["Part OD"];
        byCat[c].cse += d["Part CSE"];
        byCat[c].tot += d["Montant total"];
        byCat[c].np += d.np;
        byCat[c].pts += d["Points imputés au dossier"];
    });

    const byPrest = {};
    dos.forEach(d => {
        const p = (d["Code court de la prestation"] || '').toString().trim();
        if (!byPrest[p]) byPrest[p] = { n: 0, od: 0, cse: 0, tot: 0, pts: 0, dos: [] };
        byPrest[p].n++;
        byPrest[p].od += d["Part OD"];
        byPrest[p].cse += d["Part CSE"];
        byPrest[p].tot += d["Montant total"];
        byPrest[p].pts += d["Points imputés au dossier"];
        byPrest[p].dos.push(d);
    });

    const byImp = {};
    dos.forEach(d => {
        const i = d["Catégorie d'imposition OD 2026"];
        if (!byImp[i]) byImp[i] = { n: 0, od: 0, cse: 0, tot: 0 };
        byImp[i].n++;
        byImp[i].od += d["Part OD"];
        byImp[i].cse += d["Part CSE"];
        byImp[i].tot += d["Montant total"];
    });

    // Financial section
    document.getElementById('f-cse').textContent = fmt(tCSE) + ' €';
    document.getElementById('f-od').textContent = fmt(tOD) + ' €';
    document.getElementById('f-tot').textContent = fmt(tMont) + ' €';
    const pCSE = (tCSE / tMont * 100), pOD = (tOD / tMont * 100);
    document.getElementById('f-cse-p').textContent = pCSE.toFixed(1) + '%';
    document.getElementById('f-od-p').textContent = pOD.toFixed(1) + '%';
    document.getElementById('f-cse-bar').style.width = pCSE + '%';
    document.getElementById('f-od-bar').style.width = pOD + '%';
    document.getElementById('f-cse-d').textContent = fmt(tCSE / dos.length) + ' €';
    document.getElementById('f-od-d').textContent = fmt(tOD / dos.length) + ' €';
    document.getElementById('f-cse-pp').textContent = fmt(tCSE / tPart) + ' €';
    document.getElementById('f-od-pp').textContent = fmt(tOD / tPart) + ' €';
    document.getElementById('f-ndos').textContent = dos.length;
    document.getElementById('f-npart').textContent = tPart;
    document.getElementById('f-tot-d').textContent = fmt(tMont / dos.length) + ' €';
    document.getElementById('f-tot-pp').textContent = fmt(tMont / tPart) + ' €';

    // Chart helper
    function chartData(canvasId, listId, obj, key, prefix = '') {
        const ent = Object.entries(obj).sort((a, b) => b[1][key] - a[1][key]);
        const tot = ent.reduce((s, e) => s + e[1][key], 0);
        
        charts[canvasId] = new Chart(document.getElementById(canvasId), {
            type: 'doughnut',
            data: {
                labels: ent.map(e => prefix + e[0]),
                datasets: [{ data: ent.map(e => e[1][key]), backgroundColor: cols.slice(0, ent.length), borderWidth: 0 }]
            },
            options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } } }
        });
        
        document.getElementById(listId).innerHTML = ent.map((e, i) => {
            const p = (e[1][key] / tot * 100).toFixed(1);
            const ex = e[1].n ? e[1].n + ' dossiers' : '';
            return `<div class="data-row"><div class="data-row-left"><div class="color-dot" style="background:${cols[i]}"></div><div class="data-row-label">${prefix}${e[0]}</div></div><div class="data-row-right"><div class="data-row-value">${fmt(e[1][key])} €</div><div class="data-row-pct">${p}%</div>${ex ? `<div class="data-row-extra">${ex}</div>` : ''}</div></div>`;
        }).join('');
    }

    chartData('ch-fin-cat', 'dl-fin-cat', byCat, 'cse');
    chartData('ch-fin-imp', 'dl-fin-imp', byImp, 'cse', 'Cat. ');

    const top10 = Object.entries(byPrest).sort((a, b) => b[1].cse - a[1].cse).slice(0, 10);
    charts['ch-fin-top'] = new Chart(document.getElementById('ch-fin-top'), {
        type: 'bar',
        data: {
            labels: top10.map(p => p[0]),
            datasets: [{ data: top10.map(p => p[1].cse), backgroundColor: '#f43f5e', borderRadius: 4 }]
        },
        options: {
            responsive: true, maintainAspectRatio: false, indexAxis: 'y',
            plugins: { legend: { display: false } },
            scales: { x: { grid: { color: '#2d3a4a' }, ticks: { color: '#94a3b8' } }, y: { grid: { display: false }, ticks: { color: '#94a3b8', font: { size: 10 } } } }
        }
    });
    document.getElementById('dl-fin-top').innerHTML = top10.map((p, i) => {
        const pct = (p[1].cse / tCSE * 100).toFixed(1);
        return `<div class="data-row"><div class="data-row-left"><div class="color-dot" style="background:${cols[i]}"></div><div class="data-row-label">${p[0]}</div></div><div class="data-row-right"><div class="data-row-value">${fmt(p[1].cse)} €</div><div class="data-row-pct">${pct}%</div><div class="data-row-extra">${p[1].n} dossiers</div></div></div>`;
    }).join('');

    // Category section
    chartData('ch-cat', 'dl-cat', byCat, 'cse');
    document.getElementById('dl-cat-stats').innerHTML = Object.entries(byCat).sort((a, b) => b[1].cse - a[1].cse).map((e, i) =>
        `<div class="data-row"><div class="data-row-left"><div class="color-dot" style="background:${cols[i]}"></div><div class="data-row-label">${e[0]}</div></div><div class="data-row-right"><div class="data-row-value">${e[1].n} dos / ${e[1].np} pers</div><div class="data-row-pct">Moy: ${fmt(e[1].tot / e[1].n)} €</div></div></div>`
    ).join('');

    // Sort table helper
    function sortTable(tableId, data, col, type, renderFn) {
        const th = document.querySelector(`#${tableId} th[data-col="${col}"]`);
        const allTh = document.querySelectorAll(`#${tableId} th`);
        const currentDir = th.classList.contains('sort-asc') ? 'asc' : th.classList.contains('sort-desc') ? 'desc' : 'none';
        allTh.forEach(t => t.classList.remove('sort-asc', 'sort-desc'));
        let newDir = 'asc';
        if (currentDir === 'asc') newDir = 'desc';
        th.classList.add('sort-' + newDir);
        data.sort((a, b) => {
            let vA = a[col], vB = b[col];
            if (type === 'num') { vA = parseFloat(vA) || 0; vB = parseFloat(vB) || 0; return newDir === 'asc' ? vA - vB : vB - vA; }
            else { vA = String(vA || '').toLowerCase(); vB = String(vB || '').toLowerCase(); return newDir === 'asc' ? vA.localeCompare(vB) : vB.localeCompare(vA); }
        });
        renderFn(data);
    }

    // Category table
    let catData = Object.entries(byCat).map(([c, d]) => ({ cat: c, n: d.n, np: d.np, od: d.od, cse: d.cse, tot: d.tot, moy: d.tot / d.n }));
    function renderCatTable(data) {
        const tb = document.querySelector('#tbl-cat tbody'), tf = document.querySelector('#tbl-cat tfoot');
        tb.innerHTML = data.map(d => `<tr><td>${d.cat}</td><td class="num">${d.n}</td><td class="num">${d.np}</td><td class="num">${fmt(d.od)}</td><td class="num">${fmt(d.cse)}</td><td class="num">${fmt(d.tot)}</td><td class="num">${fmt(d.moy)}</td></tr>`).join('');
        tf.innerHTML = `<tr style="font-weight:600;background:var(--bg-secondary)"><td>TOTAL</td><td class="num">${dos.length}</td><td class="num">${tPart}</td><td class="num">${fmt(tOD)}</td><td class="num">${fmt(tCSE)}</td><td class="num">${fmt(tMont)}</td><td class="num">${fmt(tMont / dos.length)}</td></tr>`;
    }
    renderCatTable(catData);
    document.querySelectorAll('#tbl-cat th[data-col]').forEach(th => th.onclick = () => sortTable('tbl-cat', catData, th.dataset.col, th.dataset.type, renderCatTable));

    // Prestation section
    const top10P = Object.entries(byPrest).sort((a, b) => b[1].cse - a[1].cse).slice(0, 10);
    chartData('ch-prest', 'dl-prest', Object.fromEntries(top10P), 'cse');
    document.getElementById('dl-prest-pts').innerHTML = Object.entries(byPrest).sort((a, b) => b[1].pts - a[1].pts).slice(0, 10).map((p, i) =>
        `<div class="data-row"><div class="data-row-left"><span class="badge badge-violet">${p[0]}</span></div><div class="data-row-right"><div class="data-row-value">${fmt(p[1].pts)} pts</div><div class="data-row-extra">${p[1].n} dos • ${fmt(p[1].cse)} € CSE</div></div></div>`
    ).join('');

    let prestData = Object.entries(byPrest).map(([p, d]) => ({ prest: p, n: d.n, od: d.od, cse: d.cse, tot: d.tot, pts: d.pts, dos: d.dos }));
    function renderPrestTable(data) {
        const tb = document.querySelector('#tbl-prest tbody'), tf = document.querySelector('#tbl-prest tfoot');
        let tPts2 = 0, h = '';
        data.forEach((d, i) => {
            tPts2 += d.pts;
            const sortedDos = d.dos.slice().sort((a, b) => (b.ctrlEval || 0) - (a.ctrlEval || 0));
            h += `<tr class="exp-row" data-i="${i}"><td><span class="exp-icon">▶</span><span class="badge badge-blue">${d.prest}</span></td><td class="num">${d.n}</td><td class="num">${fmt(d.od)}</td><td class="num">${fmt(d.cse)}</td><td class="num">${fmt(d.tot)}</td><td class="num">${fmt(d.pts)}</td></tr>`;
            h += `<tr class="detail-row" data-di="${i}"><td colspan="6"><div class="detail-content">${sortedDos.map(dd => `<div class="dossier-box"><div class="dossier-head"><div class="dossier-title">📁 ${dd["Numéro du dossier"]} - ${dd["Nom bénéficiaire"]} ${dd["Prénom bénéficiaire"]}<span class="dossier-ctrl">${fmt(dd.ctrlEval || 0)} pts</span></div><div class="dossier-meta"><span class="badge badge-emerald">${dd["Catégorie"]}</span><span class="badge badge-amber">Cat.${dd["Catégorie d'imposition OD 2026"]}</span><span>${dd["Date de début"]} → ${dd["Date de fin"]}</span></div></div><div class="legend-bar"><span class="legend-item" style="color:var(--accent-amber)">Part OD</span><span class="legend-item" style="color:var(--accent-rose)">Part CSE</span><span class="legend-item" style="color:var(--accent-violet)">Points</span></div>${dd.parts.map(pp => `<div class="member"><div class="member-name ${pp["Part OD"] > 0 || pp["Part CSE"] > 0 ? 'main' : ''}">${pp["Part OD"] > 0 || pp["Part CSE"] > 0 ? '★' : '○'} ${pp["Identité du participant"]}</div><div class="member-vals"><div class="member-val od">${fmt(pp["Part OD"])} €</div><div class="member-val cse">${fmt(pp["Part CSE"])} €</div><div class="member-val pts">${pp["Part OD"] > 0 || pp["Part CSE"] > 0 ? fmt(pp["Points imputés au dossier"]) + ' pts' : '-'}</div></div></div>`).join('')}</div>`).join('')}</div></td></tr>`;
        });
        tb.innerHTML = h;
        tf.innerHTML = `<tr style="font-weight:600;background:var(--bg-secondary)"><td style="padding-left:2rem">TOTAL</td><td class="num">${dos.length}</td><td class="num">${fmt(tOD)}</td><td class="num">${fmt(tCSE)}</td><td class="num">${fmt(tMont)}</td><td class="num">${fmt(tPts2)}</td></tr>`;
        document.querySelectorAll('.exp-row').forEach(r => r.onclick = e => {
            if (e.target.closest('th')) return;
            r.classList.toggle('open');
            document.querySelector(`tr[data-di="${r.dataset.i}"]`).classList.toggle('show');
        });
    }
    prestData.sort((a, b) => b.pts - a.pts);
    renderPrestTable(prestData);
    document.querySelectorAll('#tbl-prest th[data-col]').forEach(th => th.onclick = () => sortTable('tbl-prest', prestData, th.dataset.col, th.dataset.type, renderPrestTable));
    document.getElementById('src-prest').oninput = e => {
        const s = e.target.value.toLowerCase();
        document.querySelectorAll('#tbl-prest tbody .exp-row').forEach(r => {
            const m = r.textContent.toLowerCase().includes(s);
            r.style.display = m ? '' : 'none';
            const d = document.querySelector(`tr[data-di="${r.dataset.i}"]`);
            if (d) { d.style.display = m ? '' : 'none'; if (!m) d.classList.remove('show'); }
        });
    };

    // Imposition section
    chartData('ch-imp', 'dl-imp', byImp, 'cse', 'Cat. ');
    document.getElementById('dl-imp-ratio').innerHTML = Object.entries(byImp).sort((a, b) => a[0] - b[0]).map(e => {
        const pO = (e[1].od / e[1].tot * 100).toFixed(0), pC = (e[1].cse / e[1].tot * 100).toFixed(0);
        return `<div class="data-row"><div class="data-row-left"><span class="badge badge-cyan">Cat ${e[0]}</span></div><div class="data-row-right"><div class="data-row-value">${pO}% OD / ${pC}% CSE</div><div class="data-row-extra">${e[1].n} dos • ${fmt(e[1].tot)} €</div></div></div>`;
    }).join('');

    let impData = Object.entries(byImp).map(([i, d]) => ({ imp: parseInt(i), n: d.n, od: d.od, cse: d.cse, tot: d.tot, pctOD: d.od / d.tot * 100, pctCSE: d.cse / d.tot * 100 }));
    function renderImpTable(data) {
        const tb = document.querySelector('#tbl-imp tbody'), tf = document.querySelector('#tbl-imp tfoot');
        tb.innerHTML = data.map(d => `<tr><td><span class="badge badge-emerald">Cat ${d.imp}</span></td><td class="num">${d.n}</td><td class="num">${fmt(d.od)}</td><td class="num">${fmt(d.cse)}</td><td class="num">${fmt(d.tot)}</td><td class="num">${d.pctOD.toFixed(1)}%</td><td class="num">${d.pctCSE.toFixed(1)}%</td></tr>`).join('');
        tf.innerHTML = `<tr style="font-weight:600;background:var(--bg-secondary)"><td>TOTAL</td><td class="num">${dos.length}</td><td class="num">${fmt(tOD)}</td><td class="num">${fmt(tCSE)}</td><td class="num">${fmt(tMont)}</td><td class="num">${(tOD / tMont * 100).toFixed(1)}%</td><td class="num">${(tCSE / tMont * 100).toFixed(1)}%</td></tr>`;
    }
    renderImpTable(impData);
    document.querySelectorAll('#tbl-imp th[data-col]').forEach(th => th.onclick = () => sortTable('tbl-imp', impData, th.dataset.col, th.dataset.type, renderImpTable));

    // Data section filters
    [...new Set(dos.map(d => d["Catégorie"]))].sort().forEach(c => document.getElementById('flt-cat').innerHTML += `<option value="${c}">${c}</option>`);
    [...new Set(dos.map(d => d["Code court de la prestation"]))].sort().forEach(p => document.getElementById('flt-prest').innerHTML += `<option value="${p}">${(p || '').toString().trim()}</option>`);
    [...new Set(dos.map(d => d["Catégorie d'imposition OD 2026"]))].sort((a, b) => a - b).forEach(i => document.getElementById('flt-imp').innerHTML += `<option value="${i}">Cat ${i}</option>`);

    let filteredDos = [...dos];
    function renderDosTable(data) {
        document.getElementById('cnt-dos').textContent = data.length;
        document.querySelector('#tbl-dos tbody').innerHTML = data.map(d => `<tr><td>${d["Numéro du dossier"]}</td><td><strong>${d["Nom bénéficiaire"]}</strong> ${d["Prénom bénéficiaire"]}</td><td style="font-size:.75rem">${d["Catégorie"]}</td><td><span class="badge badge-blue">${(d["Code court de la prestation"] || '').toString().trim()}</span></td><td><span class="badge badge-amber">${d["Catégorie d'imposition OD 2026"]}</span></td><td style="font-size:.75rem">${d["Date de début"]} → ${d["Date de fin"]}</td><td class="num">${fmt(d["Part OD"])}</td><td class="num">${fmt(d["Part CSE"])}</td><td class="num"><strong>${fmt(d["Montant total"])}</strong></td><td class="num">${fmt(d["Points imputés au dossier"])}</td><td class="num" style="color:var(--accent-orange)">${fmt(d.ctrlEval || 0)}</td></tr>`).join('');
    }

    function filterAndRenderDos() {
        let f = [...dos];
        const c = document.getElementById('flt-cat').value, p = document.getElementById('flt-prest').value, i = document.getElementById('flt-imp').value, s = document.getElementById('src-dos').value.toLowerCase();
        if (c) f = f.filter(d => d["Catégorie"] === c);
        if (p) f = f.filter(d => d["Code court de la prestation"] === p);
        if (i) f = f.filter(d => d["Catégorie d'imposition OD 2026"] == i);
        if (s) f = f.filter(d => (d["Nom bénéficiaire"] + ' ' + d["Prénom bénéficiaire"]).toLowerCase().includes(s));
        filteredDos = f;
        renderDosTable(f);
    }

    ['flt-cat', 'flt-prest', 'flt-imp'].forEach(id => document.getElementById(id).onchange = filterAndRenderDos);
    document.getElementById('src-dos').oninput = filterAndRenderDos;
    renderDosTable(dos);

    document.querySelectorAll('#tbl-dos th[data-col]').forEach(th => {
        th.onclick = () => {
            const col = th.dataset.col, type = th.dataset.type;
            const allTh = document.querySelectorAll('#tbl-dos th');
            const currentDir = th.classList.contains('sort-asc') ? 'asc' : th.classList.contains('sort-desc') ? 'desc' : 'none';
            allTh.forEach(t => t.classList.remove('sort-asc', 'sort-desc'));
            let newDir = currentDir === 'asc' ? 'desc' : 'asc';
            th.classList.add('sort-' + newDir);
            const colMap = { num: "Numéro du dossier", nom: d => d["Nom bénéficiaire"] + ' ' + d["Prénom bénéficiaire"], cat: "Catégorie", prest: "Code court de la prestation", imp: "Catégorie d'imposition OD 2026", date: "Date de début", od: "Part OD", cse: "Part CSE", tot: "Montant total", pts: "Points imputés au dossier", ctrl: "ctrlEval" };
            filteredDos.sort((a, b) => {
                let vA = typeof colMap[col] === 'function' ? colMap[col](a) : a[colMap[col]];
                let vB = typeof colMap[col] === 'function' ? colMap[col](b) : b[colMap[col]];
                if (type === 'num') { vA = parseFloat(vA) || 0; vB = parseFloat(vB) || 0; return newDir === 'asc' ? vA - vB : vB - vA; }
                else { vA = String(vA || '').toLowerCase(); vB = String(vB || '').toLowerCase(); return newDir === 'asc' ? vA.localeCompare(vB) : vB.localeCompare(vA); }
            });
            renderDosTable(filteredDos);
        };
    });

    // Control section
    let ctrlData = dos.filter(d => Math.abs(d["Points imputés au dossier"] - (d.ctrlEval || 0)) > 0.01 && (d.ctrlEval || 0) > 0).map(d => ({
        num: d["Numéro du dossier"],
        nom: d["Nom bénéficiaire"] + ' ' + d["Prénom bénéficiaire"],
        prest: (d["Code court de la prestation"] || '').toString().trim(),
        imp: d["Points imputés au dossier"],
        ctrl: d.ctrlEval || 0,
        ecart: d["Points imputés au dossier"] - (d.ctrlEval || 0),
        statut: d["Points imputés au dossier"] > (d.ctrlEval || 0) ? 'Excédent' : 'Déficit'
    }));
    const totEcart = ctrlData.reduce((s, d) => s + Math.abs(d.ecart), 0);
    const conf = dos.length - ctrlData.length;
    document.getElementById('k-ecart').textContent = ctrlData.length;
    document.getElementById('k-ecart-tot').textContent = fmt(totEcart);
    document.getElementById('k-conf').textContent = conf;

    function renderCtrlTable(data) {
        document.querySelector('#tbl-ctrl tbody').innerHTML = data.length ? data.map(d =>
            `<tr><td>${d.num}</td><td><strong>${d.nom}</strong></td><td><span class="badge badge-blue">${d.prest}</span></td><td class="num">${fmt(d.imp)}</td><td class="num">${fmt(d.ctrl)}</td><td class="num ${d.ecart > 0 ? 'positive' : 'negative'}">${d.ecart > 0 ? '+' : ''}${fmt(d.ecart)}</td><td><span class="badge ${d.ecart > 0 ? 'badge-emerald' : 'badge-rose'}">${d.statut}</span></td></tr>`
        ).join('') : '<tr><td colspan="7" style="text-align:center;color:var(--text-muted)">Aucun écart</td></tr>';
    }
    ctrlData.sort((a, b) => Math.abs(b.ecart) - Math.abs(a.ecart));
    renderCtrlTable(ctrlData);
    document.querySelectorAll('#tbl-ctrl th[data-col]').forEach(th => th.onclick = () => sortTable('tbl-ctrl', ctrlData, th.dataset.col, th.dataset.type, renderCtrlTable));
}
