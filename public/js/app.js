let rawData = [];
let currentFiltered = [];
let timeChartInstance = null;
let clientChartInstance = null;

function escapeHtml(str) {
    return String(str == null ? '' : str).replace(/[&<>"']/g, function (c) {
        return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
}

function cleanNumber(val) {
    if (val === null || val === undefined || val === '') return 0;
    if (typeof val === 'number') return isFinite(val) ? val : 0;
    if (val instanceof Date) return 0;

    let str = String(val).trim();
    if (!str || str === '-' || str.toUpperCase() === 'N/A') return 0;

    str = str.replace(/[^\d.,\-]/g, '');
    if (!str || str === '-') return 0;

    const lastComma = str.lastIndexOf(',');
    const lastDot = str.lastIndexOf('.');

    if (lastComma > -1 && lastDot > -1) {
        if (lastComma > lastDot) {
            str = str.replace(/\./g, '').replace(/,/g, '.');
        } else {
            str = str.replace(/,/g, '');
        }
    } else if (lastComma > -1) {
        const parts = str.split(',');
        const esMiles = parts.length > 2 ||
            (parts.length === 2 && parts[1].length === 3 && parts[0].length > 0 && parts[0].length <= 3);
        str = esMiles ? str.replace(/,/g, '') : str.replace(',', '.');
    } else if (lastDot > -1) {
        const parts = str.split('.');
        if (parts.length > 2) str = str.replace(/\./g, '');
    }

    const num = parseFloat(str);
    return isNaN(num) ? 0 : num;
}

function formatDate(val) {
    if (val === null || val === undefined || val === '') return '';
    if (val instanceof Date) {
        if (isNaN(val.getTime())) return '';
        const y = val.getFullYear();
        const m = String(val.getMonth() + 1).padStart(2, '0');
        const d = String(val.getDate()).padStart(2, '0');
        return `${y}-${m}-${d}`;
    }
    if (typeof val === 'number') {
        const parsed = XLSX.SSF.parse_date_code(val);
        if (parsed) {
            return `${parsed.y}-${String(parsed.m).padStart(2, '0')}-${String(parsed.d).padStart(2, '0')}`;
        }
        return '';
    }
    const str = String(val).trim();
    if (!str) return '';

    let m = str.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
    if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;

    m = str.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/);
    if (m) {
        let y = m[3];
        if (y.length === 2) y = '20' + y;
        return `${y}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
    }
    return str.substring(0, 10);
}

function displayDate(iso) {
    if (!iso) return '';
    const parts = iso.split('-');
    if (parts.length !== 3) return iso;
    return `${parts[2]}/${parts[1]}/${parts[0]}`;
}

function formatCurrency(val) {
    const n = isFinite(val) ? val : 0;
    return '$' + n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function formatNumber(val) {
    const n = isFinite(val) ? val : 0;
    return n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

/* ============================================================
   CONEXION CON LA API SQLITE
   ============================================================ */
async function loadDataFromSQL() {
    try {
        const res = await fetch('/api/ventas');
        if (!res.ok) throw new Error('No se pudo conectar con el servidor SQL.');
        rawData = await res.json();
        filterData();
    } catch (err) {
        console.error(err);
        document.getElementById('rowCountLabel').innerText = 'Error al conectar con SQL';
    }
}

/* ============================================================
   IMPORTACION DE EXCEL A SQLITE
   ============================================================ */
function detectHeader(rows) {
    const aliases = {
        fecha_pago: ['fecha de pago', 'fecha pago'],
        fecha: ['fecha factura', 'fecha de factura', 'fecha', 'date', 'dia'],
        factura: ['serie', 'factura', 'nro factura', 'nro. factura', 'numero', 'nro', 'num', 'invoice'],
        cliente: ['denominacion', 'denominación', 'cliente', 'razon social', 'razón social', 'nombre'],
        precio: ['precio', 'p/u', 'precio unitario', 'precio kilo', 'precio x kilo'],
        monto_indexado_usd: ['monto indexado $', 'monto indexado usd', 'indexado $'],
        monto_indexado_bs: ['monto indexado bs', 'indexado bs'],
        monto_usd: ['monto en $', 'monto usd', 'monto ($)', 'monto $', 'usd', 'dolar', 'dólares', 'total usd'],
        monto_bs: ['monto bs', 'monto (bs)', 'total bs', 'bolivar', 'bolívar', 'bolivares'],
        kgs: ['kgs', 'kilos', 'kg', 'peso', 'cantidad'],
        ref_mov: ['ref. o mov.', 'ref', 'referencia', 'movimiento'],
        monto_pagado: ['monto pagado', 'pagado'],
        tasa_bcv: ['tasa bcv', 'tasa bcv2', 'bcv', 'tasa'],
        comision_1: ['comision', 'comisiones', '3,5%', '3.5%', '1,5%', '1.5%'],
        comision_2: ['comision', 'comisiones', '3,5%', '3.5%', '0,5%', '0.5%']
    };

    const normalize = s => String(s || '').toLowerCase()
        .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
        .replace(/\s+/g, ' ').trim();

    const orden = [
        'fecha_pago', 'fecha', 'factura', 'cliente', 'precio',
        'monto_indexado_usd', 'monto_indexado_bs', 'monto_usd', 'monto_bs',
        'kgs', 'ref_mov', 'monto_pagado', 'tasa_bcv', 'comision_1', 'comision_2'
    ];

    for (let i = 0; i < Math.min(rows.length, 20); i++) {
        const row = rows[i];
        if (!row || row.length < 3) continue;

        const map = {};
        row.forEach((cell, idx) => {
            const text = normalize(cell);
            if (!text) return;
            for (const key of orden) {
                if (map[key] !== undefined) continue;
                if (aliases[key].some(a => text === a || text.includes(a))) {
                    map[key] = idx;
                    return;
                }
            }
        });

        if (map.fecha !== undefined && map.cliente !== undefined && Object.keys(map).length >= 4) {
            return { rowIndex: i, map };
        }
    }
    return null;
}

function handleFileUpload(event) {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = async function (e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array', cellDates: true });
            if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
                alert('El archivo no contiene hojas de cálculo.');
                return;
            }

            const worksheet = workbook.Sheets[workbook.SheetNames[0]];
            const jsonRows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });
            if (jsonRows.length < 2) {
                alert('El archivo no contiene suficientes datos.');
                return;
            }

            const headerInfo = detectHeader(jsonRows);
            let map, dataStart;

            if (headerInfo) {
                map = headerInfo.map;
                dataStart = headerInfo.rowIndex + 1;
            } else {
                map = { fecha: 0, factura: 1, cliente: 2, kgs: 3, precio: 4, monto_bs: 5, monto_usd: 6 };
                dataStart = 1;
            }

            const getVal = (row, key) => (map[key] !== undefined && row[map[key]] !== undefined ? row[map[key]] : undefined);
            const registros = [];

            for (let i = dataStart; i < jsonRows.length; i++) {
                const r = jsonRows[i];
                if (!r || r.length === 0) continue;

                const fecha = formatDate(getVal(r, 'fecha'));
                const cliente = String(getVal(r, 'cliente') || '').trim();

                if (!fecha || !cliente) continue;
                if (cliente.toUpperCase().includes('DENOMINACION COMERCIAL')) continue;

                const montoUsd = cleanNumber(getVal(r, 'monto_usd'));
                let com1 = cleanNumber(getVal(r, 'comision_1'));
                let com2 = cleanNumber(getVal(r, 'comision_2'));
                if (com1 === 0 && montoUsd > 0) com1 = Number((montoUsd * 0.035).toFixed(2));
                if (com2 === 0 && montoUsd > 0) com2 = Number((montoUsd * 0.035).toFixed(2));

                registros.push({
                    fecha,
                    factura: String(getVal(r, 'factura') || '').trim(),
                    cliente,
                    precio: cleanNumber(getVal(r, 'precio')),
                    kgs: cleanNumber(getVal(r, 'kgs')),
                    monto_bs: cleanNumber(getVal(r, 'monto_bs')),
                    monto_usd: montoUsd,
                    fecha_pago: formatDate(getVal(r, 'fecha_pago')),
                    ref_mov: String(getVal(r, 'ref_mov') || '').trim(),
                    monto_pagado: cleanNumber(getVal(r, 'monto_pagado')),
                    monto_indexado_bs: cleanNumber(getVal(r, 'monto_indexado_bs')),
                    tasa_bcv: cleanNumber(getVal(r, 'tasa_bcv')),
                    monto_indexado_usd: cleanNumber(getVal(r, 'monto_indexado_usd')),
                    comision_1: com1,
                    comision_2: com2
                });
            }

            if (registros.length === 0) {
                alert('No se pudieron extraer transacciones válidas del archivo.');
                return;
            }

            let reemplazar = false;
            if (rawData.length > 0) {
                reemplazar = confirm(
                    `Se detectaron ${registros.length} registros en "${file.name}".\n\n` +
                    `¿Deseas REEMPLAZAR los datos actuales de SQLite?\n` +
                    `- Aceptar: Reemplaza todo con este Excel.\n` +
                    `- Cancelar: Agrega los nuevos registros sin borrar los existentes.`
                );
            }

            const resp = await fetch('/api/ventas/importar', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ registros, reemplazar })
            });

            const result = await resp.json();
            if (!resp.ok) throw new Error(result.error || 'Error al importar.');

            await loadDataFromSQL();
            alert(result.mensaje);
        } catch (err) {
            console.error(err);
            alert('Error al procesar el archivo: ' + err.message);
        } finally {
            event.target.value = '';
        }
    };
    reader.readAsArrayBuffer(file);
}

/* ============================================================
   MODALES: NUEVA FACTURA, EDITAR PAGO Y ELIMINAR
   ============================================================ */
function openNewModal() {
    document.getElementById('newInvoiceForm').reset();
    document.getElementById('newFecha').value = new Date().toISOString().split('T')[0];
    document.getElementById('newModal').classList.add('active');
}

function autoCalcNewCommissions() {
    const usd = parseFloat(document.getElementById('newMontoUsd').value) || 0;
    const com = (usd * 0.035).toFixed(2);
    document.getElementById('newCom1').value = com;
    document.getElementById('newCom2').value = com;
}

async function saveNewInvoice(e) {
    e.preventDefault();
    const payload = {
        fecha: document.getElementById('newFecha').value,
        factura: document.getElementById('newFactura').value,
        cliente: document.getElementById('newCliente').value,
        precio: parseFloat(document.getElementById('newPrecio').value) || 0,
        kgs: parseFloat(document.getElementById('newKgs').value) || 0,
        monto_bs: parseFloat(document.getElementById('newMontoBs').value) || 0,
        monto_usd: parseFloat(document.getElementById('newMontoUsd').value) || 0,
        comision_1: parseFloat(document.getElementById('newCom1').value) || 0,
        comision_2: parseFloat(document.getElementById('newCom2').value) || 0
    };

    try {
        const res = await fetch('/api/ventas', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(payload)
        });
        if (!res.ok) throw new Error('Error al guardar factura.');
        closeModal('newModal');
        await loadDataFromSQL();
    } catch (err) {
        alert(err.message);
    }
}

function openEditModal(id) {
    const item = rawData.find(x => x.id === id);
    if (!item) return;

    document.getElementById('editId').value = item.id;
    document.getElementById('editSubtitle').innerText = `Factura N° ${item.factura} — ${item.cliente} ($${formatNumber(item.monto_usd)})`;
    document.getElementById('editFechaPago').value = item.fecha_pago || '';
    document.getElementById('editRefMov').value = item.ref_mov || '';
    document.getElementById('editMontoPagado').value = item.monto_pagado || 0;
    document.getElementById('editMontoIndexBs').value = item.monto_indexado_bs || 0;
    document.getElementById('editTasaBcv').value = item.tasa_bcv || 0;
    document.getElementById('editMontoIndexUsd').value = item.monto_indexado_usd || 0;
    document.getElementById('editCom1').value = item.comision_1 || 0;
    document.getElementById('editCom2').value = item.comision_2 || 0;

    document.getElementById('editModal').classList.add('active');
}

async function savePaymentUpdate(e) {
    e.preventDefault();
    const id = document.getElementById('editId').value;
    const payload = {
        fecha_pago: document.getElementById('editFechaPago').value,
        ref_mov: document.getElementById('editRefMov').value,
        monto_pagado: parseFloat(document.getElementById('editMontoPagado').value) || 0,
        monto_indexado_bs: parseFloat(document.getElementById('editMontoIndexBs').value) || 0,
        tasa_bcv: parseFloat(document.getElementById('editTasaBcv').value) || 0,
        monto_indexado_usd: parseFloat(document.getElementById('editMontoIndexUsd').value) || 0,
        comision_1: parseFloat(document.getElementById('editCom1').value) || 0,
        comision_2: parseFloat(document.getElementById('editCom2').value) || 0
    };

    try {
        const res = await fetch(`/api/ventas/${id}`, {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(payload)
        });
        if (!res.ok) throw new Error('Error al actualizar el pago.');
        closeModal('editModal');
        await loadDataFromSQL();
    } catch (err) {
        alert(err.message);
    }
}

async function deleteInvoice(id, factura) {
    if (!confirm(`¿Seguro que deseas eliminar la factura N° ${factura} de la base de datos?`)) return;
    try {
        const res = await fetch(`/api/ventas/${id}`, { method: 'DELETE' });
        if (!res.ok) throw new Error('No se pudo eliminar el registro.');
        await loadDataFromSQL();
    } catch (err) {
        alert(err.message);
    }
}

function closeModal(modalId) {
    document.getElementById(modalId).classList.remove('active');
}

/* ============================================================
   FILTROS, KPIS, TABLA Y GRAFICOS
   ============================================================ */
function resetFilters() {
    document.getElementById('searchClient').value = '';
    document.getElementById('dateFrom').value = '';
    document.getElementById('dateTo').value = '';
    filterData();
}

function filterData() {
    const searchVal = document.getElementById('searchClient').value.trim().toLowerCase();
    const dateFrom = document.getElementById('dateFrom').value;
    const dateTo = document.getElementById('dateTo').value;

    currentFiltered = rawData.filter(item => {
        if (searchVal && !item.cliente.toLowerCase().includes(searchVal)) return false;
        if (dateFrom && item.fecha && item.fecha < dateFrom) return false;
        if (dateTo && item.fecha && item.fecha > dateTo) return false;
        return true;
    });

    updateKPIs(currentFiltered);
    updateTable(currentFiltered);
    updateCharts(currentFiltered);
}

function updateKPIs(data) {
    let totalUSD = 0, totalKgs = 0, totalCommissions = 0;
    data.forEach(item => {
        totalUSD += item.monto_usd;
        totalKgs += item.kgs;
        totalCommissions += (item.comision_1 + item.comision_2);
    });

    document.getElementById('kpiTotalUSD').innerText = formatCurrency(totalUSD);
    document.getElementById('kpiTotalKgs').innerText = formatNumber(totalKgs) + ' Kgs';
    document.getElementById('kpiCount').innerText = data.length;
    document.getElementById('kpiTotalCommissions').innerText = formatCurrency(totalCommissions);
    document.getElementById('rowCountLabel').innerText = `Mostrando ${data.length} de ${rawData.length} registros`;
}

function updateTable(data) {
    const tbody = document.getElementById('tableBody');
    const tfoot = document.getElementById('tableFoot');
    tbody.innerHTML = '';
    tfoot.innerHTML = '';

    if (data.length === 0) {
        tbody.innerHTML = `<tr class="empty-row"><td colspan="16">No hay registros en SQLite. Importa tu archivo Excel arriba o registra una nueva factura.</td></tr>`;
        return;
    }

    const sorted = [...data].sort((a, b) => (b.fecha || '').localeCompare(a.fecha || ''));
    let sumKgs = 0, sumBs = 0, sumUsd = 0, sumPagado = 0, sumIndexBs = 0, sumIndexUsd = 0, sumCom1 = 0, sumCom2 = 0;

    const fragment = document.createDocumentFragment();
    sorted.forEach(item => {
        sumKgs += item.kgs;
        sumBs += item.monto_bs;
        sumUsd += item.monto_usd;
        sumPagado += item.monto_pagado;
        sumIndexBs += item.monto_indexado_bs;
        sumIndexUsd += item.monto_indexado_usd;
        sumCom1 += item.comision_1;
        sumCom2 += item.comision_2;

        const tr = document.createElement('tr');
        tr.innerHTML = `
            <td>
                <button class="btn-icon btn-edit" title="Registrar/Editar Pago" onclick="openEditModal(${item.id})"><i class="fa-solid fa-pen"></i></button>
                <button class="btn-icon btn-delete" title="Eliminar" onclick="deleteInvoice(${item.id}, '${escapeHtml(item.factura)}')"><i class="fa-solid fa-trash"></i></button>
            </td>
            <td>${escapeHtml(displayDate(item.fecha))}</td>
            <td><b>${escapeHtml(item.factura)}</b></td>
            <td>${escapeHtml(item.cliente)}</td>
            <td>${escapeHtml(formatNumber(item.precio))}</td>
            <td>${escapeHtml(formatNumber(item.kgs))}</td>
            <td>${escapeHtml(formatNumber(item.monto_bs))}</td>
            <td><b>${escapeHtml(formatCurrency(item.monto_usd))}</b></td>
            <td>${escapeHtml(displayDate(item.fecha_pago))}</td>
            <td>${escapeHtml(item.ref_mov)}</td>
            <td>${escapeHtml(formatNumber(item.monto_pagado))}</td>
            <td>${escapeHtml(formatNumber(item.monto_indexado_bs))}</td>
            <td>${escapeHtml(formatNumber(item.tasa_bcv))}</td>
            <td>${escapeHtml(formatCurrency(item.monto_indexado_usd))}</td>
            <td><span class="badge badge-success">${escapeHtml(formatCurrency(item.comision_1))}</span></td>
            <td><span class="badge badge-success">${escapeHtml(formatCurrency(item.comision_2))}</span></td>
        `;
        fragment.appendChild(tr);
    });
    tbody.appendChild(fragment);

    tfoot.innerHTML = `
        <tr>
            <td colspan="5" style="text-align: right;"><b>TOTALES:</b></td>
            <td><b>${formatNumber(sumKgs)} Kgs</b></td>
            <td><b>${formatNumber(sumBs)} Bs</b></td>
            <td><b>${formatCurrency(sumUsd)}</b></td>
            <td colspan="2"></td>
            <td><b>${formatNumber(sumPagado)}</b></td>
            <td><b>${formatNumber(sumIndexBs)}</b></td>
            <td>-</td>
            <td><b>${formatCurrency(sumIndexUsd)}</b></td>
            <td><b>${formatCurrency(sumCom1)}</b></td>
            <td><b>${formatCurrency(sumCom2)}</b></td>
        </tr>
    `;
}

function updateCharts(data) {
    const timeMap = {};
    data.forEach(item => {
        if (!item.fecha) return;
        timeMap[item.fecha] = (timeMap[item.fecha] || 0) + item.monto_usd;
    });
    const sortedDates = Object.keys(timeMap).sort();
    const timeValues = sortedDates.map(d => timeMap[d]);

    const ctxTime = document.getElementById('timeChart').getContext('2d');
    if (timeChartInstance) timeChartInstance.destroy();
    timeChartInstance = new Chart(ctxTime, {
        type: 'line',
        data: {
            labels: sortedDates,
            datasets: [{
                label: 'Ventas ($)',
                data: timeValues,
                borderColor: '#4f46e5',
                backgroundColor: 'rgba(79, 70, 229, 0.08)',
                fill: true,
                tension: 0.35,
                pointRadius: 4,
                pointHoverRadius: 6,
                borderWidth: 3
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: { legend: { display: false } },
            scales: {
                y: { grid: { color: '#f1f5f9' }, beginAtZero: true },
                x: { grid: { display: false } }
            }
        }
    });

    const clientMap = {};
    data.forEach(item => {
        if (!item.cliente) return;
        clientMap[item.cliente] = (clientMap[item.cliente] || 0) + item.monto_usd;
    });

    const sortedClients = Object.entries(clientMap)
        .sort((a, b) => b[1] - a[1])
        .slice(0, 5);

    const clientLabels = sortedClients.map(c => c[0].length > 22 ? c[0].substring(0, 22) + '…' : c[0]);
    const clientValues = sortedClients.map(c => c[1]);

    const ctxClient = document.getElementById('clientChart').getContext('2d');
    if (clientChartInstance) clientChartInstance.destroy();
    clientChartInstance = new Chart(ctxClient, {
        type: 'bar',
        data: {
            labels: clientLabels,
            datasets: [{
                label: 'Ventas ($)',
                data: clientValues,
                backgroundColor: ['#4f46e5', '#10b981', '#f59e0b', '#8b5cf6', '#ec4899'],
                borderRadius: 8
            }]
        },
        options: {
            indexAxis: 'y',
            responsive: true,
            maintainAspectRatio: false,
            plugins: { legend: { display: false } },
            scales: {
                x: { grid: { color: '#f1f5f9' }, beginAtZero: true },
                y: { grid: { display: false } }
            }
        }
    });
}

function exportToExcel() {
    const ws_data = [
        ['Fecha Factura', 'Factura N°', 'Cliente', 'Precio x Kilo', 'Kilos', 'Monto Bs', 'Monto ($)', 'Fecha de Pago', 'Ref. o Mov.', 'Monto Pagado', 'Monto Indexado Bs', 'Tasa BCV', 'Monto Indexado $', '3,5% Comisión 1', '3,5% Comisión 2']
    ];

    currentFiltered.forEach(item => {
        ws_data.push([
            item.fecha, item.factura, item.cliente, item.precio, item.kgs, item.monto_bs, item.monto_usd,
            item.fecha_pago, item.ref_mov, item.monto_pagado, item.monto_indexado_bs, item.tasa_bcv,
            item.monto_indexado_usd, item.comision_1, item.comision_2
        ]);
    });

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(ws_data);
    XLSX.utils.book_append_sheet(wb, ws, 'Reporte Ventas SQL');
    XLSX.writeFile(wb, 'Dashboard_Ventas_SQL.xlsx');
}

document.addEventListener('DOMContentLoaded', loadDataFromSQL);
