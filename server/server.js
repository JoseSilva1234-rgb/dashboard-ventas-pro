const express = require('express');
const cors = require('cors');
const path = require('path');
const os = require('os');
const db = require('./db');

const app = express();
const PORT = process.env.PORT || 3000;

app.use(cors());
app.use(express.json({ limit: '15mb' }));
app.use(express.static(path.join(__dirname, '..', 'public')));

function dbRun(sql, params = []) {
    return new Promise((resolve, reject) => {
        db.run(sql, params, function (err) {
            if (err) return reject(err);
            resolve(this);
        });
    });
}

function dbGet(sql, params = []) {
    return new Promise((resolve, reject) => {
        db.get(sql, params, (err, row) => {
            if (err) return reject(err);
            resolve(row);
        });
    });
}

function dbAll(sql, params = []) {
    return new Promise((resolve, reject) => {
        db.all(sql, params, (err, rows) => {
            if (err) return reject(err);
            resolve(rows);
        });
    });
}

async function obtenerOCrearCliente(nombre) {
    const limpio = String(nombre || '').trim().toUpperCase();
    const existente = await dbGet('SELECT id_cliente FROM clientes WHERE nombre_comercial = ?', [limpio]);
    if (existente) return existente.id_cliente;
    const res = await dbRun('INSERT INTO clientes (nombre_comercial) VALUES (?)', [limpio]);
    return res.lastID;
}

// 1. OBTENER TODAS LAS VENTAS
app.get('/api/ventas', async (req, res) => {
    try {
        const sql = `
            SELECT
                f.id_factura AS id,
                f.fecha_factura AS fecha,
                f.numero_factura AS factura,
                c.nombre_comercial AS cliente,
                f.precio_kilo AS precio,
                f.kgs,
                f.monto_bs,
                f.monto_usd,
                f.fecha_pago,
                f.ref_mov,
                f.monto_pagado,
                f.monto_indexado_bs,
                f.tasa_bcv,
                f.monto_indexado_usd,
                f.comision_1,
                f.comision_2
            FROM facturas f
            INNER JOIN clientes c ON f.id_cliente = c.id_cliente
            ORDER BY f.fecha_factura DESC, f.id_factura DESC
        `;
        const rows = await dbAll(sql);
        res.json(rows);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// 2. CREAR UNA NUEVA FACTURA
app.post('/api/ventas', async (req, res) => {
    try {
        const d = req.body;
        if (!d.fecha || !d.cliente) {
            return res.status(400).json({ error: 'La fecha y el cliente son obligatorios.' });
        }
        const idCliente = await obtenerOCrearCliente(d.cliente);
        const montoUsd = Number(d.monto_usd) || 0;
        const com1 = d.comision_1 !== undefined && d.comision_1 !== '' ? Number(d.comision_1) : Number((montoUsd * 0.035).toFixed(2));
        const com2 = d.comision_2 !== undefined && d.comision_2 !== '' ? Number(d.comision_2) : Number((montoUsd * 0.035).toFixed(2));

        const sql = `
            INSERT INTO facturas (
                numero_factura, fecha_factura, id_cliente, precio_kilo, kgs,
                monto_bs, monto_usd, fecha_pago, ref_mov, monto_pagado,
                monto_indexado_bs, tasa_bcv, monto_indexado_usd, comision_1, comision_2
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        `;
        const params = [
            String(d.factura || '').trim(),
            String(d.fecha || '').trim(),
            idCliente,
            Number(d.precio) || 0,
            Number(d.kgs) || 0,
            Number(d.monto_bs) || 0,
            montoUsd,
            String(d.fecha_pago || '').trim(),
            String(d.ref_mov || '').trim(),
            Number(d.monto_pagado) || 0,
            Number(d.monto_indexado_bs) || 0,
            Number(d.tasa_bcv) || 0,
            Number(d.monto_indexado_usd) || 0,
            com1,
            com2
        ];

        const result = await dbRun(sql, params);
        res.status(201).json({ mensaje: 'Factura registrada correctamente.', id: result.lastID });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// 3. IMPORTACION MASIVA DESDE EXCEL A SQLITE
app.post('/api/ventas/importar', async (req, res) => {
    const { registros, reemplazar } = req.body;
    if (!Array.isArray(registros) || registros.length === 0) {
        return res.status(400).json({ error: 'No se recibieron registros validos.' });
    }

    try {
        await dbRun('BEGIN TRANSACTION');

        if (reemplazar) {
            await dbRun('DELETE FROM facturas');
        }

        let insertados = 0;
        for (const d of registros) {
            if (!d.fecha || !d.cliente) continue;
            const idCliente = await obtenerOCrearCliente(d.cliente);
            const montoUsd = Number(d.monto_usd) || 0;
            const com1 = Number(d.comision_1) > 0 ? Number(d.comision_1) : Number((montoUsd * 0.035).toFixed(2));
            const com2 = Number(d.comision_2) > 0 ? Number(d.comision_2) : Number((montoUsd * 0.035).toFixed(2));

            await dbRun(
                `INSERT INTO facturas (
                    numero_factura, fecha_factura, id_cliente, precio_kilo, kgs,
                    monto_bs, monto_usd, fecha_pago, ref_mov, monto_pagado,
                    monto_indexado_bs, tasa_bcv, monto_indexado_usd, comision_1, comision_2
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
                [
                    String(d.factura || '').trim(),
                    String(d.fecha || '').trim(),
                    idCliente,
                    Number(d.precio) || 0,
                    Number(d.kgs) || 0,
                    Number(d.monto_bs) || 0,
                    montoUsd,
                    String(d.fecha_pago || '').trim(),
                    String(d.ref_mov || '').trim(),
                    Number(d.monto_pagado) || 0,
                    Number(d.monto_indexado_bs) || 0,
                    Number(d.tasa_bcv) || 0,
                    Number(d.monto_indexado_usd) || 0,
                    com1,
                    com2
                ]
            );
            insertados++;
        }

        await dbRun('COMMIT');
        res.json({ mensaje: `Se importaron ${insertados} registros a la base de datos SQLite.` });
    } catch (error) {
        await dbRun('ROLLBACK').catch(() => {});
        res.status(500).json({ error: error.message });
    }
});

// 4. ACTUALIZAR PAGO / DATOS DE UNA FACTURA
app.put('/api/ventas/:id', async (req, res) => {
    try {
        const { id } = req.params;
        const d = req.body;
        const sql = `
            UPDATE facturas SET
                fecha_pago = ?,
                ref_mov = ?,
                monto_pagado = ?,
                monto_indexado_bs = ?,
                tasa_bcv = ?,
                monto_indexado_usd = ?,
                comision_1 = ?,
                comision_2 = ?
            WHERE id_factura = ?
        `;
        const params = [
            String(d.fecha_pago || '').trim(),
            String(d.ref_mov || '').trim(),
            Number(d.monto_pagado) || 0,
            Number(d.monto_indexado_bs) || 0,
            Number(d.tasa_bcv) || 0,
            Number(d.monto_indexado_usd) || 0,
            Number(d.comision_1) || 0,
            Number(d.comision_2) || 0,
            id
        ];

        await dbRun(sql, params);
        res.json({ mensaje: 'Registro actualizado correctamente.' });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// 5. ELIMINAR UNA FACTURA
app.delete('/api/ventas/:id', async (req, res) => {
    try {
        await dbRun('DELETE FROM facturas WHERE id_factura = ?', [req.params.id]);
        res.json({ mensaje: 'Registro eliminado correctamente.' });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

function getLocalIP() {
    const interfaces = os.networkInterfaces();
    for (const name of Object.keys(interfaces)) {
        for (const iface of interfaces[name]) {
            if (iface.family === 'IPv4' && !iface.internal) {
                return iface.address;
            }
        }
    }
    return 'localhost';
}

app.listen(PORT, '0.0.0.0', () => {
    const ip = getLocalIP();
    console.log('====================================================');
    console.log(`Servidor corriendo en PC:      http://localhost:${PORT}`);
    console.log(`Acceso desde tu celular Wi-Fi: http://${ip}:${PORT}`);
    console.log('====================================================');
});
