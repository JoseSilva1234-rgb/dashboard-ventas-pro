PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS clientes (
    id_cliente INTEGER PRIMARY KEY AUTOINCREMENT,
    nombre_comercial TEXT NOT NULL UNIQUE,
    fecha_registro DATETIME DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS facturas (
    id_factura INTEGER PRIMARY KEY AUTOINCREMENT,
    numero_factura TEXT NOT NULL,
    fecha_factura TEXT NOT NULL,
    id_cliente INTEGER NOT NULL,
    precio_kilo REAL DEFAULT 0,
    kgs REAL DEFAULT 0,
    monto_bs REAL DEFAULT 0,
    monto_usd REAL DEFAULT 0,
    fecha_pago TEXT DEFAULT '',
    ref_mov TEXT DEFAULT '',
    monto_pagado REAL DEFAULT 0,
    monto_indexado_bs REAL DEFAULT 0,
    tasa_bcv REAL DEFAULT 0,
    monto_indexado_usd REAL DEFAULT 0,
    comision_1 REAL DEFAULT 0,
    comision_2 REAL DEFAULT 0,
    FOREIGN KEY (id_cliente) REFERENCES clientes(id_cliente)
);
