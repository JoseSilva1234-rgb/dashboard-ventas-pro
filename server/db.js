const sqlite3 = require('sqlite3').verbose();
const path = require('path');
const fs = require('fs');

const dbPath = path.join(__dirname, '..', 'database', 'ventas.db');
const schemaPath = path.join(__dirname, '..', 'database', 'schema.sql');

const db = new sqlite3.Database(dbPath, (err) => {
    if (err) {
        console.error('Error al conectar con SQLite:', err.message);
    } else {
        console.log('Conectado a la base de datos SQLite (database/ventas.db)');
        const schema = fs.readFileSync(schemaPath, 'utf8');
        db.exec(schema, (execErr) => {
            if (execErr) {
                console.error('Error al inicializar tablas:', execErr.message);
            } else {
                console.log('Tablas verificadas/creadas correctamente.');
            }
        });
    }
});

module.exports = db;
