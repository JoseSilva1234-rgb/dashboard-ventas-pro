# Dashboard Gerencial de Ventas (HTML, CSS, JavaScript + SQLite)

Proyecto completo conectado a base de datos **SQLite** para gestionar facturas, clientes, pagos, tasa BCV y comisiones del **3,5%**.

## Requisitos previos
- Tener instalado **Node.js** (versión 18 o superior): https://nodejs.org/

## Cómo iniciar el proyecto paso a paso

1. Descomprime el archivo `dashboard-ventas-pro.zip`.
2. Abre la carpeta `dashboard-ventas-pro` en **Visual Studio Code** (o en una terminal de Windows).
3. Instala las dependencias ejecutando:
   ```bash
   npm install
   ```
4. Inicia el servidor:
   ```bash
   npm start
   ```
5. Abre tu navegador en:
   - **En tu computadora:** `http://localhost:3000`
   - **En tu teléfono (mismo Wi-Fi):** usa la dirección IP que aparecerá automáticamente en la consola (ejemplo: `http://192.168.1.15:3000`).

## Primer uso
- Al iniciar, la base de datos `database/ventas.db` se crea automáticamente con sus tablas (`clientes` y `facturas`).
- Haz clic en el recuadro azul superior para subir tu archivo Excel (`.xlsx`) y cargar todos tus registros históricos directamente en SQLite.
- A partir de ahí, puedes agregar nuevas facturas con **+ Nueva Factura**, registrar pagos con el botón del lápiz en cada fila o exportar a Excel en cualquier momento.
