const http = require('http');
const ExcelJS = require('exceljs');

// Punto c: Configura un servidor con el módulo HTTP en el puerto 3000
const server = http.createServer(async (req, res) => {

    // Punto g: Añade una validación de rutas
    if (req.url === '/reporte') {

        // Punto f.i: Manejar posibles errores en el servidor
        try {

            // Punto d.i: Genera un archivo Excel en memoria
            const workbook = new ExcelJS.Workbook();
            workbook.creator = 'Mi Servidor Node.js';
            workbook.lastModifiedBy = 'Mi Servidor Node.js';
            workbook.created = new Date();

            // Punto e.i: El archivo debe contener al menos una hoja llamada "Ventas"
            const worksheet = workbook.addWorksheet('Ventas');

            // Punto e.ii: La primera fila debe ser una cabecera
            worksheet.columns = [
                { header: 'Producto', key: 'producto', width: 30 },
                { header: 'Cantidad', key: 'cantidad', width: 10 },
                { header: 'Precio', key: 'precio', width: 10, style: { numFmt: '"$"#,##0.00' } }
            ];

            // Punto e.iii: Deben agregarse al menos 20 filas de datos de ejemplo
            for (let i = 1; i <= 25; i++) {
                const cantidad = Math.floor(Math.random() * 100) + 1;
                const precio = Math.random() * 1000;
                worksheet.addRow({
                    producto: `Producto de Ejemplo ${i}`,
                    cantidad: cantidad,
                    precio: precio
                });
            }


            // Punto d.ii: Configura las cabeceras HTTP adecuadas para forzar la descarga
            res.setHeader(
                'Content-Type',
                'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            );
            res.setHeader(
                'Content-Disposition',
                'attachment; filename="reporte_ventas.xlsx"'
            );

            // Punto d.iii y f.ii: Enviar el contenido del Excel al cliente en streaming y cerrar correctamente
            await workbook.xlsx.write(res);

            res.end();

        } catch (error) {
            console.error('Error al generar el reporte:', error);
            res.statusCode = 500;
            res.setHeader('Content-Type', 'text/plain');
            res.end('Error interno del servidor al generar el reporte.');
        }

    } else {
        res.statusCode = 404;
        res.setHeader('Content-Type', 'text/plain');
        res.end('Visita /reporte para descargar el Excel');
    }
});

const PORT = 3000;
server.listen(PORT, () => {
    console.log(`Servidor escuchando en http://localhost:${PORT}`);
    console.log(`Visita http://localhost:${PORT}/reporte para descargar el archivo.`);
});