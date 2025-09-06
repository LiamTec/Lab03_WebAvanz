const http = require('http');
const exceljs = require('exceljs');
const { data } = require('./data');

const PORT = 3000;

const server = http.createServer(async (req, res) => {
  res.setHeader('Content-Type', 'text/html; charset=UTF-8');

  if (req.url === '/reporte') {
    try {
      const workbook = new exceljs.Workbook();
      const worksheet = workbook.addWorksheet('Ventas');

      worksheet.columns = [
        { header: 'Producto', key: 'producto', width: 28 },
        { header: 'Cantidad', key: 'cantidad', width: 10 },
        { header: 'Precio', key: 'precio', width: 12 }
      ];

      worksheet.addRows(data);

      worksheet.getRow(1).font = { bold: true };
      worksheet.getColumn('precio').numFmt = '#,##0.00';

      res.writeHead(200, {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet; charset=UTF-8',
        'Content-Disposition': 'attachment; filename="reporte.xlsx"'
      });

      await workbook.xlsx.write(res);

      res.end();
    } catch (err) {
      console.error('Error generando el Excel:', err);
      res.statusCode = 500;
      res.end('<p>Error interno del servidor al generar el reporte.</p>');
    }
  } else {
    res.statusCode = 404;
    res.end('<p>Visita <b>/reporte</b> para descargar el Excel</p>');
  }
});

server.listen(PORT, () => {
  console.log(`Servidor escuchando en http://localhost:${PORT}`);
});
