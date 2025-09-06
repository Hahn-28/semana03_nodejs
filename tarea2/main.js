const http = require("http");
const ExcelJS = require("exceljs");

const PORT = 3000;

const server = http.createServer(async (req, res) => {
  if (req.url === "/reporte") {
    try {
      // Crear el libro y la hoja
      const workbook = new ExcelJS.Workbook();
      const worksheet = workbook.addWorksheet("Ventas");

      // Cabecera
      worksheet.columns = [
        { header: "Producto", key: "producto", width: 20 },
        { header: "Cantidad", key: "cantidad", width: 10 },
        { header: "Precio", key: "precio", width: 10 },
      ];

      // Datos de ejemplo
      for (let i = 1; i <= 20; i++) {
        worksheet.addRow({
          producto: `Producto ${i}`,
          cantidad: Math.floor(Math.random() * 100) + 1,
          precio: (Math.random() * 100).toFixed(2),
        });
      }

      // Configurar cabeceras para descarga
      res.writeHead(200, {
        "Content-Type":
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "Content-Disposition": 'attachment; filename="reporte.xlsx"',
      });

      // Enviar el archivo en streaming
      await workbook.xlsx.write(res);
      res.end();
    } catch (err) {
      res.writeHead(500, { "Content-Type": "text/plain" });
      res.end("Error al generar el reporte Excel");
    }
  } else {
    res.writeHead(200, { "Content-Type": "text/plain" });
    res.end("Visita /reporte para descargar el Excel");
  }
});

server.listen(PORT, () => {
  console.log(`Servidor prendido en http://localhost:${PORT}`);
});
