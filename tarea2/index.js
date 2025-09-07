const http = require("http");
const exceljs = require("exceljs");
const PORT = 3000;

const productos = [
  { nombre: "Laptop", cantidad: 5, precio: 3500.00 },
  { nombre: "Mouse", cantidad: 15, precio: 50.00 },
  { nombre: "Teclado", cantidad: 8, precio: 120.00 },
  { nombre: "Monitor", cantidad: 4, precio: 900.00 },
  { nombre: "Impresora", cantidad: 2, precio: 700.00 },
  { nombre: "USB 32GB", cantidad: 20, precio: 35.00 },
  { nombre: "Router", cantidad: 3, precio: 250.00 },
  { nombre: "Disco Duro 1TB", cantidad: 6, precio: 400.00 },
  { nombre: "Parlantes", cantidad: 7, precio: 180.00 },
  { nombre: "Silla Gamer", cantidad: 2, precio: 750.00 },
  { nombre: "Cámara Web", cantidad: 10, precio: 95.00 },
  { nombre: "Micrófono", cantidad: 5, precio: 150.00 },
  { nombre: "Auriculares", cantidad: 12, precio: 200.00 },
  { nombre: "Tablet", cantidad: 4, precio: 1200.00 },
  { nombre: "Smartphone", cantidad: 6, precio: 2500.00 },
  { nombre: "Proyector", cantidad: 1, precio: 1800.00 },
  { nombre: "Smartwatch", cantidad: 9, precio: 800.00 },
  { nombre: "Cargador", cantidad: 14, precio: 60.00 },
  { nombre: "SSD 512GB", cantidad: 3, precio: 650.00 },
  { nombre: "Batería Portátil", cantidad: 11, precio: 300.00 }
];

const server = http.createServer(async (req, res) => {
  if (req.url === "/reporte") {
    try {
      const workbook = new exceljs.Workbook();
      const worksheet = workbook.addWorksheet("Ventas");

      worksheet.addRow(["Producto", "Cantidad", "Precio"]);
      productos.forEach(item => {
        worksheet.addRow([item.nombre, item.cantidad, item.precio]);
      });

      res.writeHead(200, {
        "Content-Type":
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "Content-Disposition": "attachment; filename=reporte.xlsx",
      });

      await workbook.xlsx.write(res);
      res.end();
    } catch (err) {
      res.statusCode = 500;
      res.setHeader("Content-Type", "text/plain; charset=utf-8");
      res.end("Error al generar el reporte.");
      console.error("Error:", err);
    }
  } else {
    res.statusCode = 200;
    res.setHeader("Content-Type", "text/plain; charset=utf-8");
    res.end("Visita /reporte para descargar el Excel");
  }
});

server.listen(PORT, () => {
  console.log(`Servidor corriendo en http://localhost:${PORT}`);
});
