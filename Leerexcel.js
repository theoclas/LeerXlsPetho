const XLSX = require("xlsx");
const path = require("path");
const fs = require("fs");

function main() {
  const filePath = path.join(__dirname, "pedidos.xlsx");

  if (!fs.existsSync(filePath)) {
    console.error(`❌ No encontré el archivo: ${filePath}`);
    console.error("Pon 'pedidos.xlsx' en la misma carpeta que este script.");
    process.exit(1);
  }

  const workbook = XLSX.readFile(filePath, {
    cellDates: true, // intenta convertir fechas
    raw: false, // valores “humanos”
  });

  const sheetName = workbook.SheetNames[0];
  if (!sheetName) {
    console.error("❌ El archivo no tiene hojas.");
    process.exit(1);
  }

  const worksheet = workbook.Sheets[sheetName];

  const rows = XLSX.utils.sheet_to_json(worksheet, {
    defval: null, // celdas vacías → null
    blankrows: false,
  });

  console.log(`✅ Archivo: pedidos.xlsx`);
  console.log(`✅ Hoja: ${sheetName}`);
  console.log(`✅ Filas: ${rows.length}`);

  console.log("\n=== JSON (primeras 5 filas) ===");
  console.log(JSON.stringify(rows.slice(0, 5), null, 2));

  console.log("\n=== JSON COMPLETO ===");
  console.log(JSON.stringify(rows, null, 2));
}

main();
