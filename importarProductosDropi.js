const XLSX = require("xlsx");
const path = require("path");
const fs = require("fs");

// ========= CONFIG =========
const FILE_NAME = "productos.xlsx";
const API_URL =
  process.env.API_URL || "http://localhost:3000/productos-dropi/fast";
const CHUNK_SIZE = Number(process.env.CHUNK_SIZE || 500);

// ========= HELPERS =========
function isEmpty(v) {
  return (
    v === null || v === undefined || (typeof v === "string" && v.trim() === "")
  );
}

function toStr(v) {
  if (isEmpty(v)) return null;
  return String(v).trim();
}

function toInt(v) {
  if (isEmpty(v)) return null;
  const cleaned = String(v).replace(/[^\d-]/g, "");
  if (!cleaned || cleaned === "-") return null;
  const n = parseInt(cleaned, 10);
  return Number.isNaN(n) ? null : n;
}

// Para dinero/decimales -> string con 2 decimales
function toMoneyStr(v) {
  if (isEmpty(v)) return null;
  const num = Number(String(v).replace(",", "."));
  if (Number.isNaN(num)) return toStr(v);
  return num.toFixed(2);
}

// "22-01-2026" o "22/01/2026" => "2026-01-22"
function parseDMYtoYMD(v) {
  if (isEmpty(v)) return null;

  if (v instanceof Date && !isNaN(v.getTime()))
    return v.toISOString().slice(0, 10);

  const s = String(v).trim();
  const m = s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/);
  if (!m) return null;

  const dd = m[1].padStart(2, "0");
  const mm = m[2].padStart(2, "0");
  const yyyy = m[3];
  return `${yyyy}-${mm}-${dd}`;
}

// "00:03" o "14:22:10" => "00:03:00" / "14:22:10"
function parseTime(v) {
  if (isEmpty(v)) return null;

  if (v instanceof Date && !isNaN(v.getTime())) {
    const HH = String(v.getUTCHours()).padStart(2, "0");
    const MM = String(v.getUTCMinutes()).padStart(2, "0");
    const SS = String(v.getUTCSeconds()).padStart(2, "0");
    return `${HH}:${MM}:${SS}`;
  }

  const s = String(v).trim();
  const m = s.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (!m) return null;

  const HH = m[1].padStart(2, "0");
  const MM = m[2];
  const SS = (m[3] ?? "00").padStart(2, "0");
  return `${HH}:${MM}:${SS}`;
}

// Une FECHA + HORA => ISO string
function combineDateAndTime(dateVal, timeVal) {
  const ymd = parseDMYtoYMD(dateVal);
  const t = parseTime(timeVal);
  if (!ymd || !t) return null;
  return `${ymd}T${t}.000Z`;
}

function removeNulls(obj) {
  return Object.fromEntries(Object.entries(obj).filter(([, v]) => v !== null));
}

function chunkArray(arr, size) {
  const out = [];
  for (let i = 0; i < arr.length; i += size) out.push(arr.slice(i, i + size));
  return out;
}

async function postJson(url, data) {
  const headers = { "Content-Type": "application/json" };

  const res = await fetch(url, {
    method: "POST",
    headers,
    body: JSON.stringify(data),
  });

  if (!res.ok) {
    const text = await res.text().catch(() => "");
    throw new Error(`HTTP ${res.status} ${res.statusText} - ${text}`);
  }

  return res.json().catch(() => ({}));
}

// ========= MAPPING (Excel -> JSON para tu API) =========
function mapRowToDto(r) {
  return {
    pedidoId: toInt(r["ID"]),
    fechaDeReporte: parseDMYtoYMD(r["FECHA DE REPORTE"]),
    fecha: parseDMYtoYMD(r["FECHA"]),
    hora: combineDateAndTime(r["FECHA DE REPORTE"], r["HORA"]),

    nombreCliente: toStr(r["NOMBRE CLIENTE"]),
    telefono: toStr(r["TELÉFONO"]),
    email: toStr(r["EMAIL"]),
    tipoDeIdentificacion: toStr(r["TIPO DE IDENTIFICACION"]),
    nroDeIdentificacion: toStr(r["NRO DE IDENTIFICACION"]),
    numeroGuia: toStr(r["NÚMERO GUIA"]),
    estatus: toStr(r["ESTATUS"]),
    tipoDeEnvio: toStr(r["TIPO DE ENVIO"]),
    departamentoDestino: toStr(r["DEPARTAMENTO DESTINO"]),
    ciudadDestino: toStr(r["CIUDAD DESTINO"]),
    direccion: toStr(r["DIRECCION"]),
    notas: toStr(r["NOTAS"]),
    transportadora: toStr(r["TRANSPORTADORA"]),
    totalDeLaOrden: toMoneyStr(r["TOTAL DE LA ORDEN"]),
    ganancia: toMoneyStr(r["GANANCIA"]),
    precioFlete: toMoneyStr(r["PRECIO FLETE"]),

    costoDevolucionFlete: toMoneyStr(r["COSTO DEVOLUCION FLETE"]),
    comision: toMoneyStr(r["COMISION"]),
    porcentajeComisionPlataforma: toMoneyStr(r["% COMISION DE LA PLATAFORMMA"]),

    precioProveedor: toMoneyStr(r["PRECIO PROVEEDOR"]),
    precioProveedorXCantidad: toMoneyStr(r["PRECIO PROVEEDOR X CANTIDAD"]),
    productoId: toInt(r["PRODUCTO ID"]),
    sku: toStr(r["SKU"]),
    variacionId: toInt(r["VARIACION ID"]),
    producto: toStr(r["PRODUCTO"]),
    variacion: toStr(r["VARIACION"]),
    cantidad: toInt(r["CANTIDAD"]),

    novedad: toStr(r["NOVEDAD"]),
    fueSolucionadaLaNovedad: toStr(r["FUE SOLUCIONADA LA NOVEDAD"]),
    fechaDeNovedad: combineDateAndTime(
      r["FECHA DE NOVEDAD"],
      r["HORA DE NOVEDAD"],
    ),
    solucion: toStr(r["SOLUCIÓN"]),
    horaDeSolucion: combineDateAndTime(
      r["FECHA DE SOLUCIÓN"],
      r["HORA DE SOLUCIÓN"],
    ),
    fechaDeSolucion: parseDMYtoYMD(r["FECHA DE SOLUCIÓN"]),
    observacion: toStr(r["OBSERVACIÓN"]),

    horaDeUltimoMovimiento: combineDateAndTime(
      r["FECHA DE ÚLTIMO MOVIMIENTO"],
      r["HORA DE ÚLTIMO MOVIMIENTO"],
    ),
    fechaDeUltimoMovimiento: parseDMYtoYMD(r["FECHA DE ÚLTIMO MOVIMIENTO"]),
    ultimoMovimiento: toStr(r["ÚLTIMO MOVIMIENTO"]),
    conceptoUltimoMovimiento: toStr(r["CONCEPTO ÚLTIMO MOVIMIENTO"]),
    ubicacionDeUltimoMovimiento: toStr(r["UBICACIÓN DE ÚLTIMO MOVIMIENTO"]),

    vendedor: toStr(r["VENDEDOR"]),
    tipoDeTienda: toStr(r["TIPO DE TIENDA"]),
    tienda: toStr(r["TIENDA"]),
    idDeOrdenDeTienda: toStr(r["ID DE ORDEN DE TIENDA"]),
    numeroDePedidoDeTienda: toStr(r["NUMERO DE PEDIDO DE TIENDA"]),
    tags: toStr(r["TAGS"]),
    fechaGuiaGenerada: toStr(r["FECHA GUIA GENERADA"]),
    contadorDeIndemnizaciones: toStr(r["CONTADOR DE INDEMNIZACIONES"]),
    conceptoUltimaIndemnizacion: toStr(r["CONCEPTO ÚLTIMA INDENMIZACIÓN"]),
  };
}

// ========= MAIN =========
async function main() {
  const filePath = path.join(__dirname, FILE_NAME);

  if (!fs.existsSync(filePath)) {
    console.error(`❌ No encontré el archivo: ${filePath}`);
    process.exit(1);
  }

  const wb = XLSX.readFile(filePath, { cellDates: true, raw: false });
  const sheetName = wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];

  const rows = XLSX.utils.sheet_to_json(ws, { defval: null, blankrows: false });

  console.log(`✅ Archivo: ${FILE_NAME}`);
  console.log(`✅ Hoja: ${sheetName}`);
  console.log(`✅ Filas leídas: ${rows.length}`);

  const payload = rows
    .map(mapRowToDto)
    .map(removeNulls)
    // filtro mínimo: si no hay ID ni producto, no mandes
    .filter((x) => !isEmpty(x.pedidoId) && !isEmpty(x.productoId));

  console.log(`✅ Filas válidas: ${payload.length}`);
  console.log("🧪 Ejemplo de fila mapeada:");
  console.log(JSON.stringify(payload[0] || {}, null, 2));

  if (payload.length === 0) {
    console.log("⚠️ No hay nada para insertar.");
    return;
  }

  const chunks = chunkArray(payload, CHUNK_SIZE);
  console.log(`🚀 Enviando a API: ${API_URL}`);
  console.log(`📦 Lotes: ${chunks.length} (CHUNK_SIZE=${CHUNK_SIZE})`);

  let okCount = 0;
  for (let i = 0; i < chunks.length; i++) {
    try {
      const resp = await postJson(API_URL, chunks[i]);
      okCount += chunks[i].length;
      console.log(
        `✅ Lote ${i + 1}/${chunks.length} OK (+${chunks[i].length})`,
        resp,
      );
    } catch (e) {
      console.error(`❌ Lote ${i + 1}/${chunks.length} FALLÓ:`, e.message || e);
    }
  }

  console.log(`🎉 Listo. Filas enviadas en lotes OK: ${okCount}`);
}

main().catch((e) => {
  console.error("💥 Error general:", e);
  process.exit(1);
});
