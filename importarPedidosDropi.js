const XLSX = require("xlsx");
const path = require("path");
const fs = require("fs");

// ========= CONFIG =========
const FILE_NAME = "pedidos.xlsx";
const API_URL =
  process.env.API_URL || "http://localhost:3000/pedidos-dropi/fast";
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

// ✅ Convierte "22-01-2026" o "22/01/2026" => "2026-01-22"
function parseDMYtoYMD(v) {
  if (isEmpty(v)) return null;

  // si xlsx ya devolvió Date, úsalo
  if (v instanceof Date && !isNaN(v.getTime())) return v.toISOString().slice(0, 10);

  const s = String(v).trim();
  const m = s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/);
  if (!m) return null;

  const dd = m[1].padStart(2, "0");
  const mm = m[2].padStart(2, "0");
  const yyyy = m[3];
  return `${yyyy}-${mm}-${dd}`;
}

// ✅ Convierte "00:03" o "14:22:10" => "00:03:00" / "14:22:10"
function parseTime(v) {
  if (isEmpty(v)) return null;

  // si ya es Date (a veces Excel guarda hora como Date)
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

// ✅ Une FECHA + HORA => ISO string para timestamptz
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

// ========= MAPPING Excel -> Entity fields =========
function mapRowToEntity(r) {
  return {
    // Excel "ID" -> entity "pedidoId"
    pedidoId: toInt(r["ID"]),

    // ✅ FECHAS: vienen como "22-01-2026" => date
    fechaDeReporte: parseDMYtoYMD(r["FECHA DE REPORTE"]),
    fecha: parseDMYtoYMD(r["FECHA"]),

    // ✅ HORA: viene como "00:03" => timestamptz (se combina con fecha)
    hora: combineDateAndTime(r["FECHA DE REPORTE"], r["HORA"]),

    nombreCliente: toStr(r["NOMBRE CLIENTE"]),
    telefono: toStr(r["TELÉFONO"]),
    email: toStr(r["EMAIL"]),
    tipoDeIdentificacion: toStr(r["TIPO DE IDENTIFICACION"]),
    nroDeIdentificacion: toStr(r["NRO DE IDENTIFICACION"]),

    // si guía viene vacía, puedes dejarlo así (null)
    // o usar fallback: || String(r["ID"])
    numeroGuia: toStr(r["NÚMERO GUIA"]),
    estatus: toStr(r["ESTATUS"]),
    tipoDeEnvio: toStr(r["TIPO DE ENVIO"]),
    departamentoDestino: toStr(r["DEPARTAMENTO DESTINO"]),
    ciudadDestino: toStr(r["CIUDAD DESTINO"]),
    direccion: toStr(r["DIRECCION"]),
    notas: toStr(r["NOTAS"]),
    transportadora: toStr(r["TRANSPORTADORA"]),
    numeroDeFactura: toStr(r["NUMERO DE FACTURA"]),

    valorFacturado: toStr(r["VALOR FACTURADO"]),
    valorDeCompraEnProductos: toInt(r["VALOR DE COMPRA EN PRODUCTOS"]),
    ganancia: toInt(r["GANANCIA"]),
    precioFlete: toInt(r["PRECIO FLETE"]),
    costoDevolucionFlete: toInt(r["COSTO DEVOLUCION FLETE"]),
    comision: toInt(r["COMISION"]),
    totalEnPreciosDeProveedor: toInt(r["TOTAL EN PRECIOS DE PROVEEDOR"]),

    novedad: toStr(r["NOVEDAD"]),
    fueSolucionadaLaNovedad: toStr(r["FUE SOLUCIONADA LA NOVEDAD"]),

    // Si solo viene HORA DE NOVEDAD y FECHA DE NOVEDAD por separado:
    fechaDeNovedad: combineDateAndTime(r["FECHA DE NOVEDAD"], r["HORA DE NOVEDAD"]),
    horaDeNovedad: null, // opcional: puedes eliminar este campo si no lo usas

    solucion: toStr(r["SOLUCIÓN"]),
    // FECHA/HORA solución separadas
    horaDeSolucion: combineDateAndTime(r["FECHA DE SOLUCIÓN"], r["HORA DE SOLUCIÓN"]),
    fechaDeSolucion: parseDMYtoYMD(r["FECHA DE SOLUCIÓN"]),
    observacion: toStr(r["OBSERVACIÓN"]),

    // Último movimiento fecha + hora
    horaDeUltimoMovimiento: combineDateAndTime(
      r["FECHA DE ÚLTIMO MOVIMIENTO"],
      r["HORA DE ÚLTIMO MOVIMIENTO"]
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

    fechaGeneracionDeGuia: toStr(r["FECHA GENERACION DE GUIA"]),
    usuarioGeneracionDeGuia: toStr(r["USUARIO GENERACION DE GUIA"]),
    usuarioQueSolucionaLaNovedad: toStr(r["USUARIO QUE SOLUCIONA LA NOVEDAD"]),

    codigoPostal: toStr(r["CODIGO POSTAL"]),
    contadorDeIndemnizaciones: toStr(r["CONTADOR DE INDEMNIZACIONES"]),
    conceptoUltimaIndemnizacion: toStr(r["CONCEPTO ÚLTIMA INDENMIZACIÓN"]),
    categorias: toStr(r["CATEGORÍAS"]),

    razonSocialParaFacturacion: toStr(r["RAZON SOCIAL PARA FACTURACION"]),
    emailParaFacturacion: toStr(r["EMAIL PARA FACTURACION"]),

    fePais: toStr(r["FE PAIS"]),
    feTipoDePersona: toStr(r["FE TIPO DE PERSONA"]),
    feTipoDocumento: toStr(r["FE TIPO DOCUMENTO"]),
    feDocumento: toStr(r["FE DOCUMENTO"]),
    feMunicipio: toStr(r["FE MUNICIPIO"]),
    feDireccion: toStr(r["FE DIRECCION"]),
    feNumeroTelefono: toStr(r["FE NUMERO TELEFONO"]),
    feTipoDeRegimen: toStr(r["FE TIPO DE REGIMEN"]),
    feTipoDeResponsabilidad: toStr(r["FE TIPO DE  RESPONSABILIDAD"]),
    feImpuesto: toStr(r["FE IMPUESTO"]),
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
    .map(mapRowToEntity)
    .map(removeNulls)
    // insertar si tiene ID o tiene guía
    .filter((x) => !isEmpty(x.pedidoId) || !isEmpty(x.numeroGuia));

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
        resp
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
