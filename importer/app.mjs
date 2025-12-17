import "dotenv/config";
import crypto from "crypto";
import ExcelJS from "exceljs";

const {
  ACCOUNT_ID,
  DATABASE_ID,
  D1_API_TOKEN,
  EXCEL_FILE,
  SHEET_NAME = "",
  // si quieres reanudar: por ejemplo 600 para saltar las primeras 600 filas válidas
  START_INDEX = "0",
} = process.env;

if (!ACCOUNT_ID || !DATABASE_ID || !D1_API_TOKEN) {
  throw new Error("Faltan env vars: ACCOUNT_ID, DATABASE_ID, D1_API_TOKEN");
}
if (!EXCEL_FILE) throw new Error("Falta env var: EXCEL_FILE");

const D1_URL = `https://api.cloudflare.com/client/v4/accounts/${ACCOUNT_ID}/d1/database/${DATABASE_ID}/import`;
const headersJson = {
  "Content-Type": "application/json",
  Authorization: `Bearer ${D1_API_TOKEN}`,
};

// D1: max statement 100KB, dejamos margen
const MAX_STMT_BYTES = 90_000;

function utf8Len(s) {
  return Buffer.byteLength(s, "utf8");
}

function normalizeHeader(h) {
  return String(h ?? "").trim().toLowerCase();
}

// ExcelJS puede devolver objetos (richText, formula, hyperlink, etc.)
function cellToPrimitive(v) {
  if (v === null || v === undefined) return null;
  if (v instanceof Date) return v.toISOString();

  if (typeof v === "object") {
    // formatos comunes de ExcelJS
    if (v.text) return String(v.text).trim();
    if (v.richText && Array.isArray(v.richText)) {
      return v.richText.map((x) => x?.text ?? "").join("").trim();
    }
    if (v.formula !== undefined) return v.result ?? null;
    if (v.hyperlink) return String(v.text ?? v.hyperlink).trim();

    // fallback: evita meter objetos enormes
    return String(v).trim();
  }

  if (typeof v === "string") return v.trim();
  return v; // number/boolean
}

function sqlQuote(v) {
  if (v === null || v === undefined || v === "") return "NULL";
  const s = String(v)
    .replace(/\u0000/g, "") // elimina null bytes
    .replace(/'/g, "''");   // escape SQL
  return `'${s}'`;
}

function findColIndex(headers, candidates) {
  const set = new Set(candidates.map((c) => c.toLowerCase()));
  for (let i = 0; i < headers.length; i++) {
    if (set.has(headers[i])) return i;
  }
  return -1;
}

async function readExcel(filePath, sheetName) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(filePath);

  const ws = sheetName ? wb.getWorksheet(sheetName) : wb.worksheets[0];
  if (!ws) throw new Error(`No encontré la hoja: ${sheetName || "(primera hoja)"}`);

  const headerRow = ws.getRow(1);
  const headers = headerRow.values.slice(1).map((h) => normalizeHeader(h));

const idxDniCliente = findColIndex(headers, ["dni_cliente"]);
const idxNombreCliente = findColIndex(headers, ["nombre_cliente"]);
const idxDniSuper = findColIndex(headers, ["dni_super"]);
const idxNombreSuper = findColIndex(headers, ["nombre_super"]);


if (idxDniCliente === -1) {
  throw new Error(`No encontré la columna DNI_CLIENTE. Headers: ${headers.join(", ")}`);
}

  const records = [];
  ws.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;
    const cells = row.values.slice(1);

    const dni_cliente = cellToPrimitive(cells[idxDniCliente]);
    if (!dni_cliente) return;

    const nombre_cliente = idxNombreCliente !== -1 ? cellToPrimitive(cells[idxNombreCliente]) : null;
    const dni_super = idxDniSuper !== -1 ? cellToPrimitive(cells[idxDniSuper]) : null;
    const nombre_super = idxNombreSuper !== -1 ? cellToPrimitive(cells[idxNombreSuper]) : null;

    // data_json: toda la fila pero “aplanada”
    const data_json = Object.fromEntries(
      headers.map((h, i) => [h, cellToPrimitive(cells[i])])
    );

    records.push({
      dni_cliente: String(dni_cliente).trim(),
      nombre_cliente: nombre_cliente ? String(nombre_cliente).trim() : null,
      dni_super: dni_super ? String(dni_super).trim() : null,
      nombre_super: nombre_super ? String(nombre_super).trim() : null,
      data_json,
    });
  });

  return records;
}

function buildUpsertStatement(rows) {
  const cols = [
    "dni_cliente",
    "nombre_cliente",
    "dni_super",
    "nombre_super",
    "data_json",
    "updated_at",
  ];

  const valuesSql = rows
    .map((r) => {
      const updatedAt = new Date().toISOString();
      const jsonStr = JSON.stringify(r.data_json);

      // protección por límite de fila/string (2MB)
      if (utf8Len(jsonStr) > 1_900_000) {
        throw new Error(`data_json demasiado grande (>~2MB) para dni_cliente=${r.dni_cliente}`);
      }

      return `(${[
        sqlQuote(r.dni_cliente),
        sqlQuote(r.nombre_cliente),
        sqlQuote(r.dni_super),
        sqlQuote(r.nombre_super),
        sqlQuote(jsonStr),
        sqlQuote(updatedAt),
      ].join(",")})`;
    })
    .join(",\n");

  return `
INSERT INTO clientes (dni_cliente, nombre_cliente, dni_super, nombre_super, data_json, updated_at)
VALUES
${valuesSql}
ON CONFLICT(dni_cliente) DO UPDATE SET
  nombre_cliente = excluded.nombre_cliente,
  dni_super = excluded.dni_super,
  nombre_super = excluded.nombre_super,
  data_json = excluded.data_json,
  updated_at = excluded.updated_at;
`.trim();

}

// Parte en múltiples INSERTs para respetar 100KB/statement :contentReference[oaicite:2]{index=2}
function makeStatements(records) {
  const out = [];
  let bucket = [];

  for (const r of records) {
    bucket.push(r);
    const stmt = buildUpsertStatement(bucket);

    if (utf8Len(stmt) > MAX_STMT_BYTES) {
      bucket.pop();

      if (bucket.length === 0) {
        throw new Error(`Una sola fila genera un statement > ${MAX_STMT_BYTES} bytes (dni_cliente=${r.dni_cliente}).`);
      }

      out.push(buildUpsertStatement(bucket));
      bucket = [r];
    }
  }

  if (bucket.length) out.push(buildUpsertStatement(bucket));
  return out;
}

async function fetchJsonWithRetry(url, options, tries = 5) {
  let lastErr;
  for (let i = 0; i < tries; i++) {
    const res = await fetch(url, options);
    const json = await res.json().catch(() => null);

    // ok HTTP y éxito lógico
    if (res.ok && json?.success !== false) return { res, json };

    // retry en 5xx o error interno 7500
    const is5xx = res.status >= 500;
    const is7500 = Array.isArray(json?.errors) && json.errors.some((e) => e?.code === 7500);

    if (!is5xx && !is7500) {
      throw new Error(`HTTP ${res.status}: ${JSON.stringify(json)}`);
    }

    lastErr = new Error(`Retryable error (try ${i + 1}/${tries}): ${JSON.stringify(json)}`);
    await new Promise((r) => setTimeout(r, 500 * Math.pow(2, i)));
  }
  throw lastErr;
}

async function pollImport(bookmark) {
  const payload = { action: "poll", current_bookmark: bookmark };

  while (true) {
    const res = await fetch(D1_URL, {
      method: "POST",
      headers: headersJson,
      body: JSON.stringify(payload),
    });
    const j = await res.json();
    console.log("poll:", j.result);

    const { success, error } = j.result ?? {};
    if (success || (!success && error === "Not currently importing anything.")) break;

    await new Promise((r) => setTimeout(r, 1000));
  }
}

async function importSqlToD1(sqlText) {
  const etag = crypto.createHash("md5").update(sqlText).digest("hex");

  // 1) init
  const { json: initJson } = await fetchJsonWithRetry(
    D1_URL,
    {
      method: "POST",
      headers: headersJson,
      body: JSON.stringify({ action: "init", etag }),
    },
    5
  );

  const uploadUrl = initJson.result.upload_url;
  const filename = initJson.result.filename;

  // 2) upload
  const putRes = await fetch(uploadUrl, { method: "PUT", body: sqlText });
  if (!putRes.ok) throw new Error(`upload failed: ${putRes.status}`);

  const r2Etag = (putRes.headers.get("ETag") || "").replace(/"/g, "");
  if (r2Etag !== etag) throw new Error("ETag mismatch (subida corrupta)");

  // 3) ingest (con retry)
  const { json: ingestJson } = await fetchJsonWithRetry(
    D1_URL,
    {
      method: "POST",
      headers: headersJson,
      body: JSON.stringify({ action: "ingest", etag, filename }),
    },
    6
  );

  // 4) poll
  await pollImport(ingestJson.result.at_bookmark);
}

async function main() {
  console.log("Leyendo Excel:", EXCEL_FILE);
  const recordsAll = await readExcel(EXCEL_FILE, SHEET_NAME);

  const start = Math.max(0, Number(START_INDEX) || 0);
  const records = recordsAll.slice(start);

  console.log("Filas válidas:", recordsAll.length, "| Reanudando desde:", start);

  const statements = makeStatements(records);
  console.log("Statements generados:", statements.length);

  // 1 SOLO IMPORT (más estable)
  const sqlText = statements.join("\n\n");
  console.log("SQL total bytes:", utf8Len(sqlText));

  await importSqlToD1(sqlText);
  console.log("✅ Import terminado");
}

main().catch((e) => {
  console.error("❌ Error:", e);
  process.exit(1);
});
