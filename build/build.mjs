// Lee el Excel de DATOS_BASE y genera public/data/ventas.json.
// Se ejecuta en cada despliegue de Vercel (npm run build) o a mano (npm run build).

import ExcelJS from 'exceljs';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import config from './config.mjs';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const dataDir = path.resolve(root, process.env.DATOS_BASE_DIR || config.carpeta);
const outFile = path.join(root, 'public', 'data', 'ventas.json');

const fail = (msg) => {
  console.error('\n✖ ' + msg + '\n');
  process.exit(1);
};

// Texto sin tildes, en minúsculas y con espacios simples: para comparar encabezados.
const norm = (s) =>
  String(s ?? '')
    .normalize('NFD')
    .replace(/[̀-ͯ]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();

// Valor "plano" de una celda de ExcelJS (fórmulas, texto con formato, hipervínculos).
function raw(v) {
  if (v == null) return null;
  if (v instanceof Date) return v;
  if (typeof v === 'object') {
    if ('result' in v) return raw(v.result);
    if (Array.isArray(v.richText)) return v.richText.map((t) => t.text).join('');
    if ('text' in v) return raw(v.text);
    return null; // errores de Excel (#DIV/0!, etc.)
  }
  return v;
}

function toText(v) {
  v = raw(v);
  if (v == null) return '';
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  return String(v).replace(/\s+/g, ' ').trim();
}

function toNum(v) {
  v = raw(v);
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  if (typeof v === 'string') {
    const t = v.replace(/\s/g, '').replace(/,/g, '');
    return /^-?\d*\.?\d+$/.test(t) ? Number(t) : null;
  }
  return null;
}

const MESES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];

function toMes(v) {
  v = raw(v);
  if (v instanceof Date) return { mes: v.getUTCMonth() + 1, anio: v.getUTCFullYear() };
  if (typeof v === 'number' && v >= 1 && v <= 12) return { mes: Math.round(v), anio: null };
  if (typeof v === 'string') {
    const i = MESES.indexOf(norm(v).slice(0, 3));
    if (i >= 0) return { mes: i + 1, anio: null };
  }
  return { mes: null, anio: null };
}

// 1) Archivo ---------------------------------------------------------------
if (!fs.existsSync(dataDir)) fail(`No existe la carpeta de datos: ${dataDir}`);

let archivos = fs
  .readdirSync(dataDir)
  .filter((f) => /\.(xlsx|xlsm)$/i.test(f) && !f.startsWith('~$'));
if (!archivos.length) fail(`No hay archivos .xlsx en ${dataDir}. Copia ahí el Excel base.`);

if (config.archivo) {
  const buscado = archivos.filter((f) => norm(f) === norm(config.archivo));
  if (!buscado.length) {
    fail(
      `No encuentro "${config.archivo}" en ${dataDir}.\n  Archivos presentes: ${archivos.join(', ')}\n  Ajusta "archivo" en build/config.mjs.`,
    );
  }
  archivos = buscado;
}
archivos.sort(
  (a, b) => fs.statSync(path.join(dataDir, b)).mtimeMs - fs.statSync(path.join(dataDir, a)).mtimeMs,
);
const nombreArchivo = archivos[0];
const rutaArchivo = path.join(dataDir, nombreArchivo);

// 2) Hoja ------------------------------------------------------------------
const wb = new ExcelJS.Workbook();
await wb.xlsx.readFile(rutaArchivo);
const hoja = wb.worksheets.find((w) => norm(w.name) === norm(config.hoja));
if (!hoja) {
  fail(
    `El archivo no tiene la hoja "${config.hoja}".\n  Hojas presentes: ${wb.worksheets.map((w) => w.name).join(', ')}\n  Ajusta "hoja" en build/config.mjs.`,
  );
}

// 3) Fila de encabezados y mapa campo -> columna ---------------------------
let filaEnc = null;
let mapa = null;
for (let r = 1; r <= Math.min(hoja.rowCount, 40); r++) {
  const encontrados = new Map();
  hoja.getRow(r).eachCell({ includeEmpty: false }, (cell, col) => {
    const t = norm(raw(cell.value));
    if (t && !encontrados.has(t)) encontrados.set(t, col);
  });
  const m = {};
  for (const [campo, nombres] of Object.entries(config.columnas)) {
    for (const n of nombres) {
      if (encontrados.has(norm(n))) {
        m[campo] = encontrados.get(norm(n));
        break;
      }
    }
  }
  if (config.obligatorias.every((c) => m[c])) {
    filaEnc = r;
    mapa = m;
    break;
  }
}
if (!filaEnc) {
  fail(
    `No encontré la fila de encabezados en la hoja "${hoja.name}" (busco: ${config.obligatorias
      .map((c) => config.columnas[c].join(' / '))
      .join(' y ')}).`,
  );
}
const faltantes = Object.keys(config.columnas).filter((c) => !mapa[c]);
if (faltantes.length) {
  console.warn(`⚠ Columnas no encontradas (se dejan vacías): ${faltantes.join(', ')}`);
}

// 4) Filas -----------------------------------------------------------------
const filas = [];
let omitidas = 0;
for (let r = filaEnc + 1; r <= hoja.rowCount; r++) {
  const row = hoja.getRow(r);
  const celda = (campo) => (mapa[campo] ? row.getCell(mapa[campo]).value : null);
  const f = {};
  for (const c of config.camposTexto) f[c] = toText(celda(c));
  for (const c of config.camposNumero) f[c] = toNum(celda(c));
  if (!f.cliente || f.venta_soles == null) {
    if (f.cliente || f.venta_soles != null) omitidas++;
    continue;
  }
  const m = toMes(celda('mes'));
  f.mes = m.mes;
  const anioCol = toNum(celda('anio'));
  f.anio = anioCol != null ? Math.round(anioCol) : m.anio;
  filas.push(f);
}
if (!filas.length) fail('No se leyó ninguna fila con cliente y venta. Revisa la hoja y build/config.mjs.');

// 5) Unificar variantes de mayúsculas/espacios en los campos de texto ------
for (const campo of config.camposTexto) {
  const conteo = new Map(); // minúsculas -> Map(variante -> cantidad)
  for (const f of filas) {
    const k = norm(f[campo]);
    if (!conteo.has(k)) conteo.set(k, new Map());
    conteo.get(k).set(f[campo], (conteo.get(k).get(f[campo]) || 0) + 1);
  }
  const canon = new Map();
  for (const [k, variantes] of conteo) {
    let mejor = [...variantes.entries()].sort((a, b) => b[1] - a[1])[0][0];
    if (mejor && mejor === mejor.toLowerCase()) mejor = mejor[0].toUpperCase() + mejor.slice(1);
    canon.set(k, mejor);
  }
  for (const f of filas) f[campo] = canon.get(norm(f[campo])) || 'Sin dato';
}

// 6) Salida ----------------------------------------------------------------
const salida = {
  generado: new Date().toISOString(),
  archivo: nombreArchivo,
  hoja: hoja.name,
  total: filas.length,
  filas,
};
fs.mkdirSync(path.dirname(outFile), { recursive: true });
fs.writeFileSync(outFile, JSON.stringify(salida));

const suma = (k) => filas.reduce((s, r) => s + (r[k] || 0), 0);
const fmt = (n) => n.toLocaleString('es-PE', { maximumFractionDigits: 2 });
console.log(`✔ ${nombreArchivo} · hoja "${hoja.name}" · encabezados en la fila ${filaEnc}`);
console.log(`  Filas leídas: ${filas.length}${omitidas ? ` (omitidas por datos incompletos: ${omitidas})` : ''}`);
console.log(`  Venta soles: ${fmt(suma('venta_soles'))} · Costo soles: ${fmt(suma('costo_soles'))} · Utilidad: ${fmt(suma('utilidad'))}`);
console.log(`  → ${path.relative(root, outFile)}`);
