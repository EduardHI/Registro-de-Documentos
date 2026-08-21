require('dotenv').config({ quiet: true });
const express = require('express');
const http = require('http');
const { Server } = require('socket.io');
const path = require('path');
const ExcelJS = require('exceljs');
const crypto = require('crypto');
const { createClient } = require('@supabase/supabase-js');

// ================== Conexión a Supabase ==================
const SUPABASE_URL = process.env.SUPABASE_URL;
const SUPABASE_SECRET_KEY = process.env.SUPABASE_SECRET_KEY;

if (!SUPABASE_URL || !SUPABASE_SECRET_KEY) {
  console.error('\n⚠️  Faltan variables de entorno SUPABASE_URL y/o SUPABASE_SECRET_KEY.');
  console.error('    Configúralas en tu archivo .env (local) o en Render > Environment (producción).\n');
  process.exit(1);
}

// Usamos la Secret Key (service role) porque este es el SERVIDOR, no el navegador.
// Nunca se expone al cliente — vive solo aquí, en variables de entorno.
const supabase = createClient(SUPABASE_URL, SUPABASE_SECRET_KEY);

const app = express();
const server = http.createServer(app);
const io = new Server(server);

app.use(express.json({ limit: '15mb' })); // firmas van en base64, necesitan margen
app.use(express.static(path.join(__dirname, 'public')));

// ================== Config / PIN ==================
function hashPin(pin) {
  return crypto.createHash('sha256').update(String(pin)).digest('hex');
}

app.post('/api/verificar-pin', async (req, res) => {
  const { data, error } = await supabase.from('config').select('pin_hash').eq('id', 1).single();
  if (error) return res.status(500).json({ ok: false, error: error.message });
  const ok = hashPin(req.body.pin || '') === data.pin_hash;
  res.json({ ok });
});

app.post('/api/cambiar-pin', async (req, res) => {
  const { data: cfg, error: e1 } = await supabase.from('config').select('pin_hash').eq('id', 1).single();
  if (e1) return res.status(500).json({ ok: false, error: e1.message });
  if (hashPin(req.body.pinActual || '') !== cfg.pin_hash) {
    return res.status(403).json({ ok: false, error: 'PIN actual incorrecto' });
  }
  if (!req.body.pinNuevo || String(req.body.pinNuevo).length < 4) {
    return res.status(400).json({ ok: false, error: 'El PIN nuevo debe tener al menos 4 dígitos' });
  }
  const { error: e2 } = await supabase.from('config').update({ pin_hash: hashPin(req.body.pinNuevo) }).eq('id', 1);
  if (e2) return res.status(500).json({ ok: false, error: e2.message });
  await registrarAuditoria({ usuario: req.body.usuario || 'Desconocido', accion: 'CAMBIO_PIN', detalle: 'Se actualizó el PIN de edición' });
  res.json({ ok: true });
});

// ================== Auditoría ==================
async function registrarAuditoria(entry) {
  await supabase.from('auditoria').insert({
    usuario: entry.usuario || 'Sin identificar',
    accion: entry.accion,
    mes: entry.mes || null,
    registro_id: entry.registroId || null,
    detalle: entry.detalle || ''
  });
}

app.get('/api/auditoria', async (req, res) => {
  const { data, error } = await supabase
    .from('auditoria').select('*').order('fecha', { ascending: false }).limit(200);
  if (error) return res.status(500).json({ log: [], error: error.message });
  const log = data.map(e => ({
    fecha: e.fecha, usuario: e.usuario, accion: e.accion, mes: e.mes, registroId: e.registro_id, detalle: e.detalle
  }));
  res.json({ log });
});

// ================== Utilidades ==================
function lastNMonthKeys(n) {
  const keys = [];
  const d = new Date();
  for (let i = 0; i < n; i++) {
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    keys.push(`${y}-${m}`);
    d.setMonth(d.getMonth() - 1);
  }
  return keys;
}
function signoTipo(tipoDoc) {
  if (tipoDoc === 'nota_credito') return -1;
  if (tipoDoc === 'anulada' || tipoDoc === 'especial') return 0;
  return 1;
}
// Convierte una fila de la BD (snake_case) al formato que espera el frontend (camelCase)
function filaAFrontend(r) {
  return {
    id: r.id, mes: r.mes, fecha: r.fecha, proveedor: r.proveedor, oc: r.oc, factura: r.factura,
    monto: Number(r.monto) || 0, tipoDoc: r.tipo_doc, recibidaPor: r.recibida_por,
    firmaImg: r.firma_img, fechaFirma: r.fecha_firma, creadoEn: r.creado_en, creadoPor: r.creado_por,
    historial: r.historial || []
  };
}

// ================== API: meses ==================
app.get('/api/meses', async (req, res) => {
  const { data, error } = await supabase.from('documentos').select('mes');
  if (error) return res.status(500).json({ meses: [], error: error.message });
  const meses = [...new Set(data.map(r => r.mes))].sort().reverse();
  res.json({ meses });
});

// ================== API: facturas ==================
app.get('/api/facturas/:mes', async (req, res) => {
  const { data, error } = await supabase
    .from('documentos').select('*').eq('mes', req.params.mes).order('creado_en', { ascending: true });
  if (error) return res.status(500).json({ registros: [], error: error.message });
  res.json({ mes: req.params.mes, registros: data.map(filaAFrontend) });
});

app.post('/api/facturas/:mes', async (req, res) => {
  const mes = req.params.mes;
  const nuevo = {
    id: Date.now().toString(36) + Math.random().toString(36).slice(2, 7),
    mes,
    fecha: req.body.fecha || '',
    proveedor: req.body.proveedor || '',
    oc: req.body.oc || '',
    factura: req.body.factura || '',
    monto: Number(req.body.monto) || 0,
    tipo_doc: req.body.tipoDoc || 'factura',
    recibida_por: '',
    firma_img: null,
    fecha_firma: null,
    creado_por: req.body.usuario || null,
    historial: []
  };
  const { data, error } = await supabase.from('documentos').insert(nuevo).select().single();
  if (error) return res.status(500).json({ ok: false, error: error.message });

  await registrarAuditoria({ usuario: req.body.usuario || 'Sin identificar', accion: 'CREAR', mes, registroId: nuevo.id, detalle: `${nuevo.proveedor} · Factura ${nuevo.factura}` });
  io.emit('actualizacion', { mes });
  res.json({ ok: true, registro: filaAFrontend(data) });
});

app.put('/api/facturas/:mes/:id', async (req, res) => {
  const { mes, id } = req.params;
  const { data: actual, error: eGet } = await supabase.from('documentos').select('*').eq('id', id).single();
  if (eGet || !actual) return res.status(404).json({ ok: false, error: 'No encontrado' });

  const mapaCampos = { fecha: 'fecha', proveedor: 'proveedor', oc: 'oc', factura: 'factura', monto: 'monto', tipoDoc: 'tipo_doc', recibidaPor: 'recibida_por', firmaImg: 'firma_img', fechaFirma: 'fecha_firma' };
  const updates = {};
  const cambios = [];
  Object.entries(mapaCampos).forEach(([campoFrontend, campoDb]) => {
    if (req.body[campoFrontend] !== undefined && req.body[campoFrontend] !== actual[campoDb]) {
      updates[campoDb] = req.body[campoFrontend];
      cambios.push(campoFrontend);
    }
  });

  if (cambios.length) {
    const historial = Array.isArray(actual.historial) ? actual.historial : [];
    historial.push({ fecha: new Date().toISOString(), usuario: req.body.usuario || 'Sin identificar', campos: cambios });
    updates.historial = historial;
  }

  const { data, error } = await supabase.from('documentos').update(updates).eq('id', id).select().single();
  if (error) return res.status(500).json({ ok: false, error: error.message });

  const accion = cambios.includes('firmaImg') && req.body.firmaImg ? 'FIRMAR' :
                 (cambios.includes('firmaImg') && !req.body.firmaImg ? 'QUITAR_FIRMA' : 'EDITAR');
  await registrarAuditoria({ usuario: req.body.usuario || 'Sin identificar', accion, mes, registroId: id, detalle: cambios.join(', ') });

  io.emit('actualizacion', { mes });
  res.json({ ok: true, registro: filaAFrontend(data) });
});

app.post('/api/facturas/:mes/firmar-grupo', async (req, res) => {
  const mes = req.params.mes;
  const { ids, recibidaPor, firmaImg, fechaFirma, usuario } = req.body;
  if (!Array.isArray(ids) || ids.length === 0) return res.status(400).json({ ok: false, error: 'Sin ids' });

  const { data: filas, error: eGet } = await supabase.from('documentos').select('id, historial').in('id', ids);
  if (eGet) return res.status(500).json({ ok: false, error: eGet.message });

  let afectados = 0;
  for (const fila of filas) {
    const historial = Array.isArray(fila.historial) ? fila.historial : [];
    historial.push({ fecha: new Date().toISOString(), usuario: usuario || 'Sin identificar', campos: ['firmaImg (grupo)'] });
    const { error } = await supabase.from('documentos')
      .update({ recibida_por: recibidaPor, firma_img: firmaImg, fecha_firma: fechaFirma, historial })
      .eq('id', fila.id);
    if (!error) afectados++;
  }

  await registrarAuditoria({ usuario: usuario || 'Sin identificar', accion: 'FIRMAR_GRUPO', mes, detalle: `${afectados} facturas firmadas por ${recibidaPor}` });
  io.emit('actualizacion', { mes });
  res.json({ ok: true, afectados });
});

app.delete('/api/facturas/:mes/:id', async (req, res) => {
  const { mes, id } = req.params;
  const { data: registro } = await supabase.from('documentos').select('proveedor, factura').eq('id', id).single();
  const { error } = await supabase.from('documentos').delete().eq('id', id);
  if (error) return res.status(500).json({ ok: false, error: error.message });

  await registrarAuditoria({ usuario: req.query.usuario || 'Sin identificar', accion: 'ELIMINAR', mes, registroId: id, detalle: registro ? `${registro.proveedor} · Factura ${registro.factura}` : '' });
  io.emit('actualizacion', { mes });
  res.json({ ok: true });
});

app.get('/api/buscar', async (req, res) => {
  const q = (req.query.q || '').toLowerCase().trim();
  const meses = lastNMonthKeys(5);
  const { data, error } = await supabase.from('documentos').select('*').in('mes', meses);
  if (error) return res.status(500).json({ resultados: [], error: error.message });

  let resultados = data.map(filaAFrontend).filter(r => {
    if (!q) return true;
    const texto = `${r.fecha} ${r.proveedor} ${r.oc} ${r.factura} ${r.recibidaPor}`.toLowerCase();
    return texto.includes(q);
  });
  resultados.sort((a, b) => (a.fecha < b.fecha ? 1 : -1));
  res.json({ resultados });
});

app.get('/api/gastos-por-proveedor/:mes', async (req, res) => {
  const { data, error } = await supabase.from('documentos').select('proveedor, monto, tipo_doc').eq('mes', req.params.mes);
  if (error) return res.status(500).json({ proveedores: [], error: error.message });

  const mapa = {};
  data.forEach(r => {
    const signo = signoTipo(r.tipo_doc);
    if (signo === 0) return;
    const key = (r.proveedor || 'Sin proveedor').trim();
    mapa[key] = (mapa[key] || 0) + signo * (Number(r.monto) || 0);
  });
  const resultado = Object.entries(mapa).map(([proveedor, total]) => ({ proveedor, total })).sort((a, b) => b.total - a.total);
  res.json({ mes: req.params.mes, proveedores: resultado });
});

app.get('/api/exportar/:mes', async (req, res) => {
  const mes = req.params.mes;
  const { data, error } = await supabase.from('documentos').select('*').eq('mes', mes).order('creado_en', { ascending: true });
  if (error) return res.status(500).send('Error al exportar: ' + error.message);
  const rows = data.map(filaAFrontend);

  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Registro');

  ws.mergeCells('A1:G1');
  ws.getCell('A1').value = `REGISTRO DE DOCUMENTOS - ${mes}`;
  ws.getCell('A1').font = { bold: true, size: 14 };
  ws.getCell('A1').alignment = { horizontal: 'center' };

  ws.addRow([]);
  const header = ws.addRow(['Fecha', 'Proveedor', '# O/C', '# Factura', 'Tipo', 'Monto', 'Recibida por', 'Fecha de firma']);
  header.font = { bold: true };
  header.eachCell(c => {
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E1F2' } };
    c.border = { bottom: { style: 'thin' } };
  });

  const etiquetasTipo = { factura: 'Factura', nota_credito: 'Nota de crédito', anulada: 'Anulada', especial: 'Caso especial' };
  let total = 0;
  rows.forEach(r => {
    const signo = signoTipo(r.tipoDoc);
    total += signo * (Number(r.monto) || 0);
    ws.addRow([r.fecha, r.proveedor, r.oc, r.factura, etiquetasTipo[r.tipoDoc] || 'Factura', Number(r.monto) || 0, r.recibidaPor || '', r.fechaFirma || '']);
  });

  ws.addRow([]);
  const totalRow = ws.addRow(['', '', '', '', 'TOTAL NETO', total]);
  totalRow.font = { bold: true };

  ws.columns = [{ width: 12 }, { width: 28 }, { width: 12 }, { width: 14 }, { width: 16 }, { width: 14 }, { width: 22 }, { width: 16 }];
  ws.getColumn(6).numFmt = '#,##0.00';

  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename=Documentos_${mes}.xlsx`);
  await wb.xlsx.write(res);
  res.end();
});

io.on('connection', (socket) => { socket.on('disconnect', () => {}); });

// ================== Arranque ==================
const PORT = process.env.PORT || 3000;
server.listen(PORT, () => {
  console.log('==========================================');
  console.log('  REGISTRO DE DOCUMENTOS - Servidor activo');
  console.log('==========================================');
  console.log(`  Puerto: ${PORT}`);
  console.log(`  Base de datos: Supabase (${SUPABASE_URL})`);
  console.log('==========================================');
});
