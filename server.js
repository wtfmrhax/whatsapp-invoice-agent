/**
 * Agente WhatsApp para Tracking de Facturas
 * ------------------------------------------
 * Recibe facturas por WhatsApp, extrae datos con OCR,
 * categoriza gastos y mantiene un dashboard en Excel.
 * 
 * Stack: Node.js + Express + WhatsApp Cloud API + Tesseract OCR
 */

const express = require('express');
const axios = require('axios');
const Tesseract = require('tesseract.js');
const ExcelJS = require('exceljs');
const multer = require('multer');
const path = require('path');
const fs = require('fs');

const app = express();
app.use(express.json());

// ============================================================
// CONFIGURACIÓN - Reemplaza con tus credenciales de Meta
// ============================================================
const CONFIG = {
  WHATSAPP_TOKEN: process.env.WHATSAPP_TOKEN || 'TU_TOKEN_AQUI',
  WHATSAPP_PHONE_ID: process.env.WHATSAPP_PHONE_ID || 'TU_PHONE_ID',
  VERIFY_TOKEN: process.env.VERIFY_TOKEN || 'mi_token_secreto_123',
  EXCEL_PATH: path.join(__dirname, 'data', 'facturas_dashboard.xlsx'),
  PORT: process.env.PORT || 3000,
};

// Crear directorio de datos si no existe
if (!fs.existsSync(path.join(__dirname, 'data'))) {
  fs.mkdirSync(path.join(__dirname, 'data'), { recursive: true });
}
if (!fs.existsSync(path.join(__dirname, 'temp'))) {
  fs.mkdirSync(path.join(__dirname, 'temp'), { recursive: true });
}

// ============================================================
// CATEGORÍAS DE GASTOS
// ============================================================
const CATEGORIAS = {
  alimentacion: ['restaurante', 'comida', 'supermercado', 'mercado', 'café', 'pizza', 'burger', 'pollo', 'carne', 'uber eats', 'rappi', 'didi food'],
  transporte: ['gasolina', 'uber', 'taxi', 'estacionamiento', 'peaje', 'metro', 'bus', 'didi', 'cabify'],
  servicios: ['luz', 'agua', 'gas', 'internet', 'telefono', 'celular', 'cable', 'electricidad', 'cfe'],
  salud: ['farmacia', 'doctor', 'hospital', 'consultorio', 'laboratorio', 'dentista', 'óptica', 'medicina'],
  entretenimiento: ['cine', 'netflix', 'spotify', 'teatro', 'concierto', 'museo', 'parque', 'juego'],
  hogar: ['mueble', 'ferretería', 'home depot', 'limpieza', 'decoración', 'reparación', 'plomero', 'electricista'],
  educacion: ['libro', 'curso', 'universidad', 'escuela', 'capacitación', 'udemy', 'coursera'],
  ropa: ['tienda', 'zara', 'h&m', 'nike', 'adidas', 'zapatos', 'ropa', 'vestimenta'],
  tecnologia: ['amazon', 'apple', 'samsung', 'computadora', 'laptop', 'celular', 'software', 'app'],
  otros: []
};

// ============================================================
// 1. WEBHOOK - Verificación (GET) y Recepción de mensajes (POST)
// ============================================================

// Meta envía un GET para verificar tu webhook
app.get('/webhook', (req, res) => {
  const mode = req.query['hub.mode'];
  const token = req.query['hub.verify_token'];
  const challenge = req.query['hub.challenge'];

  if (mode === 'subscribe' && token === CONFIG.VERIFY_TOKEN) {
    console.log('✅ Webhook verificado correctamente');
    return res.status(200).send(challenge);
  }
  return res.sendStatus(403);
});

// Meta envía un POST cada vez que recibes un mensaje
app.post('/webhook', async (req, res) => {
  // Responder rápido a Meta (tienen timeout de 20s)
  res.sendStatus(200);

  try {
    const entry = req.body?.entry?.[0];
    const changes = entry?.changes?.[0];
    const message = changes?.value?.messages?.[0];

    if (!message) return;

    const from = message.from; // Número del remitente
    const messageType = message.type;

    console.log(`📩 Mensaje recibido de ${from} | Tipo: ${messageType}`);

    // Procesar según tipo de mensaje
    if (messageType === 'image') {
      await procesarImagen(message, from);
    } else if (messageType === 'document') {
      await procesarDocumento(message, from);
    } else if (messageType === 'text') {
      await procesarTexto(message.text.body, from);
    } else {
      await enviarMensaje(from, '📎 Por favor envía tu factura como *imagen* o *documento PDF*.\n\nTambién puedes escribir:\n• *resumen* - Ver resumen del mes\n• *categorías* - Ver gastos por categoría\n• *últimas* - Ver últimas 5 facturas');
    }
  } catch (error) {
    console.error('❌ Error procesando mensaje:', error.message);
  }
});

// ============================================================
// 2. PROCESAMIENTO DE FACTURAS
// ============================================================

async function procesarImagen(message, from) {
  try {
    await enviarMensaje(from, '🔍 Procesando tu factura... Dame un momento.');

    // Descargar imagen de WhatsApp
    const mediaId = message.image.id;
    const imagePath = await descargarMedia(mediaId, 'jpg');

    // OCR - Extraer texto de la imagen
    const textoExtraido = await extraerTextoOCR(imagePath);
    console.log('📝 Texto extraído:', textoExtraido.substring(0, 200));

    // Extraer datos de la factura
    const datosFactura = extraerDatosFactura(textoExtraido);

    // Guardar en Excel
    await guardarEnExcel(datosFactura);

    // Responder al usuario
    const respuesta = formatearRespuesta(datosFactura);
    await enviarMensaje(from, respuesta);

    // Limpiar archivo temporal
    fs.unlinkSync(imagePath);
  } catch (error) {
    console.error('❌ Error procesando imagen:', error);
    await enviarMensaje(from, '⚠️ No pude procesar la imagen. Asegúrate de que la factura sea legible e intenta de nuevo.');
  }
}

async function procesarDocumento(message, from) {
  try {
    await enviarMensaje(from, '📄 Procesando tu documento... Dame un momento.');

    const mediaId = message.document.id;
    const ext = message.document.filename?.split('.').pop() || 'pdf';
    const docPath = await descargarMedia(mediaId, ext);

    // Para PDFs usamos OCR sobre la primera página
    const textoExtraido = await extraerTextoOCR(docPath);
    const datosFactura = extraerDatosFactura(textoExtraido);

    await guardarEnExcel(datosFactura);

    const respuesta = formatearRespuesta(datosFactura);
    await enviarMensaje(from, respuesta);

    fs.unlinkSync(docPath);
  } catch (error) {
    console.error('❌ Error procesando documento:', error);
    await enviarMensaje(from, '⚠️ No pude procesar el documento. Intenta enviarlo como imagen.');
  }
}

async function procesarTexto(texto, from) {
  const comando = texto.toLowerCase().trim();

  if (comando === 'resumen' || comando === 'summary') {
    const resumen = await obtenerResumenMes();
    await enviarMensaje(from, resumen);
  } else if (comando === 'categorías' || comando === 'categorias') {
    const cats = await obtenerGastosPorCategoria();
    await enviarMensaje(from, cats);
  } else if (comando === 'últimas' || comando === 'ultimas') {
    const ultimas = await obtenerUltimasFacturas(5);
    await enviarMensaje(from, ultimas);
  } else if (comando === 'ayuda' || comando === 'help') {
    await enviarMensaje(from, `🤖 *Agente de Facturas*\n\nEnvíame una factura (foto o PDF) y la registro automáticamente.\n\n*Comandos disponibles:*\n• *resumen* - Resumen del mes actual\n• *categorías* - Gastos por categoría\n• *últimas* - Últimas 5 facturas\n• *ayuda* - Este mensaje`);
  } else {
    // Intentar parsear como factura manual: "Gasolina $500"
    const facturaManual = parsearFacturaManual(texto);
    if (facturaManual) {
      await guardarEnExcel(facturaManual);
      const respuesta = formatearRespuesta(facturaManual);
      await enviarMensaje(from, respuesta);
    } else {
      await enviarMensaje(from, '💡 Envía una foto de tu factura o escribe el gasto así:\n*Supermercado $1,500*\n\nEscribe *ayuda* para ver todos los comandos.');
    }
  }
}

// ============================================================
// 3. OCR Y EXTRACCIÓN DE DATOS
// ============================================================

async function extraerTextoOCR(filePath) {
  const { data: { text } } = await Tesseract.recognize(filePath, 'spa+eng', {
    logger: m => { if (m.status === 'recognizing text') process.stdout.write('.'); }
  });
  console.log('\n');
  return text;
}

function extraerDatosFactura(texto) {
  const ahora = new Date();

  // Extraer monto (busca patrones como $1,234.56 o Total: 1234)
  const montoRegex = /\$\s?([\d,]+\.?\d{0,2})|total[:\s]*\$?\s?([\d,]+\.?\d{0,2})|monto[:\s]*\$?\s?([\d,]+\.?\d{0,2})|importe[:\s]*\$?\s?([\d,]+\.?\d{0,2})/gi;
  let montos = [];
  let match;
  while ((match = montoRegex.exec(texto)) !== null) {
    const valor = (match[1] || match[2] || match[3] || match[4]).replace(/,/g, '');
    montos.push(parseFloat(valor));
  }
  // Tomar el monto más grande (generalmente es el total)
  const monto = montos.length > 0 ? Math.max(...montos) : 0;

  // Extraer fecha
  const fechaRegex = /(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/;
  const fechaMatch = texto.match(fechaRegex);
  let fecha = ahora;
  if (fechaMatch) {
    const [, dia, mes, anio] = fechaMatch;
    const anioCompleto = anio.length === 2 ? `20${anio}` : anio;
    fecha = new Date(`${anioCompleto}-${mes.padStart(2, '0')}-${dia.padStart(2, '0')}`);
    if (isNaN(fecha.getTime())) fecha = ahora;
  }

  // Extraer proveedor/comercio (primera línea significativa)
  const lineas = texto.split('\n').filter(l => l.trim().length > 3);
  const proveedor = lineas[0]?.trim().substring(0, 50) || 'No identificado';

  // Detectar RFC
  const rfcRegex = /[A-Z&Ñ]{3,4}\d{6}[A-Z\d]{3}/;
  const rfcMatch = texto.match(rfcRegex);
  const rfc = rfcMatch ? rfcMatch[0] : '';

  // Categorizar
  const categoria = detectarCategoria(texto);

  return {
    fecha,
    proveedor,
    monto,
    categoria,
    rfc,
    textoOriginal: texto.substring(0, 500),
    metodo: 'OCR',
    registrado: ahora,
  };
}

function parsearFacturaManual(texto) {
  // Formato: "Concepto $monto" o "Concepto monto"
  const regex = /^(.+?)\s*\$?\s*([\d,]+\.?\d{0,2})\s*$/;
  const match = texto.match(regex);
  if (!match) return null;

  const concepto = match[1].trim();
  const monto = parseFloat(match[2].replace(/,/g, ''));
  if (monto <= 0 || isNaN(monto)) return null;

  return {
    fecha: new Date(),
    proveedor: concepto,
    monto,
    categoria: detectarCategoria(concepto),
    rfc: '',
    textoOriginal: texto,
    metodo: 'Manual',
    registrado: new Date(),
  };
}

function detectarCategoria(texto) {
  const textoLower = texto.toLowerCase();
  for (const [categoria, keywords] of Object.entries(CATEGORIAS)) {
    if (categoria === 'otros') continue;
    for (const keyword of keywords) {
      if (textoLower.includes(keyword)) return categoria;
    }
  }
  return 'otros';
}

// ============================================================
// 4. COMUNICACIÓN CON WHATSAPP API
// ============================================================

async function descargarMedia(mediaId, extension) {
  // Paso 1: Obtener URL del archivo
  const urlResp = await axios.get(`https://graph.facebook.com/v18.0/${mediaId}`, {
    headers: { Authorization: `Bearer ${CONFIG.WHATSAPP_TOKEN}` }
  });
  const mediaUrl = urlResp.data.url;

  // Paso 2: Descargar el archivo
  const fileResp = await axios.get(mediaUrl, {
    headers: { Authorization: `Bearer ${CONFIG.WHATSAPP_TOKEN}` },
    responseType: 'arraybuffer'
  });

  const filePath = path.join(__dirname, 'temp', `factura_${Date.now()}.${extension}`);
  fs.writeFileSync(filePath, fileResp.data);
  return filePath;
}

async function enviarMensaje(to, body) {
  try {
    await axios.post(
      `https://graph.facebook.com/v18.0/${CONFIG.WHATSAPP_PHONE_ID}/messages`,
      {
        messaging_product: 'whatsapp',
        to,
        type: 'text',
        text: { body }
      },
      { headers: { Authorization: `Bearer ${CONFIG.WHATSAPP_TOKEN}`, 'Content-Type': 'application/json' } }
    );
    console.log(`📤 Mensaje enviado a ${to}`);
  } catch (error) {
    console.error('❌ Error enviando mensaje:', error.response?.data || error.message);
  }
}

// ============================================================
// 5. GESTIÓN DEL EXCEL / DASHBOARD
// ============================================================

async function inicializarExcel() {
  if (fs.existsSync(CONFIG.EXCEL_PATH)) return;

  const wb = new ExcelJS.Workbook();

  // Hoja 1: Registro de Facturas
  const ws = wb.addWorksheet('Facturas', {
    properties: { tabColor: { argb: '2563EB' } }
  });

  ws.columns = [
    { header: 'ID', key: 'id', width: 8 },
    { header: 'Fecha', key: 'fecha', width: 14 },
    { header: 'Proveedor', key: 'proveedor', width: 30 },
    { header: 'Monto', key: 'monto', width: 15 },
    { header: 'Categoría', key: 'categoria', width: 18 },
    { header: 'RFC', key: 'rfc', width: 18 },
    { header: 'Método', key: 'metodo', width: 12 },
    { header: 'Registrado', key: 'registrado', width: 20 },
  ];

  // Estilo de encabezado
  ws.getRow(1).eachCell(cell => {
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: '1E3A5F' } };
    cell.font = { bold: true, color: { argb: 'FFFFFF' }, size: 11, name: 'Arial' };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = {
      bottom: { style: 'medium', color: { argb: '2563EB' } }
    };
  });
  ws.getRow(1).height = 28;

  // Hoja 2: Resumen por Categoría
  const wsResumen = wb.addWorksheet('Resumen', {
    properties: { tabColor: { argb: '10B981' } }
  });
  wsResumen.columns = [
    { header: 'Categoría', key: 'categoria', width: 20 },
    { header: 'Total Gastado', key: 'total', width: 18 },
    { header: '# Facturas', key: 'cantidad', width: 14 },
    { header: 'Promedio', key: 'promedio', width: 15 },
    { header: '% del Total', key: 'porcentaje', width: 14 },
  ];
  wsResumen.getRow(1).eachCell(cell => {
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: '065F46' } };
    cell.font = { bold: true, color: { argb: 'FFFFFF' }, size: 11, name: 'Arial' };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
  });
  wsResumen.getRow(1).height = 28;

  // Hoja 3: Resumen Mensual
  const wsMensual = wb.addWorksheet('Mensual', {
    properties: { tabColor: { argb: 'F59E0B' } }
  });
  wsMensual.columns = [
    { header: 'Mes', key: 'mes', width: 18 },
    { header: 'Total Gastado', key: 'total', width: 18 },
    { header: '# Facturas', key: 'cantidad', width: 14 },
    { header: 'Gasto Promedio', key: 'promedio', width: 16 },
    { header: 'Mayor Gasto', key: 'mayor', width: 16 },
  ];
  wsMensual.getRow(1).eachCell(cell => {
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: '92400E' } };
    cell.font = { bold: true, color: { argb: 'FFFFFF' }, size: 11, name: 'Arial' };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
  });
  wsMensual.getRow(1).height = 28;

  await wb.xlsx.writeFile(CONFIG.EXCEL_PATH);
  console.log('📊 Excel inicializado:', CONFIG.EXCEL_PATH);
}

async function guardarEnExcel(datos) {
  await inicializarExcel();

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(CONFIG.EXCEL_PATH);
  const ws = wb.getWorksheet('Facturas');

  const nuevoId = ws.rowCount; // rowCount incluye header
  const fila = ws.addRow({
    id: nuevoId,
    fecha: datos.fecha,
    proveedor: datos.proveedor,
    monto: datos.monto,
    categoria: datos.categoria.charAt(0).toUpperCase() + datos.categoria.slice(1),
    rfc: datos.rfc,
    metodo: datos.metodo,
    registrado: datos.registrado,
  });

  // Formato de la fila
  fila.getCell('monto').numFmt = '$#,##0.00';
  fila.getCell('fecha').numFmt = 'DD/MM/YYYY';
  fila.getCell('registrado').numFmt = 'DD/MM/YYYY HH:mm';

  // Color alterno
  if (nuevoId % 2 === 0) {
    fila.eachCell(cell => {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'F0F7FF' } };
    });
  }

  // Actualizar hoja de resumen
  await actualizarResumen(wb);

  await wb.xlsx.writeFile(CONFIG.EXCEL_PATH);
  console.log(`💾 Factura #${nuevoId} guardada en Excel`);
}

async function actualizarResumen(wb) {
  const wsFacturas = wb.getWorksheet('Facturas');
  const wsResumen = wb.getWorksheet('Resumen');
  const wsMensual = wb.getWorksheet('Mensual');

  // Recopilar datos
  const facturas = [];
  wsFacturas.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;
    facturas.push({
      fecha: row.getCell('fecha').value,
      monto: parseFloat(row.getCell('monto').value) || 0,
      categoria: (row.getCell('categoria').value || 'Otros').toString(),
    });
  });

  if (facturas.length === 0) return;

  const totalGeneral = facturas.reduce((sum, f) => sum + f.monto, 0);

  // Resumen por categoría
  const porCategoria = {};
  for (const f of facturas) {
    if (!porCategoria[f.categoria]) porCategoria[f.categoria] = { total: 0, count: 0 };
    porCategoria[f.categoria].total += f.monto;
    porCategoria[f.categoria].count += 1;
  }

  // Limpiar y reescribir resumen
  while (wsResumen.rowCount > 1) wsResumen.spliceRows(2, 1);
  for (const [cat, data] of Object.entries(porCategoria).sort((a, b) => b[1].total - a[1].total)) {
    const row = wsResumen.addRow({
      categoria: cat,
      total: data.total,
      cantidad: data.count,
      promedio: data.total / data.count,
      porcentaje: totalGeneral > 0 ? data.total / totalGeneral : 0,
    });
    row.getCell('total').numFmt = '$#,##0.00';
    row.getCell('promedio').numFmt = '$#,##0.00';
    row.getCell('porcentaje').numFmt = '0.0%';
  }

  // Resumen mensual
  const porMes = {};
  for (const f of facturas) {
    let fecha = f.fecha;
    if (!(fecha instanceof Date)) fecha = new Date(fecha);
    if (isNaN(fecha.getTime())) continue;
    const key = `${fecha.getFullYear()}-${String(fecha.getMonth() + 1).padStart(2, '0')}`;
    if (!porMes[key]) porMes[key] = { total: 0, count: 0, mayor: 0 };
    porMes[key].total += f.monto;
    porMes[key].count += 1;
    porMes[key].mayor = Math.max(porMes[key].mayor, f.monto);
  }

  while (wsMensual.rowCount > 1) wsMensual.spliceRows(2, 1);
  for (const [mes, data] of Object.entries(porMes).sort()) {
    const row = wsMensual.addRow({
      mes,
      total: data.total,
      cantidad: data.count,
      promedio: data.total / data.count,
      mayor: data.mayor,
    });
    row.getCell('total').numFmt = '$#,##0.00';
    row.getCell('promedio').numFmt = '$#,##0.00';
    row.getCell('mayor').numFmt = '$#,##0.00';
  }
}

// ============================================================
// 6. CONSULTAS / REPORTES POR WHATSAPP
// ============================================================

async function obtenerResumenMes() {
  await inicializarExcel();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(CONFIG.EXCEL_PATH);
  const ws = wb.getWorksheet('Facturas');

  const ahora = new Date();
  const mesActual = ahora.getMonth();
  const anioActual = ahora.getFullYear();
  let total = 0, count = 0;

  ws.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;
    let fecha = row.getCell('fecha').value;
    if (!(fecha instanceof Date)) fecha = new Date(fecha);
    if (fecha.getMonth() === mesActual && fecha.getFullYear() === anioActual) {
      total += parseFloat(row.getCell('monto').value) || 0;
      count++;
    }
  });

  const meses = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];
  return `📊 *Resumen ${meses[mesActual]} ${anioActual}*\n\n💰 Total gastado: $${total.toLocaleString('es-MX', { minimumFractionDigits: 2 })}\n📄 Facturas registradas: ${count}\n📈 Promedio por factura: $${count > 0 ? (total / count).toLocaleString('es-MX', { minimumFractionDigits: 2 }) : '0.00'}`;
}

async function obtenerGastosPorCategoria() {
  await inicializarExcel();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(CONFIG.EXCEL_PATH);
  const ws = wb.getWorksheet('Facturas');

  const categorias = {};
  ws.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;
    const cat = (row.getCell('categoria').value || 'Otros').toString();
    const monto = parseFloat(row.getCell('monto').value) || 0;
    categorias[cat] = (categorias[cat] || 0) + monto;
  });

  const sorted = Object.entries(categorias).sort((a, b) => b[1] - a[1]);
  let texto = '📂 *Gastos por Categoría*\n\n';
  const emojis = { Alimentacion: '🍔', Transporte: '🚗', Servicios: '💡', Salud: '🏥', Entretenimiento: '🎬', Hogar: '🏠', Educacion: '📚', Ropa: '👔', Tecnologia: '💻', Otros: '📦' };

  for (const [cat, total] of sorted) {
    const emoji = emojis[cat] || '📦';
    texto += `${emoji} *${cat}*: $${total.toLocaleString('es-MX', { minimumFractionDigits: 2 })}\n`;
  }
  return texto;
}

async function obtenerUltimasFacturas(n) {
  await inicializarExcel();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(CONFIG.EXCEL_PATH);
  const ws = wb.getWorksheet('Facturas');

  const facturas = [];
  ws.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;
    facturas.push({
      proveedor: row.getCell('proveedor').value,
      monto: parseFloat(row.getCell('monto').value) || 0,
      categoria: row.getCell('categoria').value,
      fecha: row.getCell('fecha').value,
    });
  });

  const ultimas = facturas.slice(-n);
  let texto = `📋 *Últimas ${ultimas.length} facturas*\n\n`;
  for (const f of ultimas.reverse()) {
    let fecha = f.fecha;
    if (!(fecha instanceof Date)) fecha = new Date(fecha);
    const fechaStr = !isNaN(fecha.getTime()) ? fecha.toLocaleDateString('es-MX') : 'N/A';
    texto += `• *${f.proveedor}* - $${f.monto.toLocaleString('es-MX', { minimumFractionDigits: 2 })} (${f.categoria}) - ${fechaStr}\n`;
  }
  return texto;
}

// ============================================================
// 7. FORMATEADOR DE RESPUESTA
// ============================================================

function formatearRespuesta(datos) {
  const monto = datos.monto.toLocaleString('es-MX', { minimumFractionDigits: 2 });
  let fecha;
  if (datos.fecha instanceof Date) {
    fecha = datos.fecha.toLocaleDateString('es-MX');
  } else {
    fecha = new Date(datos.fecha).toLocaleDateString('es-MX');
  }

  const emojis = { alimentacion: '🍔', transporte: '🚗', servicios: '💡', salud: '🏥', entretenimiento: '🎬', hogar: '🏠', educacion: '📚', ropa: '👔', tecnologia: '💻', otros: '📦' };
  const emoji = emojis[datos.categoria] || '📦';

  return `✅ *Factura Registrada*\n\n${emoji} *${datos.proveedor}*\n💰 Monto: *$${monto}*\n📅 Fecha: ${fecha}\n📂 Categoría: ${datos.categoria.charAt(0).toUpperCase() + datos.categoria.slice(1)}\n${datos.rfc ? `🏢 RFC: ${datos.rfc}\n` : ''}📝 Método: ${datos.metodo}\n\n_Escribe *resumen* para ver tu balance del mes_`;
}

// ============================================================
// 8. INICIO DEL SERVIDOR
// ============================================================

app.get('/', (req, res) => {
  res.json({
    status: 'active',
    agent: 'WhatsApp Invoice Tracker',
    version: '1.0.0',
    uptime: process.uptime(),
    endpoints: {
      webhook: '/webhook',
      health: '/'
    }
  });
});

// Health check para que Render sepa que el servicio está vivo
app.get('/health', (req, res) => {
  res.status(200).send('OK');
});

app.listen(CONFIG.PORT, async () => {
  await inicializarExcel();
  console.log(`
  ╔══════════════════════════════════════════╗
  ║  🤖 Agente WhatsApp de Facturas v1.0    ║
  ║  📡 Servidor: http://localhost:${CONFIG.PORT}     ║
  ║  📊 Excel: ${CONFIG.EXCEL_PATH.split('/').pop().padEnd(28)}║
  ╚══════════════════════════════════════════╝
  `);
});

module.exports = app;
