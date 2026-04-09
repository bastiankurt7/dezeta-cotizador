const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, BorderStyle, WidthType, ShadingType, VerticalAlign,
  ImageRun, UnderlineType
} = require("docx");
const fs   = require("fs");
const path = require("path");

const SRC = path.join(__dirname);
const logoData  = fs.readFileSync(path.join(SRC, "logo_dezeta.jpg"));
const foto1Data = fs.readFileSync(path.join(SRC, "equipo_foto1.png"));
const foto2Data = fs.readFileSync(path.join(SRC, "equipo_foto2.png"));

// ─── COLORES ──────────────────────────────────────────────────────────────
const NAVY  = "0B3C6E";
const WHITE = "FFFFFF";
const LGRAY = "F5F7FA";
const MGRAY = "CCCCCC";
const DGRAY = "555555";
const BLACK = "1A1A1A";
const GREEN = "0F6E56";

const CONTENT = 9746; // A4 con margenes 1080 DXA c/lado

// ─── BORDES ───────────────────────────────────────────────────────────────
const nil      = { style: BorderStyle.NIL, size: 0, color: WHITE };
const thin     = { style: BorderStyle.SINGLE, size: 1, color: MGRAY };
const navyLine = { style: BorderStyle.SINGLE, size: 12, color: NAVY };
const nilB     = { top: nil,      bottom: nil,      left: nil, right: nil };
const btmOnlyB = { top: nil,      bottom: thin,     left: nil, right: nil };
const navyTopB = { top: { style: BorderStyle.SINGLE, size: 8, color: NAVY }, bottom: thin, left: nil, right: nil };

// ─── HELPERS ──────────────────────────────────────────────────────────────
function tc(children, opts) {
  opts = opts || {};
  return new TableCell({
    width:         { size: opts.w || 1000, type: WidthType.DXA },
    shading:       opts.fill ? { fill: opts.fill, type: ShadingType.CLEAR } : undefined,
    borders:       opts.borders || { top: thin, bottom: thin, left: thin, right: thin },
    margins:       { top: opts.mt || 80, bottom: opts.mb || 80, left: opts.ml || 120, right: opts.mr || 120 },
    verticalAlign: opts.va || VerticalAlign.TOP,
    columnSpan:    opts.span,
    children:      Array.isArray(children) ? children : [children],
  });
}

function tbl(rows, colWidths) {
  var total = colWidths.reduce(function(a, b) { return a + b; }, 0);
  return new Table({
    width:        { size: total, type: WidthType.DXA },
    columnWidths: colWidths,
    borders:      { top: nil, bottom: nil, left: nil, right: nil, insideH: nil, insideV: nil },
    rows:         rows,
  });
}

function row(cells) { return new TableRow({ children: cells }); }

function p(children, opts) {
  opts = opts || {};
  return new Paragraph({
    alignment: opts.align || AlignmentType.LEFT,
    spacing:   { before: opts.before || 0, after: opts.after || 0 },
    border:    opts.border,
    children:  Array.isArray(children) ? children : [children],
  });
}

function r(text, opts) {
  opts = opts || {};
  return new TextRun({
    text:      String(text),
    font:      "Arial",
    size:      opts.size  || 18,
    bold:      opts.bold  || false,
    italics:   opts.ital  || false,
    color:     opts.color || BLACK,
    underline: opts.ul    ? { type: UnderlineType.SINGLE } : undefined,
  });
}

function sp(n) { return p(r(""), { after: (n || 1) * 60 }); }

function img(data, type, w, h) {
  return new ImageRun({ data: data, type: type, transformation: { width: w, height: h } });
}

function sectionHdr(text) {
  return tbl(
    [row([tc(p(r(text, { bold: true, size: 18, color: WHITE })), { w: CONTENT, fill: NAVY, borders: nilB, mt: 80, mb: 80 })])],
    [CONTENT]
  );
}

function configTbl(items) {
  var W1 = Math.round(CONTENT * 0.36), W2 = CONTENT - W1;
  return tbl(items.map(function(item, i) {
    var fill = i % 2 === 0 ? WHITE : LGRAY;
    return row([
      tc(p(r(item.en, { bold: true, size: 17 })), { w: W1, fill: fill, borders: btmOnlyB }),
      tc(p(r(item.es, { size: 17 })),             { w: W2, fill: fill, borders: btmOnlyB }),
    ]);
  }), [W1, W2]);
}

function txTbl(items) {
  var W1 = Math.round(CONTENT * 0.28), W2 = CONTENT - W1;
  return tbl(items.map(function(item, i) {
    var fill = i % 2 === 0 ? WHITE : LGRAY;
    var desc = item.desc + (item.is4d ? " (+USD 6.500 en combo)" : "");
    return row([
      tc(p(r(item.code, { bold: true, size: 17 })), { w: W1, fill: fill, borders: btmOnlyB }),
      tc(p(r(desc,      { size: 17 })),              { w: W2, fill: fill, borders: btmOnlyB }),
    ]);
  }), [W1, W2]);
}

function priceTbl(items) {
  var W1 = Math.round(CONTENT * 0.72), W2 = CONTENT - W1;
  var rows = items.map(function(item, i) {
    var fill  = i % 2 === 0 ? WHITE : LGRAY;
    var color = item.neg ? "993C1D" : item.pos ? GREEN : BLACK;
    return row([
      tc(p(r(item.desc, { size: 18, color: color })),
         { w: W1, fill: fill, borders: btmOnlyB }),
      tc(p(r(item.monto, { size: 18, color: color }), { align: AlignmentType.RIGHT }),
         { w: W2, fill: fill, borders: btmOnlyB }),
    ]);
  });
  return tbl(rows, [W1, W2]);
}

function condLine(label, value) {
  return p([r(label + ": ", { bold: true, size: 18, ul: true }), r(value, { size: 18 })], { after: 120 });
}

// ─── GENERADOR PRINCIPAL ──────────────────────────────────────────────────
function generarDocx(cot) {
  /*
   * cot = {
   *   cliente, ruc, contacto, ciudad, fecha, ejecutivo, condPago, obs,
   *   equipo:     { label, serie, socket, base, adj_tx_menos },
   *   especialidad: string,
   *   txSelBase:  [{ code, nombre, price }],   // TX base del combo que quedaron
   *   txExtra:    [{ code, nombre, price }],   // TX adicionales (precio lista)
   *   tx4D:       [{ code, nombre }],          // TX 4D dentro del combo
   *   txQuitados: number,                       // cuantos base se sacaron
   *   software:   [string],
   *   accesorios: [{ nombre, precio }],
   *   totalUSD:   number,
   *   esCuotas:   bool,
   *   anticipo:   number,
   *   cuota:      number,
   * }
   */
  var eq   = cot.equipo;
  var adj  = (-(cot.txQuitados || 0) * eq.adj_tx_menos)
           + cot.txExtra.reduce(function(s, t) { return s + t.price; }, 0)
           + cot.tx4D.length * 6500;
  var accTotal = cot.accesorios.reduce(function(s, a) { return s + a.precio; }, 0);
  var total    = eq.base + adj + accTotal;
  var gs       = Math.round(total * 7850);

  // ── Membrete ──────────────────────────────────────────────────────────
  var WL = Math.round(CONTENT * 0.62), WR = CONTENT - WL;
  var lW = 400, lH = Math.round(400 * 628 / 2500);
  var letterhead = tbl([row([
    tc(p(img(logoData, "jpg", lW, lH)),
       { w: WL, borders: { top: nil, bottom: navyLine, left: nil, right: nil }, mt: 60, mb: 120, ml: 0 }),
    tc([
      p(r("Itapua 273 c/ Sacramento",         { size: 16, color: DGRAY }), { after: 20 }),
      p(r("+595-21-280-949 / +595-21-280-893", { size: 16, color: DGRAY }), { after: 20 }),
      p(r("+595-21-280-898 / +595-21-280-914", { size: 16, color: DGRAY }), { after: 20 }),
      p(r("www.dezeta.com.py",                 { size: 16, color: NAVY, bold: true })),
    ], { w: WR, borders: { top: nil, bottom: navyLine, left: nil, right: nil }, mt: 60, mb: 80, va: VerticalAlign.BOTTOM }),
  ])], [WL, WR]);

  // ── Intro ─────────────────────────────────────────────────────────────
  var intro = [
    sp(1),
    p(r((cot.ciudad || "Asuncion") + ", " + cot.fecha, { size: 18 }), { after: 160 }),
    p([r("Ref: ", { size: 18 }), r(eq.label, { size: 18, ul: true, ital: true })], { after: 200 }),
    p(r("Dirigido A:", { bold: true, size: 18 }), { after: 60 }),
    p(r(cot.cliente || "[Cliente]", { bold: true, size: 20 }), { after: 40 }),
    p(r("Presente", { size: 18, ul: true }), { after: 200 }),
    p(r("De nuestra mayor consideracion:", { size: 18 }), { after: 160 }),
    p(r("Tenemos el agrado de dirigirnos a Ud. a fin de presentarle nuestra propuesta tecnica y comercial para la adquisicion de un Ecografo Mindray, modelo " + eq.label + ".", { size: 18 })),
  ];

  // ── Foto + titulo equipo ───────────────────────────────────────────────
  var WT = Math.round(CONTENT * 0.52), WF2 = Math.round(CONTENT * 0.27), WF1 = CONTENT - WT - WF2;
  var f2H = 320, f2W = Math.round(320 * 223 / 484);
  var f1H = 210, f1W = Math.round(210 * 120 / 300);
  var equipHeader = [
    sp(1),
    tbl([row([
      tc([
        p(r(eq.label,                    { bold: true, size: 36, color: NAVY }), { after: 80 }),
        p(r("Sistema de ultrasonido de diagnostico", { size: 20, color: DGRAY })),
      ], { w: WT, borders: nilB, va: VerticalAlign.CENTER }),
      tc(p(img(foto2Data, "png", f2W, f2H), { align: AlignmentType.CENTER }), { w: WF2, borders: nilB, va: VerticalAlign.BOTTOM }),
      tc(p(img(foto1Data, "png", f1W, f1H), { align: AlignmentType.CENTER }), { w: WF1, borders: nilB, va: VerticalAlign.BOTTOM }),
    ])], [WT, WF2, WF1]),
    sp(1),
  ];

  // ── Tablas de configuracion ────────────────────────────────────────────
  var allTx = cot.txSelBase.concat(cot.txExtra, cot.tx4D);
  var txItems = allTx.map(function(t) {
    return { code: t.code, desc: t.nombre || t.code, is4d: t.is4d };
  });

  var configBase = [
    { en: eq.label + " Main Unit", es: "Unidad principal con plataforma ZST+, pantalla Full HD, brazo articulado de monitor." },
    { en: "Pantalla tactil multi-gesto", es: eq.socket === "s" ? "Pantalla tactil flotante 13.3\" o 15.6\" segun modelo." : "Monitor LED 15.6\"." },
    { en: "Conectores de transductores", es: eq.serie === "MX" ? "1-3 puertos activos segun modelo." : "3-5 puertos activos segun modelo." },
    { en: "Modos de imagen", es: "B/M/PW/HPRF/Color/Color M/Power/Directional Power Doppler Flow Imaging." },
    { en: "iBeam / iTouch / iZoom", es: "Composicion de imagen por angulos multiples, optimizacion automatica y zoom sin perdida." },
    { en: "iStation Patient Management", es: "Software de gestion de informacion del paciente." },
    { en: "u-Link", es: "Transmision instantanea de datos medicos e integracion de dispositivos." },
    { en: "Almacenamiento", es: "256GB SSD (MX serie) / 512GB-1TB HDD/SSD (Consona serie)." },
    { en: "HDMI + USB 3.0", es: "Salida HDMI y multiples puertos USB." },
    { en: "Wireless integrado", es: "Adaptador WiFi incorporado. GalleryDrop, Email Share, u-Link." },
  ];

  var hardwareBase = [
    { en: "Teclado PC", es: "Teclado fisico para entrada de datos." },
    { en: "Multifunction Module", es: "Hardware para funcion CW y 4D." },
    { en: "GPU", es: "Aceleracion de procesamiento de imagenes." },
    { en: "Gel Warmer", es: "Calentador de gel incorporado." },
  ];

  var basicPackItems = [
    { en: "DICOM Basic",              es: "DICOM Print y DICOM Storage." },
    { en: "DICOM Worklist",           es: "Integracion con lista de trabajo DICOM." },
    { en: "Shared Service Package",   es: "Obstetricia, pediatria, ginecologia, abdomen, urologia, partes pequenas, vascular, nervios, urgencias y cardiologia." },
    { en: "Obstetrics package",       es: "Preajustes obstetricos para medicion / comentarios / informes." },
    { en: "Gynecology package",       es: "Preajustes de ginecologia para medicion / comentarios / informes." },
    { en: "Abdomen/General package",  es: "Preajustes para abdomen y uso general." },
    { en: "Emergency/Critical Pkg",   es: "Preajustes para emergencias y situaciones criticas." },
    { en: "Cardiology package",       es: "Preajustes de cardiologia para medicion / comentarios / informes." },
    { en: "Vascular package",         es: "Preajustes vasculares para medicion / comentarios / informes." },
    { en: "Small Parts package",      es: "Preajustes para partes pequenas." },
  ];

  // Software avanzado segun socket y seleccion del cotizador
  var advancedPackItems = [];
  if (cot.software && cot.software.length > 0) {
    cot.software.forEach(function(sw) {
      advancedPackItems.push({ en: sw, es: "" });
    });
  } else {
    // Default por socket
    if (eq.socket === "s") {
      advancedPackItems = [
        { en: "4D function",          es: "Imagen 4D en tiempo real (requiere sonda volumetrica)." },
        { en: "iScape View",          es: "Vision panoramica extendida en tiempo real." },
        { en: "iNeedle",              es: "Mejoramiento de imagen de aguja para procedimientos de puncion." },
        { en: "Smart 3D",             es: "Reconstruccion tridimensional automatica." },
        { en: "iPage+",               es: "Imagenes tomograficas de cortes paralelos multiples." },
        { en: "Smart OB",             es: "Biometria fetal automatizada con IA." },
        { en: "Smart NT",             es: "Medicion automatica de translucencia nucal." },
        { en: "Smart Face",           es: "Deteccion y optimizacion inteligente facial." },
        { en: "iLive",                es: "Representaciones realistas del feto en tiempo real." },
        { en: "Smart Planes CNS",     es: "Automatizacion de planos neurologicos fetales con IA." },
        { en: "Smart OB / Smart FLC", es: "Biometria fetal y medicion automatica de foliculos ovaricos." },
        { en: "IVF",                  es: "Modulo para procedimientos de fertilizacion in vitro." },
        { en: "Glazing Flow",         es: "Flujo Doppler color en visualizacion 3D." },
        { en: "CW / TDI",             es: "Doppler de onda continua y Doppler tisular para cardiologia." },
        { en: "Auto EF",              es: "Medicion automatica de fraccion de eyeccion." },
        { en: "iWorks",               es: "Protocolo estandarizado de flujo de trabajo." },
        { en: "DVR / ClamAV",         es: "Grabacion en disco / antivirus integrado." },
      ];
    } else {
      advancedPackItems = [
        { en: "4D (con sonda D6/D7-2m)", es: "Imagen volumetrica 4D en tiempo real." },
        { en: "iScape View",              es: "Imagen panoramica extendida." },
        { en: "Smart OB / Smart NT",      es: "Biometria fetal y translucencia nucal automatizadas." },
        { en: "Smart B-Line",             es: "Reconocimiento automatico de lineas B pulmonares." },
        { en: "Smart Bladder",            es: "Calculo automatico de volumen vesical." },
        { en: "iNeedle",                  es: "Mejoramiento de imagen de aguja." },
        { en: "CW / TDI",                 es: "Doppler onda continua y tisular para cardiologia." },
        { en: "Smart 3D / Smart Trace",   es: "3D freehand y trazado automatico de contornos." },
        { en: "iWorks",                   es: "Protocolo estandarizado de flujo de trabajo." },
        { en: "DVR / ClamAV",             es: "Grabacion en disco / antivirus integrado." },
      ];
    }
  }

  // ── Desglose de precio ────────────────────────────────────────────────
  var priceItems = [];
  priceItems.push({ desc: eq.label + " - combo base 3 TX estandar + carrito", monto: "USD " + eq.base.toLocaleString() });
  if (cot.txQuitados > 0) {
    priceItems.push({
      desc:  "- " + cot.txQuitados + " TX del combo base (-USD " + eq.adj_tx_menos.toLocaleString() + " c/u)",
      monto: "- USD " + (cot.txQuitados * eq.adj_tx_menos).toLocaleString(),
      neg: true,
    });
  }
  cot.txExtra.forEach(function(t) {
    priceItems.push({ desc: t.code + " - adicional (precio lista)", monto: "+ USD " + t.price.toLocaleString(), pos: true });
  });
  cot.tx4D.forEach(function(t) {
    priceItems.push({ desc: t.code + " - 4D dentro del combo", monto: "+ USD 6.500", pos: true });
  });
  cot.accesorios.forEach(function(a) {
    priceItems.push({ desc: a.nombre, monto: "+ USD " + a.precio.toLocaleString(), pos: true });
  });

  // ── Bloque precio ─────────────────────────────────────────────────────
  var precioBlock = [
    sp(1),
    sectionHdr("COTIZACION"),
    priceTbl(priceItems),
    tbl([row([
      tc([
        p([
          r("Total: ", { bold: true, size: 22 }),
          r("USD " + total.toLocaleString() + ".-", { bold: true, size: 22, ul: true, color: NAVY }),
        ], { after: 80 }),
        p(r("Tipo de cambio referencial: Gs. 7.850 / USD - BCP " + cot.fecha, { size: 17, color: DGRAY }), { after: 60 }),
        p(r("Referencia en Guaranies: Gs. " + gs.toLocaleString(), { size: 17, color: DGRAY })),
      ], { w: CONTENT, fill: LGRAY, borders: navyTopB, mt: 140, mb: 140, ml: 160 }),
    ])], [CONTENT]),
  ];

  // Cuotas si aplica
  if (cot.esCuotas) {
    var ant   = Math.round(total * 0.30);
    var saldo = total - ant;
    var cuota = Math.round(saldo / 36);
    var WC1 = Math.round(CONTENT * 0.34), WC2 = Math.round(CONTENT * 0.33), WC3 = CONTENT - WC1 - WC2;
    precioBlock.push(sp(0.5));
    precioBlock.push(tbl([row([
      tc([
        p(r("Anticipo 30%", { size: 16, color: WHITE }), { after: 20 }),
        p(r("USD " + ant.toLocaleString(), { bold: true, size: 24, color: WHITE })),
      ], { w: WC1, fill: NAVY, borders: nilB, mt: 120, mb: 120 }),
      tc([
        p(r("36 cuotas mensuales", { size: 16 }), { after: 20 }),
        p(r("USD " + cuota.toLocaleString() + " / mes", { bold: true, size: 24 })),
      ], { w: WC2, fill: LGRAY, borders: nilB, mt: 120, mb: 120 }),
      tc([
        p(r("Financiado por", { size: 14, color: DGRAY }), { after: 20 }),
        p(r("DEZETA S.A.", { bold: true, size: 20, color: NAVY }), { after: 10 }),
        p(r("Sin intermediarios financieros", { size: 14, color: DGRAY })),
      ], { w: WC3, fill: WHITE, borders: { top: nil, bottom: nil, left: { style: BorderStyle.SINGLE, size: 4, color: NAVY }, right: nil }, mt: 120, mb: 120 }),
    ])], [WC1, WC2, WC3]));
  }

  // ── Condiciones de venta ───────────────────────────────────────────────
  var condiciones = [
    sp(1),
    sectionHdr("CONDICIONES DE VENTA"),
    tbl([row([tc([
      condLine("Forma de Pago",              cot.condPago || "Contado."),
      condLine("Mantenimiento de la oferta", "30 dias."),
      condLine("Tiempo de entrega",          "30 a 90 dias a partir de la confirmacion del pedido."),
      condLine("Garantia",                   "12 (doce) meses a partir de la fecha de instalacion. Incluye mano de obra y defectos de fabricacion."),
      condLine("Preinstalacion",             "El acondicionamiento del lugar estara a cargo del comprador con asesoramiento tecnico de Dezeta S.A."),
      p(r("Los tendidos de redes LAN/WAN y accesorios (HUB, ROUTERS, etc.) deberan ser adquiridos por la Institucion. Dezeta S.A. aconsejara el tipo de tecnologia a utilizar.", { size: 17, color: DGRAY }), { after: 120 }),
      condLine("Instalacion",   "La instalacion y puesta en funcionamiento estara a cargo de Dezeta S.A."),
      condLine("Entrenamiento", "El entrenamiento del personal operativo estara a cargo de Dezeta S.A."),
      cot.obs ? p(r("Observaciones: " + cot.obs, { size: 17, color: DGRAY }), { after: 0 }) : sp(0),
    ], { w: CONTENT, borders: nilB, ml: 0, mr: 0 })])], [CONTENT]),
  ];

  // ── Cierre ────────────────────────────────────────────────────────────
  var cierre = [
    sp(2),
    p(r("Esperando que la presente sea de vuestro agrado, saludamos a Ud. muy atentamente.", { size: 18 }), { after: 400 }),
    p(r(cot.ejecutivo || "Ejecutivo Comercial", { bold: true, size: 18 })),
    p(r("Ejecutiva Comercial - Dezeta S.A.", { size: 18 })),
  ];

  // ── Armar children ────────────────────────────────────────────────────
  var children = [letterhead]
    .concat(intro)
    .concat(equipHeader)
    .concat([
      sectionHdr("CONFIGURACION"),
      configTbl(configBase),
      sp(0.5),
      sectionHdr("Hardware and Module"),
      configTbl(hardwareBase),
      sp(0.5),
      sectionHdr("Transductores Incluidos"),
      txTbl(txItems),
      sp(0.5),
      sectionHdr("Basic Pack - Software incluido"),
      configTbl(basicPackItems),
      sp(0.5),
      sectionHdr("Advanced Pack - Modulos adicionales"),
      configTbl(advancedPackItems),
    ])
    .concat(precioBlock)
    .concat(condiciones)
    .concat(cierre);

  var doc = new Document({
    sections: [{
      properties: {
        page: {
          size:   { width: 11906, height: 16838 },
          margin: { top: 720, right: 1080, bottom: 900, left: 1080 },
        },
      },
      children: children,
    }],
  });

  return Packer.toBuffer(doc);
}

module.exports = { generarDocx };
