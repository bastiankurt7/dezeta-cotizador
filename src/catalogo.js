// ─── CATÁLOGO DEZETA ─────────────────────────────────────────────────────
// Fuente: Lista de precios 2026 + Comparativa_Ecografos_Mindray.xlsx

const ESPECIALIDADES = [
  { id: "general", nombre: "Radiologia / General",      icono: "🏥", hint: "Abdomen, diagnostico general, urgencias" },
  { id: "obgyn",   nombre: "Obstetricia & Ginecologia", icono: "🩺", hint: "Embarazo, biometria, 4D, doppler" },
  { id: "cardio",  nombre: "Cardiologia",               icono: "❤️", hint: "Ecocardiografia, strain, Doppler tisular" },
  { id: "msk",     nombre: "Musculo-esqueletico",       icono: "🦴", hint: "Tendones, articulaciones, biopsia guiada" },
  { id: "uci",     nombre: "UCI / Emergencias",         icono: "⚡", hint: "FAST, acceso vascular, portatiles" },
  { id: "pocus",   nombre: "POCUS / Punto de atencion", icono: "📱", hint: "Compactos, cabecera de cama" },
];

// base = precio lista con 3 TX estandar (convex+lineal+endocavitaria) + carrito
// adj_tx_menos = descuento por TX quitado del combo (fijo por serie)
// TX adicionales = precio de lista individual del Excel
const EQUIPOS = {
  MX3: {
    label: "MX3", serie: "MX", socket: "m", tier: "entry",
    base: 18720, adj_tx_menos: 1500,
    desc: "Portatil compacto, 1 puerto activo, 256GB SSD. Incluye carrito.",
    foto: "consona_n7_foto2", // fallback fotos modelo
  },
  MX5: {
    label: "MX5", serie: "MX", socket: "m", tier: "mid",
    base: 24120, adj_tx_menos: 1500,
    desc: "Portatil versatil, 2 puertos, wifi integrado, 256GB SSD. Incluye carrito.",
  },
  MX7: {
    label: "MX7 elite", serie: "MX", socket: "s", tier: "mid",
    base: 31032, adj_tx_menos: 1500,
    desc: "Portatil premium s-socket, iVocal Plus, Auto DFR. Incluye carrito.",
  },
  N5: {
    label: "Consona N5", serie: "Consona", socket: "s", tier: "entry",
    base: 28800, adj_tx_menos: 2500,
    desc: "Gama de entrada Consona, 3 puertos, 21.5\", 512GB SSD, gel warmer.",
  },
  N6: {
    label: "Consona N6", serie: "Consona", socket: "s", tier: "entry",
    base: 32400, adj_tx_menos: 2500,
    desc: "Gama entrada-media, 4 puertos, 21.5\" tactil, elastografia basica.",
  },
  N7: {
    label: "Consona N7", serie: "Consona", socket: "s", tier: "mid",
    base: 42900, adj_tx_menos: 2500,
    desc: "Gama media-alta, 4 puertos, 21.5\" tactil, Smart Breast/Thyroid.",
  },
  N8: {
    label: "Consona N8", serie: "Consona", socket: "s", tier: "prem",
    base: 49800, adj_tx_menos: 2500,
    desc: "Premium, 5 puertos, 23.8\" tactil, cristal unico SD8-1, Stress Echo.",
  },
};

// Equipos sugeridos por especialidad
const POR_ESPECIALIDAD = {
  general: ["N8", "N7", "MX7", "N6", "N5", "MX5", "MX3"],
  obgyn:   ["N8", "N7", "N6", "N5", "MX7", "MX5"],
  cardio:  ["N8", "N7", "MX7", "N6", "N5", "MX5"],
  msk:     ["N8", "N7", "MX7", "MX5", "N6"],
  uci:     ["MX7", "MX5", "MX3"],
  pocus:   ["MX5", "MX7", "MX3"],
};

// ─── TRANSDUCTORES ────────────────────────────────────────────────────────
// base:true  → uno de los 3 TX estandar del combo
// is4d:true  → regla especial: +6.500 en combo, 9.000 fuera
// price      → precio lista individual (Excel 2026)
const TRANSDUCTORES = {
  m: [
    // COMBO BASE
    { code: "C5-2m",    nombre: "C5-2m - Convexa 2-5 MHz (proposito general)",          cat: "Convex",        base: true,  price: 2760 },
    { code: "L12-3m",   nombre: "L12-3m - Lineal 3-12 MHz",                             cat: "Lineal",        base: true,  price: 2760 },
    { code: "V10-4m",   nombre: "V10-4m - Endocavitaria 4-10 MHz",                      cat: "Endocavitaria", base: true,  price: 3747 },
    // ADICIONALES
    { code: "C5-2m-e",  nombre: "C5-2m-e - Convexa 2-5 MHz (80 elem, economica)",       cat: "Convex",        base: false, price: 1750 },
    { code: "C6-1m",    nombre: "C6-1m - Convexa 1-6 MHz (penetracion profunda)",        cat: "Convex",        base: false, price: 3994 },
    { code: "L12-3Wm",  nombre: "L12-3Wm - Lineal ComboWave 3-12 MHz",                  cat: "Lineal",        base: false, price: 3747 },
    { code: "L13-3m",   nombre: "L13-3m - Lineal ComboWave 3-13 MHz (MX5)",             cat: "Lineal",        base: false, price: 3994 },
    { code: "L9-3m",    nombre: "L9-3m - Lineal campo amplio 3-9 MHz (MX5/MX6)",        cat: "Lineal",        base: false, price: 6238 },
    { code: "L18-6m",   nombre: "L18-6m - Lineal alta frec 6-18 MHz",                   cat: "Lineal",        base: false, price: 6238 },
    { code: "V10-4m-B", nombre: "V10-4m-B - Endocavitaria mango curvo 4-10 MHz",        cat: "Endocavitaria", base: false, price: 3747 },
    { code: "P4-2m",    nombre: "P4-2m - Phased array 2-4 MHz (cardiaco adulto)",        cat: "Phased Array",  base: false, price: 4488 },
    { code: "P8-2m",    nombre: "P8-2m - Phased array 2-8 MHz (pediatrico, MX5)",       cat: "Phased Array",  base: false, price: 6238 },
    { code: "mC11-3m",  nombre: "mC11-3m - Microconvexa 3-11 MHz (UCI/neonatal)",       cat: "Microconvex",   base: false, price: 5004 },
    { code: "D6-2m",    nombre: "D6-2m - 4D volumetrico 2-6 MHz (MX3/N5)",              cat: "4D Volumetrico", base: false, is4d: true, price: 7495 },
    { code: "D7-2m",    nombre: "D7-2m - 4D volumetrico 2-7 MHz (MX5/MX6)",             cat: "4D Volumetrico", base: false, is4d: true, price: 9986 },
  ],
  s: [
    // COMBO BASE
    { code: "C5-1",    nombre: "C5-1 - Convexa 1-5 MHz (N8/N9)",                        cat: "Convex",        base: true,  price: 7001 },
    { code: "L13-3",   nombre: "L13-3 - Lineal 3-13 MHz (N6/N7)",                       cat: "Lineal",        base: true,  price: 6238 },
    { code: "V11-3",   nombre: "V11-3 - Endocavitaria 3-11 MHz (N7-N9)",                cat: "Endocavitaria", base: true,  price: 7001 },
    // ADICIONALES
    { code: "C5-2s",   nombre: "C5-2s - Convexa 2-5 MHz uso general (MX7)",             cat: "Convex",        base: false, price: 5049 },
    { code: "C11-3",   nombre: "C11-3 - Convexa pediatrica 3-11 MHz (N7-N9)",           cat: "Convex",        base: false, price: 7001 },
    { code: "SC5-1N",  nombre: "SC5-1N - Cristal unico 1-5 MHz SieScape (N8/N9)",       cat: "Convex",        base: false, price: 10322 },
    { code: "L13-3N",  nombre: "L13-3N - Lineal ComboWave 3-13 MHz (N8/N9)",            cat: "Lineal",        base: false, price: 7001 },
    { code: "L9-3",    nombre: "L9-3 - Lineal campo amplio 3-9 MHz (N8/N9)",            cat: "Lineal",        base: false, price: 7989 },
    { code: "L13-3s",  nombre: "L13-3s - Lineal 3-13 MHz (MX7)",                        cat: "Lineal",        base: false, price: 5745 },
    { code: "L14-6Ns", nombre: "L14-6Ns - Lineal con guia 6-14 MHz (MX7)",             cat: "Lineal",        base: false, price: 7338 },
    { code: "L20-5s",  nombre: "L20-5s - Lineal ultra-alta frec 5-20 MHz",              cat: "Lineal",        base: false, price: 11467 },
    { code: "L16-4Hs", nombre: "L16-4Hs - Lineal hockey 4-16 MHz (N7-N9/MX7)",         cat: "Lineal Hockey", base: false, price: 8707 },
    { code: "V10-4",   nombre: "V10-4 - Endocavitaria 4-10 MHz (N6)",                   cat: "Endocavitaria", base: false, price: 6238 },
    { code: "V11-3B",  nombre: "V11-3B - Endocavitaria mango curvo 3-11 MHz",           cat: "Endocavitaria", base: false, price: 7001 },
    { code: "V11-3HB", nombre: "V11-3HB - Endocavitaria premium 3-11 MHz",              cat: "Endocavitaria", base: false, price: 7989 },
    { code: "V11-3s",  nombre: "V11-3s - Endocavitaria 3-11 MHz (MX7)",                 cat: "Endocavitaria", base: false, price: 6418 },
    { code: "P4-2",    nombre: "P4-2 - Phased array 2-4 MHz (N6/N7)",                   cat: "Phased Array",  base: false, price: 6238 },
    { code: "P4-2s",   nombre: "P4-2s - Phased array 2-4 MHz (MX7)",                    cat: "Phased Array",  base: false, price: 5745 },
    { code: "P8-2",    nombre: "P8-2 - Phased array 2-8 MHz (N7-N9)",                   cat: "Phased Array",  base: false, price: 8729 },
    { code: "P8-2s",   nombre: "P8-2s - Phased array 2-8 MHz (MX7)",                    cat: "Phased Array",  base: false, price: 6889 },
    { code: "SP5-1N",  nombre: "SP5-1N - Phased cristal unico 1-5 MHz echo (N8/N9)",    cat: "Phased Array",  base: false, price: 9986 },
    { code: "D7-2",    nombre: "D7-2 - 4D volumetrico 2-7 MHz (N6-N9)",                 cat: "4D Volumetrico", base: false, is4d: true, price: 12477 },
    { code: "SD8-1",   nombre: "SD8-1 - 4D cristal unico 1-8 MHz OB premium (N8/N9)",   cat: "4D Volumetrico", base: false, is4d: true, price: 14967 },
    { code: "D7-2s",   nombre: "D7-2s - 4D volumetrico 2-7 MHz (MX7)",                  cat: "4D Volumetrico", base: false, is4d: true, price: 10322 },
    { code: "DE11-3",  nombre: "DE11-3 - Endocavitaria 4D 3-11 MHz (N7-N9)",            cat: "4D Volumetrico", base: false, is4d: true, price: 14474 },
    { code: "CW2s",    nombre: "CW2s - Pencil CW 2 MHz (hemodinamia)",                  cat: "CW Pencil",     base: false, price: 2760 },
    { code: "CW5s",    nombre: "CW5s - Pencil CW 5 MHz (cardiologia)",                  cat: "CW Pencil",     base: false, price: 3097 },
  ],
};

// ─── SOFTWARE por socket ───────────────────────────────────────────────────
const SOFTWARE = {
  m: [
    { cat: "OB/GY",         items: ["Smart OB (biometria fetal IA)", "Smart NT (translucencia nucal)", "Smart Face (deteccion facial 3D)", "4D (requiere D6-2m o D7-2m)", "IVF (fertilizacion in vitro)", "iPage (cortes tomograficos)", "Smart 3D / Smart Trace"] },
    { cat: "General / POC", items: ["iScape View (panoramica)", "Strain Elastography (NTE)", "Smart HRI (hepato-renal)", "Smart B-Line (lineas B pulmon)", "Smart Bladder (volumen vesical)", "iNeedle (guia agujas)", "Contrast Imaging UWN+", "Glazing Flow (flujo 3D)", "CPP (Color Pixel Percentage)"] },
    { cat: "Cardiologia",   items: ["CW Doppler onda continua", "TDI Doppler tisular", "Free Xros M/CM (M-mode anatomico)", "TDI QA (MX5/MX6)", "Stress Echo (MX5/MX6)", "Tissue Tracking QA Strain (MX5/MX6)", "AutoEF fraccion eyeccion (MX5/MX6)", "RIMT / R-VQS (rigidez vascular)", "Auto DFR funcion diastolica (MX7)", "iVocal Plus comando de voz (MX7)"] },
  ],
  s: [
    { cat: "OB/GY",        items: ["4D function", "Smart OB (biometria IA)", "Smart NT (translucencia nucal)", "Smart Face", "iLive / iLive Hyaline", "STIC (cardiaco fetal 4D - N7-N9)", "Smart Planes CNS (N7-N9)", "IVF modulo fertilizacion", "Smart Pelvic (N7-N9)", "Glazing Flow color 3D", "NICHE 3D", "SCV / SCV+"] },
    { cat: "Radiologia",   items: ["iScape (panoramica)", "NTE elastografia", "iNeedle guia de agujas", "Smart Bladder volumen vesical", "Smart Track tracking de flujo", "Smart Breast (N7-N9)", "Smart Thyroid (N7-N9)", "Smart HRI hepato-renal", "V-Mapping rigidez vascular", "RVQS / STQ / STE (N7-N9)", "CPP Color Pixel Percentage", "Contrast Imaging UWN+"] },
    { cat: "Cardiologia",  items: ["CW Doppler onda continua", "TDI (TVI/TEI/TVD/TVM)", "Free Xros M/CM", "Auto EF fraccion eyeccion (N6-N9)", "Stress Echo (N6-N9)", "TDI QA 3000 (N8/N9)", "Tissue Tracking QA strain (N7-N9)", "V-Mapping vascular", "Smart Hip (N6-N9)", "Smart B-Line lineas B pulmon"] },
  ],
};

const ACCESORIOS = [
  { nombre: "Carro motorizado premium",          precio: 2500 },
  { nombre: "Impresora de video Sony UP-X898MD", precio: 950  },
  { nombre: "UPS 1.5 KVA",                       precio: 480  },
  { nombre: "Garantia extendida 2 anos",         precio: 2400 },
  { nombre: "Capacitacion in-situ (2 dias)",     precio: 800  },
  { nombre: "Kit porta-aguja / biopsia",          precio: 350  },
];

module.exports = { ESPECIALIDADES, EQUIPOS, POR_ESPECIALIDAD, TRANSDUCTORES, SOFTWARE, ACCESORIOS };
