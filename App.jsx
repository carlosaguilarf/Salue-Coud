import React, { useState, useEffect, useMemo, useCallback, useRef, useDeferredValue } from "react";
import * as XLSX from "xlsx";

/* ---------------------------------------------------------
   SALUE — Gestión para distribuidoras: facturación, inventario, compras,
   egresos, recibos de caja y cartera.
   Datos persistidos en window.storage (por usuario).
--------------------------------------------------------- */

const BUILD_VERSION = "build-2026-11-02-40"; // cámbialo mentalmente en cada prueba: si no cambia al recargar, estás viendo una copia vieja en caché

const BRAND_LOGO_SVG = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 48 48" ><defs><linearGradient id="sg" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#3B82F6"/><stop offset="1" stop-color="#1D4ED8"/></linearGradient></defs><rect width="48" height="48" rx="11" fill="url(#sg)"/><path d="M32.5 15.5C28.5 11.8 17.5 12.2 17.5 19.8c0 8 13.5 5.2 13.5 13.2 0 7.2-10.8 7.6-15.5 2.7" fill="none" stroke="#fff" stroke-width="4.6" stroke-linecap="round"/><circle cx="35.5" cy="11.5" r="3.3" fill="#7DD3FC"/></svg>';
const EMPRESA_DEFAULT = { nombre: "Salue", nit: "", direccion: "", correo: "", responsabilidadTributaria: "" };

const NUMERACION_DEFAULT = {
  ventas: { label: "Facturas de venta", prefijo: "FV-", siguiente: 1, digitos: 6 },
  cotizaciones: { label: "Pedidos (cotizaciones)", prefijo: "COT-", siguiente: 1, digitos: 6 },
  compras: { label: "Facturas de compra", prefijo: "FC-", siguiente: 1, digitos: 6 },
  egresos: { label: "Comprobantes de egreso", prefijo: "CE-", siguiente: 1, digitos: 6 },
  recibos: { label: "Recibos de caja", prefijo: "RC-", siguiente: 1, digitos: 6 },
  devoluciones: { label: "Notas crédito (devoluciones)", prefijo: "NC-", siguiente: 1, digitos: 6 },
  facturas: { label: "Facturas de venta (formato factura)", prefijo: "FE-", siguiente: 1, digitos: 6 },
};

const PLANTILLA_DEFAULT = {
  anchoMm: 80,
  estilo: "Moderno estructurado",
  mostrarNit: true,
  mostrarResponsabilidad: true,
  mostrarCorreo: true,
  mostrarDireccion: true,
  piePersonalizado: "¡Gracias por su compra!",
};

// Motor de pricing: 8 variables — costo puesto, costos variables, estructura,
// mercado, rotación, capital invertido, ROI objetivo y margen — se combinan
// para sugerir precio mínimo, objetivo, recomendado y máximo por SKU.
const PRICING_DEFAULT = {
  costosVariablesPct: 3,       // % del precio de venta (comisiones, empaque, pasarela, etc.)
  estructuraMensual: 2105000,  // $ gastos fijos de estructura al mes
  ventaObjetivoMensual: 30000000, // $ venta mensual objetivo, define el % de estructura sobre ventas
  roiObjetivoAnual: 100,       // % retorno anual objetivo sobre el capital invertido en inventario
  margenSeguridadPct: 5,       // % de colchón adicional exigido en el precio mínimo
  bandaMercadoPct: 15,         // % de variación permitida alrededor del precio actual como referencia de "mercado"
};

function calcularPricingSKU(p, unidadesAnuales, vecesVendidoAnual, cfg) {
  const Cp = Number(p.costo) || 0;
  const Pactual = Number(p.precio) || 0;
  const CvPct = (cfg.costosVariablesPct || 0) / 100;
  const EPct = cfg.ventaObjetivoMensual > 0 ? cfg.estructuraMensual / cfg.ventaObjetivoMensual : 0;
  const MSPct = (cfg.margenSeguridadPct || 0) / 100;
  const ROIObjetivo = (cfg.roiObjetivoAnual || 0) / 100;
  const BandaPct = (cfg.bandaMercadoPct || 0) / 100;

  const capitalInvertido = (Number(p.stock) || 0) * Cp;
  const rotacionAnual = p.stock > 0 ? unidadesAnuales / p.stock : unidadesAnuales > 0 ? Infinity : 0;
  const diasInventario = unidadesAnuales > 0 ? p.stock / (unidadesAnuales / 365) : null;

  const divisorMin = 1 - CvPct - EPct - MSPct;
  const precioMinimo = divisorMin > 0 ? Cp / divisorMin : null;

  const divisorBase = 1 - CvPct - EPct;
  let precioObjetivo = null;
  if (unidadesAnuales > 0 && divisorBase > 0) {
    precioObjetivo = (ROIObjetivo * capitalInvertido + Cp * unidadesAnuales) / (divisorBase * unidadesAnuales);
  }

  const mercadoMin = Pactual * (1 - BandaPct);
  const mercadoMax = Pactual * (1 + BandaPct);

  let precioRecomendado = null;
  if (precioObjetivo != null) {
    let pesoMercado;
    if (rotacionAnual >= 6) pesoMercado = 0.7;
    else if (rotacionAnual <= 2) pesoMercado = 0.3;
    else pesoMercado = 0.3 + ((rotacionAnual - 2) / 4) * 0.4;
    precioRecomendado = pesoMercado * Pactual + (1 - pesoMercado) * precioObjetivo;
    if (precioMinimo != null) precioRecomendado = Math.max(precioRecomendado, precioMinimo);
    precioRecomendado = Math.min(precioRecomendado, mercadoMax);
  }

  const margenActual = Pactual > 0 ? ((Pactual - Cp) / Pactual) * 100 : 0;
  const utilidadUnitActual = Pactual - Cp - Pactual * CvPct - Pactual * EPct;
  const utilidadAnualActual = utilidadUnitActual * unidadesAnuales;
  const gmroi = capitalInvertido > 0 ? (utilidadAnualActual / capitalInvertido) * 100 : null;

  let ventaAnualNecesaria = null;
  let capitalMaximoRecomendado = null;
  if (precioRecomendado != null) {
    const utilidadUnitRecomendada = precioRecomendado - Cp - precioRecomendado * CvPct - precioRecomendado * EPct;
    if (utilidadUnitRecomendada > 0 && ROIObjetivo > 0) {
      ventaAnualNecesaria = Math.ceil((ROIObjetivo * capitalInvertido) / utilidadUnitRecomendada);
      capitalMaximoRecomendado = (utilidadUnitRecomendada * unidadesAnuales) / ROIObjetivo;
    }
  }

  let decision = "Mantener";
  if (p.stock > 0 && unidadesAnuales === 0) {
    decision = "Sin historial";
  } else if (diasInventario != null && diasInventario > 365 && rotacionAnual < 0.5) {
    decision = "Liquidar";
  } else if (capitalMaximoRecomendado != null && capitalInvertido > capitalMaximoRecomendado * 1.5) {
    decision = "Reducir inventario";
  } else if (precioMinimo != null && Pactual < precioMinimo) {
    decision = "Subir precio";
  } else if (gmroi != null && gmroi < cfg.roiObjetivoAnual && rotacionAnual < 4) {
    decision = "Aumentar rotación";
  }

  return {
    capitalInvertido, unidadesAnuales, rotacionAnual, diasInventario,
    precioMinimo, precioObjetivo, precioRecomendado, mercadoMin, mercadoMax,
    margenActual, gmroi, ventaAnualNecesaria, capitalMaximoRecomendado, decision,
  };
}

function formatNumeroDoc(cfg) {
  return `${cfg.prefijo}${String(cfg.siguiente).padStart(cfg.digitos, "0")}`;
}

const KEYS = {
  productos: "srtf-productos",
  clientes: "srtf-clientes",
  proveedores: "srtf-proveedores",
  ventas: "srtf-ventas",
  cotizaciones: "srtf-cotizaciones",
  devoluciones: "srtf-devoluciones",
  compras: "srtf-compras",
  egresos: "srtf-egresos",
  recibos: "srtf-recibos",
  config: "srtf-config",
  empresa: "srtf-empresa",
  numeracion: "srtf-numeracion",
  plantilla: "srtf-plantilla",
  usuarios: "srtf-usuarios",
  pricing: "srtf-pricing",
  categorias: "srtf-categorias",
  operativa: "srtf-operativa",
  importaciones: "srtf-importaciones",
  cajas: "srtf-cajas",
};

// Lista semilla: se usa solo la primera vez para poblar la tabla editable de
// categorías (ver submódulo Inventario → Categorías). Después de eso, la
// fuente de verdad es el estado "categorias", no esta constante.
const CATEGORIAS_DEFAULT = ["General"];

const UNIDADES = ["UND", "KG", "ML", "GAL", "CAJA", "ROLLO", "BULTO"];

function SalueMark({ size = 34 }) {
  return (
    <svg viewBox="0 0 48 48" width={size} height={size} aria-label="Salue" style={{ flexShrink: 0, display: "block" }}>
      <defs><linearGradient id="sg" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stopColor="#3B82F6" /><stop offset="1" stopColor="#1D4ED8" /></linearGradient></defs>
      <rect width="48" height="48" rx="11" fill="url(#sg)" />
      <path d="M32.5 15.5C28.5 11.8 17.5 12.2 17.5 19.8c0 8 13.5 5.2 13.5 13.2 0 7.2-10.8 7.6-15.5 2.7" fill="none" stroke="#fff" strokeWidth="4.6" strokeLinecap="round" />
      <circle cx="35.5" cy="11.5" r="3.3" fill="#7DD3FC" />
    </svg>
  );
}

function uid() {
  return typeof crypto !== "undefined" && crypto.randomUUID
    ? crypto.randomUUID()
    : "id-" + Date.now() + "-" + Math.random().toString(16).slice(2);
}

function formatCOP(n) {
  const v = Math.round(Number(n) || 0);
  return v.toLocaleString("es-CO", { style: "currency", currency: "COP", maximumFractionDigits: 0 });
}

function todayISO() {
  // fecha local (no UTC): después de las 7 p.m. en Colombia la fecha UTC ya es la del día siguiente
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

function fmtDate(iso) {
  if (!iso) return "";
  const [y, m, d] = iso.split("-");
  return `${d}/${m}/${y}`;
}

function comprimirImagen(file, maxAncho = 300, calidad = 0.6) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const img = new Image();
      img.onload = () => {
        const escala = Math.min(1, maxAncho / img.width);
        const canvas = document.createElement("canvas");
        canvas.width = Math.round(img.width * escala);
        canvas.height = Math.round(img.height * escala);
        const ctx = canvas.getContext("2d");
        ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
        resolve(canvas.toDataURL("image/jpeg", calidad));
      };
      img.onerror = reject;
      img.src = e.target.result;
    };
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

function ProductThumb({ url, nombre, size = 32 }) {
  if (url) {
    return <img src={url} alt={nombre || ""} className="srtf-thumb" style={{ width: size, height: size }} />;
  }
  const letra = (nombre || "?").trim().charAt(0).toUpperCase();
  return <div className="srtf-thumb srtf-thumb-placeholder" style={{ width: size, height: size, fontSize: size * 0.45 }}>{letra}</div>;
}

function seedProductos() {
  return [];
}

function seedClientes() {
  return [{ id: "cli-generico", nombre: "Cliente Mostrador", nit: "222222222-2", telefono: "", direccion: "" }];
}

function seedProveedores() {
  return [];
}

// Los datos se guardan por cuenta de Claude (almacenamiento "personal").
// Para que el vendedor y el cajero vean la MISMA información en dos
// computadores distintos, ambos deben iniciar sesión con la MISMA cuenta
// de Claude en ese navegador/dispositivo. No hay sincronización instantánea
// tipo "en vivo": cada pantalla refresca sola cada 20s, y también se puede
// forzar con el botón "Actualizar datos" del menú lateral.
const SHARED = false;

// IMPORTANTE: distingue "esta clave no existe" (devuelve el valor por defecto) de "no pude leerla"
// (lanza error). Antes un fallo de lectura devolvía el valor por defecto y la app lo guardaba encima
// de los datos reales (por ejemplo, reemplazaba el inventario por los productos de ejemplo).
async function loadKey(key, fallback) {
  let res;
  try {
    res = await window.storage.get(key, SHARED);
  } catch (e) {
    throw new Error("No se pudo leer " + key + " — " + String((e && e.message) || e));
  }
  if (res && res.value != null) {
    try { return JSON.parse(res.value); } catch (e) { throw new Error("Datos ilegibles en " + key); }
  }
  return fallback;
}

async function saveKey(key, value) {
  try {
    const res = await window.storage.set(key, JSON.stringify(value), SHARED);
    return !!res;
  } catch (e) {
    return false;
  }
}

async function testStorage() {
  try {
    const testValue = "ping-" + Date.now();
    const w = await window.storage.set("srtf-ping", testValue, SHARED);
    if (!w) return false;
    const r = await window.storage.get("srtf-ping", SHARED);
    return !!(r && r.value === testValue);
  } catch (e) {
    return false;
  }
}

// ---- Pedidos de vendedores ----
// Cada vendedor escribe SOLO en su llave "srtf-pedidos-<id del usuario>". El administrador las lee todas.
// El estado (facturado / rechazado) lo guarda el administrador en "srtf-pedidos-estado" y el vendedor solo lo lee.
const KEY_PEDIDOS_ESTADO = "srtf-pedidos-estado";
const KEY_CATALOGO = "srtf-catalogo";
const KEY_PICKING = "srtf-picking"; // detalle de la separación (solo administrador/bodega; el vendedor no tiene acceso)
const ESTADOS_PED = {
  pendiente: { label: "Sin enviar a bodega", color: "#8B98A8" },
  porSeparar: { label: "Pendiente por separar", color: "#D93025" },
  enSeparacion: { label: "En separación", color: "#E8A200" },
  despachado: { label: "Despachado", color: "#1B9E4B" },
  facturado: { label: "Facturado", color: "#2563EB" },
  rechazado: { label: "Rechazado", color: "#B3261E" },
};
function Semaforo({ estado }) {
  const luces = [["porSeparar", "r"], ["enSeparacion", "a"], ["despachado", "v"]];
  const info = ESTADOS_PED[estado] || ESTADOS_PED.pendiente;
  const enFlujo = luces.some(([k]) => k === estado);
  return (
    <span className="srtf-sem">
      {enFlujo || estado === "pendiente" ? (
        <span className="srtf-luces">{luces.map(([k, c]) => <i key={k} className={"srtf-luz " + c + (k === estado ? " on" : "")} />)}</span>
      ) : null}
      <span style={{ color: info.color, fontWeight: 700 }}>{info.label}</span>
    </span>
  );
}
function haceCuanto(iso) {
  if (!iso) return "";
  const min = Math.max(0, Math.round((Date.now() - new Date(iso).getTime()) / 60000));
  if (min < 1) return "ahora";
  if (min < 60) return `hace ${min} min`;
  if (min < 1440) return `hace ${Math.floor(min / 60)} h`;
  return `hace ${Math.floor(min / 1440)} d`;
}
async function cargarPedidosVendedores() {
  let keys = [];
  try { const r = await window.storage.list("srtf-pedidos-"); keys = (r && r.keys) || []; } catch (e) { throw new Error("No se pudieron listar los pedidos"); }
  const todos = [];
  for (const k of keys) {
    if (k === KEY_PEDIDOS_ESTADO) continue;
    const arr = await loadKey(k, []);
    if (Array.isArray(arr)) for (const p of arr) if (p && p.id) todos.push(p);
  }
  const estados = await loadKey(KEY_PEDIDOS_ESTADO, {});
  const picking = await loadKey(KEY_PICKING, {});
  return todos.map((p) => {
    const e = estados[p.id] || {};
    return { ...p, estado: e.estado || "pendiente", facturaNumero: e.numero || null, enviadoBodega: e.enviadoBodega || null, despachadoEn: e.despachado || null, picking: picking[p.id] || null };
  }).sort((a, b) => ((a.fecha || "") + (a.hora || "") < (b.fecha || "") + (b.hora || "") ? 1 : -1));
}
// Cambia el estado de un pedido conservando lo que ya tenía (fechas, número de factura…).
async function marcarPedido(id, dato) {
  const estados = await loadKey(KEY_PEDIDOS_ESTADO, {});
  estados[id] = { ...(estados[id] || {}), ...dato, actualizado: new Date().toISOString() };
  return saveKey(KEY_PEDIDOS_ESTADO, estados);
}
// ---- Reporte y metas de vendedores ----
// El vendedor no puede leer las ventas del negocio. Por eso, el administrador publica para cada vendedor un resumen
// de SUS ventas (srtf-reporte-<id>) que solo ese vendedor puede leer.
const KEY_METAS = "srtf-metas";
const keyReporte = (uid) => "srtf-reporte-" + uid;
function armarReporteVendedor({ uid, nombre, ventas, pedidos, meta }) {
  const ids = new Set(pedidos.filter((p) => p.vendedorId === uid).map((p) => p.id));
  const d0 = new Date(); d0.setMonth(d0.getMonth() - 12);
  const desde = d0.toISOString().slice(0, 8) + "01";
  const dias = {}, clientes = {};
  for (const v of ventas) {
    if (!v.pedidoId || !ids.has(v.pedidoId) || (v.fecha || "") < desde) continue;
    const neto = Number(v.total || 0) - Number(v.iva || 0);
    const d = dias[v.fecha] || (dias[v.fecha] = { t: 0, n: 0 });
    d.t += neto; d.n += 1;
    const ck = v.clienteId || v.clienteNombre || "?";
    const c = clientes[ck] || (clientes[ck] = { nombre: v.clienteNombre || "Cliente", total: 0, n: 0, ultima: "", prod: {} });
    c.total += neto; c.n += 1; if ((v.fecha || "") > c.ultima) c.ultima = v.fecha;
    for (const i of v.items || []) {
      const k = i.productoId || i.nombre;
      const p = c.prod[k] || (c.prod[k] = { nombre: i.nombre, codigo: i.codigo || "", cant: 0, monto: 0 });
      p.cant += Number(i.cantidad) || 0; p.monto += Math.round(Number(i.cantidad) * Number(i.precio)) || 0;
    }
  }
  for (const k of Object.keys(dias)) dias[k].t = Math.round(dias[k].t);
  const lista = Object.values(clientes).sort((x, y) => y.total - x.total).slice(0, 60)
    .map((c) => ({ nombre: c.nombre, total: Math.round(c.total), n: c.n, ultima: c.ultima, productos: Object.values(c.prod).sort((x, y) => y.monto - x.monto).slice(0, 6) }));
  return { uid, nombre, meta: Number(meta) || 0, dias, clientes: lista, generado: new Date().toISOString() };
}
function ventasDelMes(dias, ym) { return Object.entries(dias || {}).reduce((s, [f, d]) => (f.startsWith(ym) ? s + d.t : s), 0); }
const firmasReporte = new Map();
async function publicarReportesVendedores(ventas, forzar) {
  try {
    const pedidos = await cargarPedidosVendedores();
    const metas = await loadKey(KEY_METAS, {});
    const uids = new Map();
    for (const p of pedidos) if (p.vendedorId) uids.set(p.vendedorId, p.vendedorNombre || "");
    const perf = window.storage.vendedores ? await window.storage.vendedores() : [];
    for (const v of perf) uids.set(v.user_id, v.nombre || uids.get(v.user_id) || "");
    for (const [uid, nombre] of uids) {
      const rep = armarReporteVendedor({ uid, nombre, ventas, pedidos, meta: metas[uid] });
      const firma = JSON.stringify({ ...rep, generado: 0 });
      if (!forzar && firmasReporte.get(uid) === firma) continue;
      await window.storage.set(keyReporte(uid), JSON.stringify(rep), SHARED, true);
      firmasReporte.set(uid, firma);
    }
  } catch (e) { /* si falla, se reintenta en el próximo cambio de ventas */ }
}
// Si se elimina la factura de un pedido, el pedido vuelve a "Pendientes" con todas sus opciones (y se descarta la separación anterior).
async function devolverPedidoAPendiente(id) {
  await guardarPicking(id, null);
  return marcarPedido(id, { estado: "pendiente", numero: null, fecha: null, enviadoBodega: null, despachado: null });
}
// Las escrituras de picking se hacen una tras otra para que dos toques seguidos no se pisen.
let colaPicking = Promise.resolve();
function guardarPicking(id, obj) {
  colaPicking = colaPicking.then(async () => {
    const m = await loadKey(KEY_PICKING, {});
    if (obj == null) delete m[id]; else m[id] = obj;
    return saveKey(KEY_PICKING, m);
  }).catch(() => false);
  return colaPicking;
}

const TABS = [
  { id: "analitica", label: "Centro de analítica", icon: "◈", grupo: "Analítica" },
  { id: "reportes", label: "Reportes", icon: "📊", grupo: "Analítica" },
  { id: "inteligencia", label: "Inteligencia operativa", icon: "🧠", grupo: "Analítica" },
  { id: "pricing", label: "Pricing sugerido", icon: "💲", grupo: "Analítica" },
  { id: "finanzas", label: "Finanzas", icon: "🧮", grupo: "Analítica" },
  { id: "dashboard", label: "Panel del día", icon: "▦", grupo: "Operación" },
  { id: "facturas", label: "Facturas de venta", icon: "🗂", grupo: "Operación" },
  { id: "pedidosvend", label: "Pedidos de vendedores", icon: "📥", grupo: "Operación" },
  { id: "logistica", label: "Logística (bodega)", icon: "📦", grupo: "Operación" },
  { id: "devoluciones", label: "Devoluciones", icon: "↩", grupo: "Operación" },
  { id: "inventario", label: "Inventario", icon: "▤", grupo: "Operación" },
  { id: "compras", label: "Compras", icon: "▣", grupo: "Operación" },
  { id: "egresos", label: "Egresos", icon: "▥", grupo: "Operación" },
  { id: "recibos", label: "Recibos de caja", icon: "▧", grupo: "Operación" },
  { id: "cartera", label: "Cartera", icon: "▨", grupo: "Operación" },
  { id: "clientes", label: "Clientes", icon: "◐", grupo: "Operación" },
  { id: "proveedores", label: "Proveedores", icon: "◑", grupo: "Operación" },
  { id: "configuracion", label: "Configuración", icon: "⚙", grupo: "Sistema" },
];

const ANALITICA_IDS = ["analitica", "reportes", "inteligencia", "pricing", "finanzas"];

const USUARIO_ADMIN_DEFAULT = { id: "user-admin", nombre: "Administrador", pin: "0000", rol: "Administrador", permisos: {} };
const USUARIOS_DEFAULT = [USUARIO_ADMIN_DEFAULT];

function tienePermiso(usuario, tabId) {
  if (!usuario) return false;
  if (usuario.rol === "Administrador") return true;
  return !!(usuario.permisos && usuario.permisos[tabId]);
}

export default function App() {
  const [loading, setLoading] = useState(true);
  const [tab, setTab] = useState("dashboard");
  const [navOpen, setNavOpen] = useState(false);
  const [analiticaOpen, setAnaliticaOpen] = useState(false);
  const [flyPos, setFlyPos] = useState({ top: 0, left: 232 });
  const analiticaBtnRef = useRef(null);
  const cerrarFlyRef = useRef(null);

  const [productos, setProductos] = useState([]);
  const [clientes, setClientes] = useState([]);
  const [proveedores, setProveedores] = useState([]);
  const [ventas, setVentas] = useState([]);
  const [cotizaciones, setCotizaciones] = useState([]);
  const [devoluciones, setDevoluciones] = useState([]);
  const [compras, setCompras] = useState([]);
  const [egresos, setEgresos] = useState([]);
  const [recibos, setRecibos] = useState([]);
  const [config, setConfig] = useState({ permitirSinStock: false, solicitarValorRecibido: true });
  const [empresa, setEmpresa] = useState(EMPRESA_DEFAULT);
  const [numeracion, setNumeracion] = useState(NUMERACION_DEFAULT);
  const [plantilla, setPlantilla] = useState(PLANTILLA_DEFAULT);
  const [usuarios, setUsuarios] = useState(USUARIOS_DEFAULT);
  const [pricingConfig, setPricingConfig] = useState(PRICING_DEFAULT);
  const [categorias, setCategorias] = useState(CATEGORIAS_DEFAULT.map((nombre) => ({ id: uid(), nombre })));
  const [operativaConfig, setOperativaConfig] = useState(OPERATIVA_DEFAULT);
  const [importaciones, setImportaciones] = useState([]);
  const [cajas, setCajas] = useState([]);
  const [pedidoFacturar, setPedidoFacturar] = useState(null);
  const [usuarioActual, setUsuarioActual] = useState(null); // sesión: no se persiste, se reinicia al recargar
  const [errorLogin, setErrorLogin] = useState("");

  const [toast, setToast] = useState(null);
  const [lastSync, setLastSync] = useState(null);
  const [syncing, setSyncing] = useState(false);
  const [loadError, setLoadError] = useState("");
  const [persistenceOk, setPersistenceOkState] = useState(null); // null=verificando, true=ok, false=falla
  const persistenceOkRef = useRef(null);
  const lastWriteRef = useRef(0);
  function setPersistenceOk(v) { persistenceOkRef.current = v; setPersistenceOkState(v); }

  const refreshAll = useCallback(async (silent) => {
    // Si acabamos de guardar algo localmente, no lo pisemos con una lectura
    // que puede llegar antes de que el guardado anterior se haya propagado.
    if (Date.now() - lastWriteRef.current < 15000) return;
    if (!silent) setSyncing(true);
    let lecturas;
    try {
      lecturas = await Promise.all([
      loadKey(KEYS.productos, null),
      loadKey(KEYS.clientes, null),
      loadKey(KEYS.proveedores, null),
      loadKey(KEYS.ventas, []),
      loadKey(KEYS.cotizaciones, []),
      loadKey(KEYS.devoluciones, []),
      loadKey(KEYS.compras, []),
      loadKey(KEYS.egresos, []),
      loadKey(KEYS.recibos, []),
      loadKey(KEYS.config, { permitirSinStock: false, solicitarValorRecibido: true }),
      loadKey(KEYS.empresa, EMPRESA_DEFAULT),
      loadKey(KEYS.numeracion, NUMERACION_DEFAULT),
      loadKey(KEYS.plantilla, PLANTILLA_DEFAULT),
      loadKey(KEYS.usuarios, null),
      loadKey(KEYS.pricing, PRICING_DEFAULT),
      loadKey(KEYS.categorias, null),
      loadKey(KEYS.operativa, OPERATIVA_DEFAULT),
      loadKey(KEYS.importaciones, []),
      loadKey(KEYS.cajas, []),
      ]);
    } catch (err) {
      // Si no se pudo leer algo, NO se muestra ni se guarda nada: así no se pisan los datos reales.
      setLoadError(String((err && err.message) || err));
      setSyncing(false);
      return null;
    }
    const [p, c, pr, v, cot, d, co, e, r, cfg, emp, num, plt, usrs, prc, cats, ope, imps, cjs] = lecturas;
    setLoadError("");
    const prods = p || seedProductos();
    const clis = c || seedClientes();
    const provs = pr || seedProveedores();
    const usrsFinal = usrs && usrs.length ? usrs : USUARIOS_DEFAULT;
    const catsFinal = cats && cats.length ? cats : CATEGORIAS_DEFAULT.map((nombre) => ({ id: uid(), nombre }));
    setProductos(prods);
    setClientes(clis);
    setProveedores(provs);
    setVentas(v);
    setCotizaciones(cot);
    setDevoluciones(d);
    setCompras(co);
    setEgresos(e);
    setRecibos(r);
    setConfig({ permitirSinStock: false, solicitarValorRecibido: true, ...(cfg || {}) });
    setEmpresa(emp || EMPRESA_DEFAULT);
    setNumeracion({ ...NUMERACION_DEFAULT, ...(num || {}) });
    setPlantilla(plt || PLANTILLA_DEFAULT);
    setUsuarios(usrsFinal);
    setPricingConfig({ ...PRICING_DEFAULT, ...(prc || {}) });
    setCategorias(catsFinal);
    setOperativaConfig({ ...OPERATIVA_DEFAULT, ...(ope || {}) });
    setImportaciones(Array.isArray(imps) ? imps : []);
    setCajas(Array.isArray(cjs) ? cjs : []);
    // (web) no se guardan datos de ejemplo automáticamente
    // (web) no se guardan datos de ejemplo automáticamente
    // (web) no se guardan datos de ejemplo automáticamente
    // (web) no se guardan datos de ejemplo automáticamente
    // (web) no se guardan datos de ejemplo automáticamente
    setLastSync(new Date());
    setSyncing(false);
    return { prods, clis, provs };
  }, []);

  useEffect(() => {
    (async () => {
      await refreshAll(false);
      const ok = await testStorage();
      setPersistenceOk(ok);
      setLoading(false);
    })();
  }, [refreshAll]);

  // Copia "segura" del inventario y los clientes (sin costos ni saldos) para los vendedores.
  // Se actualiza sola unos segundos después de cada cambio; los vendedores solo pueden leer esta copia.
  const catalogoPublicado = useRef("");
  useEffect(() => {
    if (loading) return;
    const t = setTimeout(() => {
      try {
        const cat = {
          generado: new Date().toISOString(),
          productos: productos.map((p) => ({ id: p.id, codigo: p.codigo || "", nombre: p.nombre, unidad: p.unidad || "", categoria: p.categoria || "", stock: p.stock, precio: p.precio, ...(p.precios && Object.keys(p.precios).length ? { pl: p.precios } : {}) })),
          listas: listasDePrecios(config).map((l) => ({ id: l.id, nombre: l.nombre })),
          clientes: clientes.filter((c) => c.id !== "cli-generico" && clienteVigente(c)).map((c) => ({ id: c.id, nombre: c.nombre, nit: c.nit || "", telefono: c.telefono || "", direccion: c.direccion || "", formaPago: c.formaPago === "credito" ? "credito" : "contado", plazoDias: c.plazoDias || null, listaId: c.listaPreciosId || "" })),
        };
        const firma = JSON.stringify({ p: cat.productos, c: cat.clientes, l: cat.listas });
        if (firma === catalogoPublicado.current) return;
        window.storage.set(KEY_CATALOGO, JSON.stringify(cat), SHARED, true).then(() => { catalogoPublicado.current = firma; }).catch(() => {});
      } catch (e) {}
    }, 4000);
    return () => clearTimeout(t);
  }, [loading, productos, clientes, config]);

  // Reporte y meta de cada vendedor: se actualiza unos segundos después de cada cambio en las facturas.
  useEffect(() => {
    if (loading) return;
    const t = setTimeout(() => { publicarReportesVendedores(ventas, false); }, 7000);
    return () => clearTimeout(t);
  }, [loading, ventas]);

  useEffect(() => {
    const efectivo = usuarioActual || (usuarios.length <= 1 ? usuarios[0] : null);
    if (!efectivo) return;
    if (!tienePermiso(efectivo, tab)) {
      const permitido = TABS.find((t) => tienePermiso(efectivo, t.id));
      setTab(permitido ? permitido.id : "analitica");
    }
  }, [usuarioActual, usuarios, tab]);

  // NOTA: se eliminó el refresco automático periódico. Estaba causando que,
  // si el guardado de un cambio (ej. una compra) tardaba en propagarse en el
  // servidor, la lectura automática trajera el valor viejo y lo revirtiera.
  // Ahora los datos solo se cargan del servidor al abrir la app, y "Actualizar
  // datos" hace una recarga completa y segura (ver abajo).

  async function reintentarConexion() {
    notify("Probando conexión con el guardado…");
    const ok = await testStorage();
    setPersistenceOk(ok);
    if (ok) {
      notify("Conexión restablecida. Sincronizando datos guardados…");
      await Promise.all([
        saveKey(KEYS.productos, productos),
        saveKey(KEYS.clientes, clientes),
        saveKey(KEYS.proveedores, proveedores),
        saveKey(KEYS.ventas, ventas),
        saveKey(KEYS.cotizaciones, cotizaciones),
        saveKey(KEYS.devoluciones, devoluciones),
        saveKey(KEYS.compras, compras),
        saveKey(KEYS.egresos, egresos),
        saveKey(KEYS.recibos, recibos),
        saveKey(KEYS.config, config),
      ]);
      notify("Todo quedó guardado correctamente");
    } else {
      notify("Seguimos sin poder guardar en el servidor", "error");
    }
  }

  function notify(msg, kind = "ok", duration = 4500) {
    setToast({ msg, kind, id: uid() });
    setTimeout(() => setToast((t) => (t && t.msg === msg ? null : t)), duration);
  }

  // ---- persistence helpers wired to setters ----
  function warnIfSaveFailed(ok, label) {
    if (ok) return;
    if (persistenceOkRef.current === false) return; // ya se avisó con el banner, no repetir por cada acción
    setPersistenceOk(false);
    notify(`No se pudo guardar "${label}" en el servidor. Revisa tu conexión e inténtalo de nuevo.`, "error");
  }

  const persistProductos = useCallback((next) => { lastWriteRef.current = Date.now(); setProductos(next); saveKey(KEYS.productos, next).then((ok) => warnIfSaveFailed(ok, "inventario")); }, []);
  const persistClientes = useCallback((next) => { lastWriteRef.current = Date.now(); setClientes(next); saveKey(KEYS.clientes, next).then((ok) => warnIfSaveFailed(ok, "clientes")); }, []);
  const persistProveedores = useCallback((next) => { lastWriteRef.current = Date.now(); setProveedores(next); saveKey(KEYS.proveedores, next).then((ok) => warnIfSaveFailed(ok, "proveedores")); }, []);
  const persistVentas = useCallback((next) => { lastWriteRef.current = Date.now(); setVentas(next); saveKey(KEYS.ventas, next).then((ok) => warnIfSaveFailed(ok, "facturas de venta")); }, []);
  const persistCotizaciones = useCallback((next) => { lastWriteRef.current = Date.now(); setCotizaciones(next); saveKey(KEYS.cotizaciones, next).then((ok) => warnIfSaveFailed(ok, "pedidos")); }, []);
  const persistDevoluciones = useCallback((next) => { lastWriteRef.current = Date.now(); setDevoluciones(next); saveKey(KEYS.devoluciones, next).then((ok) => warnIfSaveFailed(ok, "devoluciones")); }, []);
  const persistCompras = useCallback((next) => { lastWriteRef.current = Date.now(); setCompras(next); saveKey(KEYS.compras, next).then((ok) => warnIfSaveFailed(ok, "compras")); }, []);
  const persistEgresos = useCallback((next) => { lastWriteRef.current = Date.now(); setEgresos(next); saveKey(KEYS.egresos, next).then((ok) => warnIfSaveFailed(ok, "egresos")); }, []);
  const persistRecibos = useCallback((next) => { lastWriteRef.current = Date.now(); setRecibos(next); saveKey(KEYS.recibos, next).then((ok) => warnIfSaveFailed(ok, "recibos de caja")); }, []);
  const persistConfig = useCallback((next) => { lastWriteRef.current = Date.now(); setConfig(next); saveKey(KEYS.config, next).then((ok) => warnIfSaveFailed(ok, "configuración")); }, []);
  const persistEmpresa = useCallback((next) => { lastWriteRef.current = Date.now(); setEmpresa(next); saveKey(KEYS.empresa, next).then((ok) => warnIfSaveFailed(ok, "datos de la empresa")); }, []);
  const persistNumeracion = useCallback((next) => { lastWriteRef.current = Date.now(); setNumeracion(next); saveKey(KEYS.numeracion, next).then((ok) => warnIfSaveFailed(ok, "numeración de facturación")); }, []);
  const persistPlantilla = useCallback((next) => { lastWriteRef.current = Date.now(); setPlantilla(next); saveKey(KEYS.plantilla, next).then((ok) => warnIfSaveFailed(ok, "plantilla de impresión")); }, []);
  const persistUsuarios = useCallback((next) => { lastWriteRef.current = Date.now(); setUsuarios(next); saveKey(KEYS.usuarios, next).then((ok) => warnIfSaveFailed(ok, "usuarios")); }, []);
  const persistPricingConfig = useCallback((next) => { lastWriteRef.current = Date.now(); setPricingConfig(next); saveKey(KEYS.pricing, next).then((ok) => warnIfSaveFailed(ok, "configuración de pricing")); }, []);
  const persistImportaciones = useCallback((next) => { lastWriteRef.current = Date.now(); setImportaciones(next); saveKey(KEYS.importaciones, next).then((ok) => warnIfSaveFailed(ok, "registro de importaciones")); }, []);
  const persistCajas = useCallback((next) => { lastWriteRef.current = Date.now(); setCajas(next); saveKey(KEYS.cajas, next).then((ok) => warnIfSaveFailed(ok, "apertura y cierre de caja")); }, []);
  const persistOperativaConfig = useCallback((next) => { lastWriteRef.current = Date.now(); setOperativaConfig(next); saveKey(KEYS.operativa, next).then((ok) => warnIfSaveFailed(ok, "parámetros de inteligencia operativa")); }, []);
  const persistCategorias = useCallback((next) => { lastWriteRef.current = Date.now(); setCategorias(next); saveKey(KEYS.categorias, next).then((ok) => warnIfSaveFailed(ok, "categorías")); }, []);

  // Ventas netas de IVA para analítica: el IVA no es ingreso del negocio (es de la DIAN). Cartera y caja usan el total real.
  const ventasNetas = useMemo(
    () => (ventas.some((v) => v.iva) ? ventas.map((v) => (v.iva ? { ...v, total: v.total - v.iva } : v)) : ventas),
    [ventas]
  );

  // ---- cartera calculada por cliente ----
  const carteraPorCliente = useMemo(() => {
    const map = {};
    for (const c of clientes) map[c.id] = { cliente: c, facturado: 0, devuelto: 0, recibido: 0 };
    for (const v of ventas) {
      if (v.metodoPago === "credito" && map[v.clienteId]) map[v.clienteId].facturado += v.total;
    }
    for (const d of devoluciones) {
      const venta = ventas.find((v) => v.id === d.ventaId);
      if (venta && venta.metodoPago === "credito" && map[venta.clienteId]) {
        map[venta.clienteId].devuelto += d.total;
      }
    }
    for (const r of recibos) {
      if (map[r.clienteId]) map[r.clienteId].recibido += r.valor;
    }
    return Object.values(map).map((x) => ({
      ...x,
      saldo: x.facturado - x.devuelto - x.recibido,
    }));
  }, [clientes, ventas, devoluciones, recibos]);

  const carteraTotal = useMemo(
    () => carteraPorCliente.reduce((s, c) => s + Math.max(0, c.saldo), 0),
    [carteraPorCliente]
  );

  const productosStockBajo = useMemo(
    () => productos.filter((p) => p.stock <= p.stockMin),
    [productos]
  );

  if (!loading && loadError) {
    return (
      <div style={styles.loadingWrap}>
        <div style={{ ...styles.loadingBox, maxWidth: 440, textAlign: "center" }}>
          <div style={{ fontWeight: 700, marginBottom: 6 }}>No se pudieron leer tus datos</div>
          <div style={{ fontSize: 13.5, marginBottom: 12, color: "#5F717C" }}>Puede ser un fallo momentáneo de conexión. No se ha cambiado ni borrado nada. Pulsa Reintentar.</div>
          <div style={{ fontSize: 11.5, marginBottom: 12, color: "#8894A0" }}>{loadError}</div>
          <button className="srtf-btn-primary" onClick={() => window.location.reload()}>Reintentar</button>
        </div>
      </div>
    );
  }

  if (loading) {
    return (
      <div style={styles.loadingWrap}>
        <div style={styles.loadingBox}>Cargando Salue…</div>
      </div>
    );
  }

  function siguienteNumero(tipo) {
    const cfg = numeracion[tipo] || NUMERACION_DEFAULT[tipo];
    const numero = formatNumeroDoc(cfg);
    persistNumeracion({ ...numeracion, [tipo]: { ...cfg, siguiente: cfg.siguiente + 1 } });
    return numero;
  }

  // Usuario que está operando ahora (para registrar quién vende y quién cobra).
  const vendedorActual = usuarioActual || (usuarios.length <= 1 ? usuarios[0] : null);

  // Exporta los datos a un archivo JSON. Sirve para la app de analítica y como copia de seguridad.
  // Sin imágenes el archivo es liviano (para analítica); con imágenes es un respaldo completo.
  function exportarDatos(conImagenes) {
    try {
      const datos = {
        formato: "salue-export",
        version: 1,
        generado: new Date().toISOString(),
        incluyeImagenes: !!conImagenes,
        empresa,
        productos: conImagenes ? productos : productos.map((p) => ({ ...p, imagenUrl: "" })),
        categorias, clientes, proveedores, ventas, cotizaciones, devoluciones, compras, egresos, recibos, importaciones, cajas,
        // copia de TODAS las claves de almacenamiento, para poder restaurar el sistema completo en la versión web
        claves: {
          productos: conImagenes ? productos : productos.map((p) => ({ ...p, imagenUrl: "" })),
          clientes, proveedores, ventas, cotizaciones, devoluciones, compras, egresos, recibos, categorias, importaciones, cajas,
          config, empresa, numeracion, plantilla, usuarios, pricing: pricingConfig, operativa: operativaConfig,
        },
      };
      const blob = new Blob([JSON.stringify(datos)], { type: "application/json;charset=utf-8;" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `salue-datos-${conImagenes ? "respaldo-completo-" : ""}${todayISO()}.json`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      notify(conImagenes ? "Respaldo completo descargado" : "Datos para analítica descargados");
    } catch (e) {
      notify("No se pudo generar el archivo de exportación", "error");
    }
  }

  const ctx = {
    vendedorActual,
    pedidoFacturar, setPedidoFacturar,
    productos, persistProductos,
    clientes, persistClientes,
    proveedores, persistProveedores,
    ventas, persistVentas,
    cotizaciones, persistCotizaciones,
    devoluciones, persistDevoluciones,
    compras, persistCompras,
    egresos, persistEgresos,
    recibos, persistRecibos,
    carteraPorCliente, carteraTotal, productosStockBajo,
    config, persistConfig,
    empresa, persistEmpresa,
    numeracion, persistNumeracion,
    plantilla, persistPlantilla,
    usuarios, persistUsuarios, usuarioActual,
    pricingConfig, persistPricingConfig,
    categorias, persistCategorias,
    operativaConfig, persistOperativaConfig,
    importaciones, persistImportaciones, exportarDatos,
    cajas, persistCajas,
    irA: (id) => { if (tienePermiso(usuarioActual || (usuarios.length <= 1 ? usuarios[0] : null), id)) setTab(id); else notify("No tienes permiso para abrir esa sección.", "error"); },
    siguienteNumero,
    notify,
  };

  const usuarioEfectivo = usuarioActual || (usuarios.length <= 1 ? usuarios[0] : null);

  if (!usuarioEfectivo) {
    return (
      <div className="srtf-app" style={styles.app}>
        <style>{css}</style>
        <LoginScreen
          usuarios={usuarios}
          error={errorLogin}
          onLogin={(usuario, pin) => {
            if (usuario.pin === pin) { setErrorLogin(""); setUsuarioActual(usuario); }
            else setErrorLogin("PIN incorrecto");
          }}
        />
      </div>
    );
  }

  const tabsPermitidos = TABS.filter((t) => tienePermiso(usuarioEfectivo, t.id));

  // Menú: la analítica va en un solo módulo "Analítica" (después de Clientes) con un menú que se despliega al pasar el mouse.
  const subAnalitica = tabsPermitidos.filter((t) => ANALITICA_IDS.includes(t.id));
  const tabsSueltos = tabsPermitidos.filter((t) => !ANALITICA_IDS.includes(t.id));
  const entradasMenu = [];
  let analiticaPuesta = false;
  for (const t of tabsSueltos) {
    if (subAnalitica.length && !analiticaPuesta && t.grupo === "Sistema") { entradasMenu.push({ tipo: "analitica" }); analiticaPuesta = true; }
    entradasMenu.push({ tipo: "tab", t });
    if (t.id === "clientes" && subAnalitica.length && !analiticaPuesta) { entradasMenu.push({ tipo: "analitica" }); analiticaPuesta = true; }
  }
  if (subAnalitica.length && !analiticaPuesta) entradasMenu.push({ tipo: "analitica" });
  const grupoDe = (e) => (e.tipo === "analitica" ? "Operación" : e.t.grupo);

  function abrirAnalitica() {
    clearTimeout(cerrarFlyRef.current);
    const b = analiticaBtnRef.current;
    if (b) {
      const r = b.getBoundingClientRect();
      const side = b.closest(".srtf-sidebar");
      const sr = side ? side.getBoundingClientRect() : r;
      setFlyPos({ top: Math.max(8, Math.min(r.top, window.innerHeight - 40 - subAnalitica.length * 42)), left: sr.right });
    }
    setAnaliticaOpen(true);
  }
  // En celular (sin mouse) el menú se abre y se cierra tocando; con mouse se abre al pasar el cursor.
  const hayMouse = () => typeof window !== "undefined" && !!window.matchMedia && window.matchMedia("(hover: hover)").matches;
  function entrarAnalitica() { if (hayMouse()) abrirAnalitica(); }
  function clicAnalitica() { if (!hayMouse() && analiticaOpen) setAnaliticaOpen(false); else abrirAnalitica(); }
  function cerrarAnalitica() {
    if (!hayMouse()) return;
    clearTimeout(cerrarFlyRef.current);
    cerrarFlyRef.current = setTimeout(() => setAnaliticaOpen(false), 220);
  }

  return (
    <div className="srtf-app" style={styles.app}>
      <style>{css}</style>
      <button className="srtf-navtoggle" onClick={() => setNavOpen((o) => !o)} aria-label="Abrir menú">
        ☰ {TABS.find((t) => t.id === tab)?.label}
      </button>
      <nav className={"srtf-sidebar" + (navOpen ? " open" : "")}>
        <div className="srtf-brand">
          <SalueMark size={36} />
          <div>
            <div className="srtf-brand-name">Salue</div>
            <div className="srtf-brand-sub">Gestión para distribuidoras</div>
          </div>
        </div>
        <div className="srtf-navlist">
          {entradasMenu.map((e, idx) => {
            const grupo = grupoDe(e);
            const nuevoGrupo = idx === 0 || grupoDe(entradasMenu[idx - 1]) !== grupo;
            return (
              <React.Fragment key={e.tipo === "analitica" ? "analitica-menu" : e.t.id}>
                {nuevoGrupo && <div className="srtf-navgroup">{grupo}</div>}
                {e.tipo === "analitica" ? (
                  <div onMouseEnter={entrarAnalitica} onMouseLeave={cerrarAnalitica}>
                    <button
                      ref={analiticaBtnRef}
                      className={"srtf-navitem srtf-navparent" + (ANALITICA_IDS.includes(tab) ? " active" : "") + (analiticaOpen ? " hover" : "")}
                      onClick={clicAnalitica}
                      aria-haspopup="true"
                      aria-expanded={analiticaOpen}
                    >
                      <span className="srtf-navicon">📈</span>
                      <span style={{ flex: 1 }}>Analítica</span>
                      <span style={{ opacity: 0.7 }}>▸</span>
                    </button>
                    {analiticaOpen && !hayMouse() && subAnalitica.map((t) => (
                      <button
                        key={t.id}
                        className={"srtf-navitem srtf-navsub" + (tab === t.id ? " active" : "")}
                        onClick={() => { setTab(t.id); setNavOpen(false); setAnaliticaOpen(false); }}
                      >
                        <span className="srtf-navicon">{t.icon}</span>
                        {t.label}
                      </button>
                    ))}
                  </div>
                ) : (
                  <button
                    className={"srtf-navitem" + (tab === e.t.id ? " active" : "")}
                    onClick={() => { setTab(e.t.id); setNavOpen(false); setAnaliticaOpen(false); }}
                  >
                    <span className="srtf-navicon">{e.t.icon}</span>
                    {e.t.label}
                  </button>
                )}
              </React.Fragment>
            );
          })}
        </div>
        {analiticaOpen && hayMouse() && (
          <div className="srtf-flyout" style={{ top: flyPos.top, left: flyPos.left }} onMouseEnter={entrarAnalitica} onMouseLeave={cerrarAnalitica}>
            <div className="srtf-flyout-title">Analítica</div>
            {subAnalitica.map((t) => (
              <button
                key={t.id}
                className={"srtf-navitem" + (tab === t.id ? " active" : "")}
                onClick={() => { setTab(t.id); setNavOpen(false); setAnaliticaOpen(false); }}
              >
                <span className="srtf-navicon">{t.icon}</span>
                {t.label}
              </button>
            ))}
          </div>
        )}
        <div className="srtf-userbadge">
          <div>
            <div className="srtf-row-title">{usuarioEfectivo.nombre}</div>
            <div className="srtf-row-sub">{usuarioEfectivo.rol}</div>
          </div>
          {usuarios.length > 1 && (
            <button className="srtf-linklike" onClick={() => setUsuarioActual(null)}>Cambiar</button>
          )}
        </div>
        <button className="srtf-syncbtn" onClick={() => {
          if (Date.now() - lastWriteRef.current < 15000) {
            notify("Espera unos segundos: hay un cambio reciente guardándose. Vuelve a intentar en un momento.", "error");
            return;
          }
          window.location.reload();
        }}>
          ↻ Actualizar datos (recarga la página)
        </button>
        <button className="srtf-syncbtn" onClick={() => exportarDatos(false)}>⇩ Exportar datos para analítica</button>
        <button className="srtf-syncbtn" onClick={() => exportarDatos(true)}>⇩ Respaldo completo (con imágenes)</button>
        <div className="srtf-navfoot">
          {lastSync ? `Última carga: ${lastSync.toLocaleTimeString("es-CO", { hour: "2-digit", minute: "2-digit" })}` : ""}
          <br />Datos guardados en la nube
          <br /><span style={{ opacity: 0.6 }}>{BUILD_VERSION}</span></div>
      </nav>

      <main className="srtf-main">
        {persistenceOk === false && (
          <div className="srtf-banner-error">
            <div>
              <strong>No se pudo conectar el guardado en la nube.</strong> Los cambios que hagas ahora solo se mantienen mientras esta pestaña siga abierta; si la cierras o recargas, se pueden perder. Revisa tu conexión a internet.
            </div>
            <button className="srtf-btn-secondary" onClick={reintentarConexion}>Reintentar conexión</button>
          </div>
        )}
        {tab === "analitica" && <CentroAnalitica {...ctx} ventas={ventasNetas} />}
        {tab === "dashboard" && <Dashboard {...ctx} ventas={ventasNetas} />}
        {tab === "facturas" && <FacturasVenta {...ctx} />}
        {tab === "pedidosvend" && <PedidosVendedores {...ctx} />}
        {tab === "logistica" && <Logistica {...ctx} />}
        {tab === "devoluciones" && <Devoluciones {...ctx} />}
        {tab === "inventario" && <Inventario {...ctx} />}
        {tab === "compras" && <Compras {...ctx} />}
        {tab === "egresos" && <Egresos {...ctx} />}
        {tab === "recibos" && <Recibos {...ctx} />}
        {tab === "cartera" && <Cartera {...ctx} />}
        {tab === "clientes" && <Clientes {...ctx} />}
        {tab === "proveedores" && <Proveedores {...ctx} />}
        {tab === "reportes" && <Reportes {...ctx} ventas={ventasNetas} />}
        {tab === "pricing" && <Pricing {...ctx} ventas={ventasNetas} />}
        {tab === "finanzas" && <Finanzas {...ctx} />}
        {tab === "inteligencia" && <InteligenciaOperativa {...ctx} ventas={ventasNetas} />}
        {tab === "configuracion" && <Configuracion {...ctx} />}
      </main>

      {toast && (
        <div className={"srtf-toast " + toast.kind}>{toast.msg}</div>
      )}
    </div>
  );
}

/* =========================== DASHBOARD =========================== */
function LoginScreen({ usuarios, error, onLogin }) {
  const [usuarioId, setUsuarioId] = useState(usuarios[0]?.id || "");
  const [pin, setPin] = useState("");

  function submit() {
    const usuario = usuarios.find((u) => u.id === usuarioId);
    if (!usuario) return;
    onLogin(usuario, pin);
  }

  return (
    <div className="srtf-login-wrap">
      <div className="srtf-login-card">
        <div className="srtf-brand" style={{ marginBottom: 20, justifyContent: "center" }}>
          <SalueMark size={36} />
          <div>
            <div className="srtf-brand-name" style={{ color: "#182228" }}>Salue</div>
            <div className="srtf-brand-sub">Inicia sesión para continuar</div>
          </div>
        </div>

        <label className="srtf-label">Usuario</label>
        <select className="srtf-input" value={usuarioId} onChange={(e) => setUsuarioId(e.target.value)}>
          {usuarios.map((u) => <option key={u.id} value={u.id}>{u.nombre} ({u.rol})</option>)}
        </select>

        <label className="srtf-label">PIN</label>
        <input
          className="srtf-input"
          type="password"
          inputMode="numeric"
          value={pin}
          onChange={(e) => setPin(e.target.value)}
          onKeyDown={(e) => e.key === "Enter" && submit()}
          autoFocus
        />
        {error && <p className="srtf-hint" style={{ color: "#C0432F" }}>{error}</p>}
        <button className="srtf-btn-primary" style={{ width: "100%", marginTop: 6 }} onClick={submit}>Ingresar</button>
      </div>
    </div>
  );
}

function Dashboard({ ventas, cotizaciones, productos, productosStockBajo, carteraTotal, compras, egresos }) {
  const hoy = todayISO();
  const mesActual = hoy.slice(0, 7);
  const ventasHoy = ventas.filter((v) => v.fecha === hoy).reduce((s, v) => s + v.total, 0);
  const ventasDelMes = ventas.filter((v) => v.fecha.startsWith(mesActual));
  const ventasMes = ventasDelMes.reduce((s, v) => s + v.total, 0);
  const numVentasHoy = ventas.filter((v) => v.fecha === hoy).length;
  const valorInventario = productos.reduce((s, p) => s + p.stock * p.costo, 0);
  const pedidosPendientes = cotizaciones.filter((c) => c.estado === "pendiente");

  const costoMercanciaVendidaMes = ventasDelMes.reduce((s, v) => {
    return s + v.items.reduce((s2, i) => {
      const prod = productos.find((p) => p.id === i.productoId);
      return s2 + Number(i.cantidad) * (prod ? prod.costo : 0);
    }, 0);
  }, 0);
  const utilidadBruta = ventasMes - costoMercanciaVendidaMes;
  const margenBruto = ventasMes ? (utilidadBruta / ventasMes) * 100 : 0;

  const gastosMes = egresos.filter((e) => e.fecha.startsWith(mesActual)).reduce((s, e) => s + e.valor, 0);
  const utilidadNeta = utilidadBruta - gastosMes;
  const margenNeto = ventasMes ? (utilidadNeta / ventasMes) * 100 : 0;

  // Capital represado: productos con existencia que apenas se han movido en los últimos 60 días.
  const UMBRAL_ROTACION_BAJA = 0.2; // vendió menos del 20% de su stock actual en 60 días
  const hace60 = new Date();
  hace60.setDate(hace60.getDate() - 60);
  const hace60ISO = hace60.toISOString().slice(0, 10);
  const vendidos60 = new Map();
  for (const v of ventas) {
    if (v.fecha < hace60ISO) continue;
    for (const i of v.items) vendidos60.set(i.productoId, (vendidos60.get(i.productoId) || 0) + Number(i.cantidad));
  }
  const bajoMovimiento = productos
    .filter((p) => p.stock > 0)
    .map((p) => {
      const vendido60 = vendidos60.get(p.id) || 0;
      return { ...p, vendido60, capital: p.stock * p.costo };
    })
    .filter((p) => p.vendido60 / p.stock < UMBRAL_ROTACION_BAJA)
    .sort((a, b) => b.capital - a.capital);
  const capitalRepresado = bajoMovimiento.reduce((s, p) => s + p.capital, 0);

  const recientes = [...ventas].sort((a, b) => (a.fecha + a.hora < b.fecha + b.hora ? 1 : -1)).slice(0, 8);

  return (
    <div>
      <PageHeader title="Panel general" subtitle={`Hoy, ${fmtDate(hoy)}`} />
      <div className="srtf-grid-cards">
        <MetricCard label="Ventas de hoy" value={formatCOP(ventasHoy)} hint={`${numVentasHoy} facturas`} />
        <MetricCard label="Ventas del mes" value={formatCOP(ventasMes)} hint="Acumulado mes en curso" />
        <MetricCard label="Productos con stock bajo" value={String(productos.filter((p) => p.stock <= (p.stockMin || 0)).length)} hint="En o por debajo del mínimo" tone={productos.some((p) => p.stock <= (p.stockMin || 0)) ? "warn" : "ok"} />
        <MetricCard label="Cartera pendiente" value={formatCOP(carteraTotal)} hint="Por cobrar a clientes" tone={carteraTotal > 0 ? "warn" : "ok"} />
        <MetricCard label="Valor de inventario" value={formatCOP(valorInventario)} hint={`${productos.length} productos activos`} />
        <MetricCard
          label="Margen bruto (mes)"
          value={`${margenBruto.toFixed(1)}%`}
          hint={`Utilidad bruta: ${formatCOP(utilidadBruta)}`}
          tone={margenBruto < 0 ? "warn" : "ok"}
        />
        <MetricCard
          label="Margen neto (mes)"
          value={`${margenNeto.toFixed(1)}%`}
          hint={`Tras gastos (${formatCOP(gastosMes)}): ${formatCOP(utilidadNeta)}`}
          tone={margenNeto < 0 ? "warn" : "ok"}
        />
        <MetricCard
          label="Capital represado (60 días)"
          value={formatCOP(capitalRepresado)}
          hint={`${bajoMovimiento.length} producto(s) con poco movimiento`}
          tone={bajoMovimiento.length > 0 ? "warn" : "ok"}
        />
      </div>
      <p className="srtf-hint" style={{ marginTop: -10 }}>
        El margen se calcula con el costo <strong>actual</strong> registrado en Inventario para cada producto vendido este mes, no con el costo histórico exacto de cada venta.
      </p>

      <div className="srtf-twocol">
        <div className="srtf-card">
          <h3>Últimos movimientos de venta</h3>
          {recientes.length === 0 && <p className="srtf-empty">Aún no hay ventas registradas. Ve a "Facturas de venta" para crear la primera.</p>}
          {recientes.map((v) => (
            <div key={v.id} className="srtf-row">
              <div>
                <div className="srtf-row-title">{v.numero}</div>
                <div className="srtf-row-sub">{v.clienteNombre} · {fmtDate(v.fecha)}</div>
              </div>
              <div className="srtf-row-value">{formatCOP(v.total)}</div>
            </div>
          ))}
        </div>

        <div className="srtf-card">
          <h3>Alertas de stock bajo</h3>
          {productosStockBajo.length === 0 && <p className="srtf-empty">Todos los productos están por encima del mínimo.</p>}
          {productosStockBajo.slice(0, 8).map((p) => (
            <div key={p.id} className="srtf-row">
              <div>
                <div className="srtf-row-title">{p.nombre}</div>
                <div className="srtf-row-sub">{p.codigo}</div>
              </div>
              <div className="srtf-row-value warn">{p.stock} {p.unidad}</div>
            </div>
          ))}
          {productosStockBajo.length > 8 && <p className="srtf-empty">+{productosStockBajo.length - 8} productos más bajo el mínimo</p>}
        </div>
      </div>

      <div className="srtf-twocol">
        <div className="srtf-card">
          <h3>Compras y egresos del mes</h3>
          <div className="srtf-row">
            <div className="srtf-row-title">Compras registradas</div>
            <div className="srtf-row-value">{formatCOP(compras.filter((c) => c.fecha.startsWith(mesActual)).reduce((s, c) => s + c.total, 0))}</div>
          </div>
          <div className="srtf-row">
            <div className="srtf-row-title">Egresos registrados</div>
            <div className="srtf-row-value">{formatCOP(egresos.filter((e) => e.fecha.startsWith(mesActual)).reduce((s, e) => s + e.valor, 0))}</div>
          </div>
        </div>

        <div className="srtf-card">
          <h3>Capital represado en productos de bajo movimiento</h3>
          <p className="srtf-hint" style={{ marginTop: -6 }}>Existencia valorizada de productos que vendieron menos del 20% de su stock en los últimos 60 días.</p>
          {bajoMovimiento.length === 0 && <p className="srtf-empty">Ningún producto cumple ese criterio por ahora.</p>}
          {bajoMovimiento.slice(0, 8).map((p) => (
            <div key={p.id} className="srtf-row">
              <div>
                <div className="srtf-row-title">{p.nombre}</div>
                <div className="srtf-row-sub">{p.codigo} · Vendido en 60 días: {p.vendido60} {p.unidad} · Stock: {p.stock} {p.unidad}</div>
              </div>
              <div className="srtf-row-value warn">{formatCOP(p.capital)}</div>
            </div>
          ))}
          {bajoMovimiento.length > 8 && <p className="srtf-empty">+{bajoMovimiento.length - 8} producto(s) más con capital represado</p>}
        </div>
      </div>
    </div>
  );
}

function MetricCard({ label, value, hint, tone }) {
  return (
    <div className="srtf-metric">
      <div className="srtf-metric-label">{label}</div>
      <div className={"srtf-metric-value" + (tone === "warn" ? " warn" : "")}>{value}</div>
      {hint && <div className="srtf-metric-hint">{hint}</div>}
    </div>
  );
}

function PageHeader({ title, subtitle, action }) {
  return (
    <div className="srtf-pageheader">
      <div>
        <h1>{title}</h1>
        {subtitle && <p>{subtitle}</p>}
      </div>
      {action}
    </div>
  );
}

/* =========================== TOMAR PEDIDO (VENDEDOR) =========================== */
const LIMITE_SUGERENCIAS = 50;

function Pedido({ productos, clientes, persistClientes, cotizaciones, persistCotizaciones, siguienteNumero, notify, vendedorActual }) {
  const [search, setSearch] = useState("");
  const [searchLenta, setSearchLenta] = useState("");
  const [cart, setCart] = useState([]);
  const [clienteId, setClienteId] = useState("cli-generico");
  const [descuento, setDescuento] = useState(0);
  const [notas, setNotas] = useState("");
  const [busquedaCliente, setBusquedaCliente] = useState("");
  const [mostrarNuevoCliente, setMostrarNuevoCliente] = useState(false);
  const [nuevoCliente, setNuevoCliente] = useState({ nombre: "", nit: "", telefono: "", direccion: "" });

  // El campo de texto se actualiza al instante (se siente fluido al escribir),
  // pero el filtrado/renderizado del catálogo espera un respiro breve — así
  // no se recalcula ni se repinta la lista completa en cada tecla.
  useEffect(() => {
    const t = setTimeout(() => setSearchLenta(search), 150);
    return () => clearTimeout(t);
  }, [search]);

  const matches = useMemo(() => {
    if (!searchLenta.trim()) return [];
    const s = searchLenta.toLowerCase();
    return productos
      .filter((p) => p.nombre.toLowerCase().includes(s) || p.codigo.toLowerCase().includes(s) || (p.codigoBarras && p.codigoBarras.includes(s)));
  }, [searchLenta, productos]);

  const matchesVisibles = matches.slice(0, LIMITE_SUGERENCIAS);

  const clienteMatches = useMemo(() => {
    if (!busquedaCliente.trim()) return [];
    const s = busquedaCliente.toLowerCase();
    return clientes.filter((c) => c.nombre.toLowerCase().includes(s) || (c.nit || "").toLowerCase().includes(s)).slice(0, 8);
  }, [busquedaCliente, clientes]);

  const clienteSeleccionado = clientes.find((c) => c.id === clienteId);

  function crearClienteRapido() {
    if (!nuevoCliente.nombre.trim()) { notify("Indica el nombre del cliente", "error"); return; }
    const cliente = { id: uid(), ...nuevoCliente };
    persistClientes([...clientes, cliente]);
    setClienteId(cliente.id);
    setNuevoCliente({ nombre: "", nit: "", telefono: "", direccion: "" });
    setMostrarNuevoCliente(false);
    setBusquedaCliente("");
    notify(`Cliente "${cliente.nombre}" creado y seleccionado`);
  }

  function addToCart(p) {
    setCart((c) => {
      const existing = c.find((i) => i.productoId === p.id);
      if (existing) return c.map((i) => (i.productoId === p.id ? { ...i, cantidad: i.cantidad + 1 } : i));
      return [...c, { productoId: p.id, nombre: p.nombre, codigo: p.codigo, precio: p.precio, cantidad: 1, unidad: p.unidad, stockRef: p.stock, imagenUrl: p.imagenUrl }];
    });
    setSearch("");
  }

  function handleSearchKeyDown(e) {
    if (e.key !== "Enter") return;
    const val = search.trim();
    if (!val) return;
    const porBarras = productos.find((p) => p.codigoBarras && p.codigoBarras === val);
    const porCodigo = productos.find((p) => p.codigo.toLowerCase() === val.toLowerCase());
    const encontrado = porBarras || porCodigo;
    if (encontrado) { addToCart(encontrado); return; }
    if (matches.length === 1) { addToCart(matches[0]); return; }
    if (matches.length === 0) notify(`No se encontró ningún producto con "${val}"`, "error");
  }

  function changeQty(productoId, raw) {
    setCart((c) => c.map((i) => {
      if (i.productoId !== productoId) return i;
      if (raw === "") return { ...i, cantidad: "" };
      const n = Number(raw);
      return Number.isNaN(n) ? i : { ...i, cantidad: n };
    }));
  }

  function blurQty(productoId) {
    setCart((c) => c.map((i) => (i.productoId === productoId ? { ...i, cantidad: Math.max(0.001, Number(i.cantidad) || 0.001) } : i)));
  }

  function removeItem(productoId) {
    setCart((c) => c.filter((i) => i.productoId !== productoId));
  }

  const subtotal = cart.reduce((s, i) => s + i.precio * i.cantidad, 0);
  const total = Math.max(0, subtotal - Number(descuento || 0));

  function enviarACaja() {
    if (cart.length === 0) { notify("Agrega al menos un producto al pedido", "error"); return; }
    const cliente = clientes.find((c) => c.id === clienteId);
    const now = new Date();
    const cot = {
      id: uid(),
      numero: siguienteNumero("cotizaciones"),
      fecha: todayISO(),
      hora: now.toTimeString().slice(0, 5),
      clienteId,
      clienteNombre: cliente ? cliente.nombre : "Cliente Mostrador",
      items: cart.map((i) => ({ productoId: i.productoId, nombre: i.nombre, codigo: i.codigo, cantidad: i.cantidad, precio: i.precio })),
      subtotal,
      descuento: Number(descuento || 0),
      total,
      notas,
      estado: "pendiente",
      vendedorId: vendedorActual ? vendedorActual.id : null,
      vendedorNombre: vendedorActual ? vendedorActual.nombre : "",
    };
    persistCotizaciones([...cotizaciones, cot]);
    setCart([]); setDescuento(0); setNotas(""); setClienteId("cli-generico");
    notify(`Pedido ${cot.numero} enviado a caja por ${formatCOP(total)}`);
  }

  const misPedidosHoy = [...cotizaciones]
    .filter((c) => c.fecha === todayISO())
    .sort((a, b) => (a.hora < b.hora ? 1 : -1));

  return (
    <div>
      <PageHeader title="Tomar pedido" subtitle="Arma el pedido del cliente y envíalo a caja para que lo cobren" />

      <div className="srtf-pos-layout">
        <div className="srtf-card">
          <div className="srtf-searchwrap">
            <input
              className="srtf-input"
              placeholder="Buscar producto, o escanea el código de barras…"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              onKeyDown={handleSearchKeyDown}
              autoFocus
            />
            <p className="srtf-hint" style={{ marginTop: -6 }}>📷 Con el lector de código de barras conectado (USB o Bluetooth), solo escanea el producto aquí — se agrega solo al pedido.</p>
          </div>
          {matches.length > 0 && (
            <>
              <p className="srtf-row-sub" style={{ margin: "0 0 6px" }}>
                {matches.length} resultado{matches.length === 1 ? "" : "s"}
                {matches.length > LIMITE_SUGERENCIAS ? ` · mostrando los primeros ${LIMITE_SUGERENCIAS}, sigue escribiendo para afinar` : ""}
              </p>
              <div className="srtf-suggest">
                {matchesVisibles.map((p) => (
                  <button key={p.id} className="srtf-suggest-item" onClick={() => addToCart(p)}>
                    <div className="srtf-suggest-main">
                      <ProductThumb url={p.imagenUrl} nombre={p.nombre} size={32} />
                      <div>
                        <div className="srtf-row-title">{p.nombre}</div>
                        <div className="srtf-row-sub">{p.codigo} · Stock: {p.stock} {p.unidad}</div>
                      </div>
                    </div>
                    <div className="srtf-row-value">{formatCOP(p.precio)}</div>
                  </button>
                ))}
              </div>
            </>
          )}

          <table className="srtf-table">
            <thead><tr><th></th><th>Producto</th><th>Cant.</th><th>Precio</th><th>Subtotal</th><th></th></tr></thead>
            <tbody>
              {cart.map((i) => (
                <tr key={i.productoId}>
                  <td><ProductThumb url={i.imagenUrl} nombre={i.nombre} size={32} /></td>
                  <td>{i.nombre}<div className="srtf-row-sub">{i.codigo}</div></td>
                  <td><input type="number" min="0.001" step="any" className="srtf-input-qty" value={i.cantidad} onChange={(e) => changeQty(i.productoId, e.target.value)} onBlur={() => blurQty(i.productoId)} /></td>
                  <td>{formatCOP(i.precio)}</td>
                  <td>{formatCOP(i.precio * (Number(i.cantidad) || 0))}</td>
                  <td><button className="srtf-icon-btn" onClick={() => removeItem(i.productoId)}>✕</button></td>
                </tr>
              ))}
              {cart.length === 0 && <tr><td colSpan={6} className="srtf-empty">El pedido está vacío. Busca un producto arriba.</td></tr>}
            </tbody>
          </table>
        </div>

        <div className="srtf-card srtf-pos-summary">
          <h3>Resumen del pedido</h3>
          <label className="srtf-label">Cliente</label>
          <div className="srtf-clienterow">
            <div style={{ flex: 1 }}>{clienteSeleccionado ? clienteSeleccionado.nombre : "Sin cliente"}</div>
            <button className="srtf-linklike" onClick={() => setMostrarNuevoCliente((v) => !v)}>
              {mostrarNuevoCliente ? "Cancelar" : "+ Nuevo / buscar"}
            </button>
          </div>

          {mostrarNuevoCliente && (
            <div className="srtf-cliente-panel">
              <input
                className="srtf-input"
                placeholder="Buscar cliente por nombre o NIT…"
                value={busquedaCliente}
                onChange={(e) => setBusquedaCliente(e.target.value)}
              />
              {clienteMatches.length > 0 && (
                <div className="srtf-suggest">
                  {clienteMatches.map((c) => (
                    <button
                      key={c.id}
                      className="srtf-suggest-item"
                      onClick={() => { setClienteId(c.id); setMostrarNuevoCliente(false); setBusquedaCliente(""); }}
                    >
                      <div>
                        <div className="srtf-row-title">{c.nombre}</div>
                        <div className="srtf-row-sub">{c.nit || "Sin NIT"}</div>
                      </div>
                    </button>
                  ))}
                </div>
              )}

              <button
                className="srtf-linklike"
                onClick={() => { setClienteId("cli-generico"); setMostrarNuevoCliente(false); setBusquedaCliente(""); }}
              >
                Usar Cliente Mostrador
              </button>

              <div className="srtf-tirilla-divider" />
              <p className="srtf-hint" style={{ marginTop: 0 }}>¿No existe? Créalo aquí mismo:</p>
              <input className="srtf-input" placeholder="Nombre *" value={nuevoCliente.nombre} onChange={(e) => setNuevoCliente({ ...nuevoCliente, nombre: e.target.value })} />
              <input className="srtf-input" placeholder="NIT / Cédula" value={nuevoCliente.nit} onChange={(e) => setNuevoCliente({ ...nuevoCliente, nit: e.target.value })} />
              <input className="srtf-input" placeholder="Teléfono" value={nuevoCliente.telefono} onChange={(e) => setNuevoCliente({ ...nuevoCliente, telefono: e.target.value })} />
              <input className="srtf-input" placeholder="Dirección" value={nuevoCliente.direccion} onChange={(e) => setNuevoCliente({ ...nuevoCliente, direccion: e.target.value })} />
              <button className="srtf-btn-primary" style={{ width: "100%" }} onClick={crearClienteRapido}>Crear y seleccionar</button>
            </div>
          )}

          <label className="srtf-label">Descuento (COP)</label>
          <input className="srtf-input" type="number" min="0" value={descuento} onChange={(e) => setDescuento(e.target.value)} />

          <label className="srtf-label">Notas para el cajero</label>
          <input className="srtf-input" value={notas} onChange={(e) => setNotas(e.target.value)} placeholder="Opcional" />

          <div className="srtf-summary-line"><span>Subtotal</span><span>{formatCOP(subtotal)}</span></div>
          <div className="srtf-summary-line"><span>Descuento</span><span>-{formatCOP(descuento)}</span></div>
          <div className="srtf-summary-total"><span>Total</span><span>{formatCOP(total)}</span></div>

          <button className="srtf-btn-primary" onClick={enviarACaja}>Enviar a caja</button>
          <p className="srtf-hint">El pago y la factura se generan desde el computador de caja. El stock no se descuenta hasta que se cobre.</p>
        </div>
      </div>

      <div className="srtf-card">
        <h3>Pedidos enviados hoy</h3>
        {misPedidosHoy.length === 0 && <p className="srtf-empty">Aún no has enviado pedidos hoy.</p>}
        {misPedidosHoy.map((c) => (
          <div key={c.id} className="srtf-row">
            <div>
              <div className="srtf-row-title">{c.numero} · {c.clienteNombre}</div>
              <div className="srtf-row-sub">{c.hora} · {c.items.length} producto(s)</div>
            </div>
            <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
              <span className={"srtf-badge " + (c.estado === "facturada" ? "ok" : c.estado === "anulada" ? "off" : "warn")}>
                {c.estado === "facturada" ? "Facturado" : c.estado === "anulada" ? "Anulado" : "Esperando caja"}
              </span>
              <div className="srtf-row-value">{formatCOP(c.total)}</div>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

/* =========================== CAJA (CAJERO) =========================== */
function Caja({ productos, persistProductos, clientes, ventas, persistVentas, cotizaciones, persistCotizaciones, config, persistConfig, empresa, plantilla, siguienteNumero, notify, vendedorActual, cajas, persistCajas, recibos, egresos, devoluciones }) {
  const [search, setSearch] = useState("");
  const [searchLenta, setSearchLenta] = useState("");
  const [cart, setCart] = useState([]);
  const [clienteId, setClienteId] = useState("cli-generico");
  const [metodoPago, setMetodoPago] = useState("efectivo");
  const [descuento, setDescuento] = useState(0);
  const [cotizacionOrigenId, setCotizacionOrigenId] = useState(null);
  const [ultimaFactura, setUltimaFactura] = useState(null);
  const [verUltimaFactura, setVerUltimaFactura] = useState(false);
  const [verResumen, setVerResumen] = useState(false);
  const [preguntaImprimir, setPreguntaImprimir] = useState(null);
  const [mostrarValorRecibido, setMostrarValorRecibido] = useState(false);
  const [valorRecibido, setValorRecibido] = useState("");
  const buscadorRef = useRef(null);

  function enfocarBuscador() {
    // pequeño retraso para que el campo ya esté visible (el modal que se
    // acaba de cerrar todavía está desmontándose en el mismo tick)
    setTimeout(() => buscadorRef.current?.focus(), 50);
  }

  // El campo de texto se actualiza al instante; el filtrado/renderizado del
  // catálogo espera un respiro breve para no recalcular en cada tecla.
  useEffect(() => {
    const t = setTimeout(() => setSearchLenta(search), 150);
    return () => clearTimeout(t);
  }, [search]);

  const pendientes = useMemo(
    () => [...cotizaciones].filter((c) => c.estado === "pendiente").sort((a, b) => (a.hora < b.hora ? 1 : -1)),
    [cotizaciones]
  );

  const matches = useMemo(() => {
    if (!searchLenta.trim()) return [];
    const s = searchLenta.toLowerCase();
    return productos.filter((p) => p.nombre.toLowerCase().includes(s) || p.codigo.toLowerCase().includes(s) || (p.codigoBarras && p.codigoBarras.includes(s)));
  }, [searchLenta, productos]);

  const matchesVisibles = matches.slice(0, LIMITE_SUGERENCIAS);

  function cargarPedido(cot) {
    setCart(cot.items.map((i) => {
      const prod = productos.find((p) => p.id === i.productoId);
      return { ...i, unidad: prod ? prod.unidad : "", stockDisp: prod ? prod.stock : i.cantidad, imagenUrl: prod ? prod.imagenUrl : "" };
    }));
    setClienteId(cot.clienteId);
    setDescuento(cot.descuento || 0);
    setCotizacionOrigenId(cot.id);
  }

  function anularPedido(cot) {
    persistCotizaciones(cotizaciones.map((c) => (c.id === cot.id ? { ...c, estado: "anulada" } : c)));
    notify(`Pedido ${cot.numero} anulado`);
    if (cotizacionOrigenId === cot.id) { setCart([]); setCotizacionOrigenId(null); }
  }

  function addToCart(p) {
    if (!config.permitirSinStock && p.stock <= 0) { notify(`${p.nombre} no tiene existencia disponible`, "error"); return; }
    setCart((c) => {
      const existing = c.find((i) => i.productoId === p.id);
      if (existing) {
        if (!config.permitirSinStock && existing.cantidad + 1 > p.stock) { notify("No hay suficiente existencia", "error"); return c; }
        return c.map((i) => (i.productoId === p.id ? { ...i, cantidad: i.cantidad + 1 } : i));
      }
      return [...c, { productoId: p.id, nombre: p.nombre, codigo: p.codigo, precio: p.precio, cantidad: 1, unidad: p.unidad, stockDisp: p.stock, imagenUrl: p.imagenUrl }];
    });
    setSearch("");
  }

  function handleSearchKeyDown(e) {
    if (e.key !== "Enter") return;
    const val = search.trim();
    if (!val) return;
    const porBarras = productos.find((p) => p.codigoBarras && p.codigoBarras === val);
    const porCodigo = productos.find((p) => p.codigo.toLowerCase() === val.toLowerCase());
    const encontrado = porBarras || porCodigo;
    if (encontrado) { addToCart(encontrado); return; }
    if (matches.length === 1) { addToCart(matches[0]); return; }
    if (matches.length === 0) notify(`No se encontró ningún producto con "${val}"`, "error");
  }

  function changeQty(productoId, raw) {
    setCart((c) => c.map((i) => {
      if (i.productoId !== productoId) return i;
      if (raw === "") return { ...i, cantidad: "" };
      const n = Number(raw);
      return Number.isNaN(n) ? i : { ...i, cantidad: n };
    }));
  }

  function blurQty(productoId) {
    setCart((c) => c.map((i) => {
      if (i.productoId !== productoId) return i;
      let q = Math.max(0.001, Number(i.cantidad) || 0.001);
      if (!config.permitirSinStock && i.stockDisp != null && i.stockDisp > 0) q = Math.min(q, i.stockDisp);
      return { ...i, cantidad: q };
    }));
  }

  function removeItem(productoId) {
    setCart((c) => c.filter((i) => i.productoId !== productoId));
  }

  // Precio editable al facturar (solo si el interruptor del cobro está activo). El precio de lista del producto no cambia.
  function changePrecio(productoId, raw) {
    setCart((c) => c.map((i) => {
      if (i.productoId !== productoId) return i;
      if (raw === "") return { ...i, precio: "" };
      const n = Number(raw);
      return Number.isNaN(n) || n < 0 ? i : { ...i, precio: n };
    }));
  }

  function blurPrecio(productoId) {
    setCart((c) => c.map((i) => {
      if (i.productoId !== productoId) return i;
      if (i.precio !== "" && Number(i.precio) >= 0) return i;
      const prod = productos.find((p) => p.id === productoId);
      return { ...i, precio: prod ? Number(prod.precio) || 0 : 0 }; // vacío: vuelve al precio de lista
    }));
  }

  function limpiar() {
    setCart([]); setDescuento(0); setMetodoPago("efectivo"); setClienteId("cli-generico"); setCotizacionOrigenId(null);
    setMostrarValorRecibido(false); setValorRecibido("");
  }

  const subtotal = cart.reduce((s, i) => s + (Number(i.precio) || 0) * (Number(i.cantidad) || 0), 0);
  const total = Math.max(0, subtotal - Number(descuento || 0));

  const itemsInsuficientes = useMemo(() => {
    if (config.permitirSinStock) return [];
    return cart
      .map((i) => {
        const prod = productos.find((p) => p.id === i.productoId);
        const disponible = prod ? prod.stock : 0;
        return Number(i.cantidad) > disponible ? { ...i, disponible } : null;
      })
      .filter(Boolean);
  }, [cart, productos, config.permitirSinStock]);
  const insuficientesIds = new Set(itemsInsuficientes.map((i) => i.productoId));

  function sugerirValoresPago(totalACobrar) {
    const denominaciones = [1000, 2000, 5000, 10000, 20000, 50000, 100000, 200000];
    const sugeridos = new Set([totalACobrar]);
    for (const d of denominaciones) if (d >= totalACobrar) sugeridos.add(d);
    for (const m of [1000, 5000, 10000, 20000, 50000]) {
      const redondeo = Math.ceil(totalACobrar / m) * m;
      if (redondeo > totalACobrar) sugeridos.add(redondeo);
    }
    return [...sugeridos].sort((a, b) => a - b).slice(0, 5);
  }

  function iniciarCobro() {
    if (cart.length === 0) { notify("Agrega al menos un producto", "error"); return; }
    if (config.solicitarValorRecibido !== false && metodoPago === "efectivo") {
      setValorRecibido(String(total));
      setMostrarValorRecibido(true);
      return;
    }
    finalizarVenta(null);
  }

  function finalizarVenta(valorRecibidoParam) {
    if (cart.length === 0) { notify("Agrega al menos un producto", "error"); return; }
    if (!config.permitirSinStock) {
      for (const item of cart) {
        const prod = productos.find((p) => p.id === item.productoId);
        const disponible = prod ? prod.stock : 0;
        if (Number(item.cantidad) > disponible) {
          notify(`No hay existencia suficiente de "${item.nombre}" (disponible: ${disponible})`, "error");
          return;
        }
      }
    }
    if (metodoPago === "credito" && clienteId === "cli-generico") {
      notify("Selecciona un cliente registrado para ventas a crédito", "error");
      return;
    }
    const cliente = clientes.find((c) => c.id === clienteId);
    const now = new Date();
    const recibido = valorRecibidoParam != null ? Number(valorRecibidoParam) : null;
    const venta = {
      id: uid(),
      numero: siguienteNumero("ventas"),
      fecha: todayISO(),
      hora: now.toTimeString().slice(0, 5),
      clienteId,
      clienteNombre: cliente ? cliente.nombre : "Cliente Mostrador",
      items: cart.map((i) => {
        const prodCosto = productos.find((p) => p.id === i.productoId);
        return { productoId: i.productoId, nombre: i.nombre, codigo: i.codigo, cantidad: i.cantidad, precio: Number(i.precio) || 0, costo: prodCosto ? Number(prodCosto.costo) || 0 : 0 };
      }),
      subtotal,
      descuento: Number(descuento || 0),
      total,
      metodoPago,
      valorRecibido: recibido,
      cambio: recibido != null ? Math.max(0, recibido - total) : null,
      cotizacionId: cotizacionOrigenId || null,
      // El vendedor es quien tomó el pedido; en venta directa, quien cobra. El cajero siempre es quien cobra.
      vendedorId: (() => { const co = cotizaciones.find((c) => c.id === cotizacionOrigenId); return co && co.vendedorId ? co.vendedorId : vendedorActual ? vendedorActual.id : null; })(),
      vendedorNombre: (() => { const co = cotizaciones.find((c) => c.id === cotizacionOrigenId); return co && co.vendedorNombre ? co.vendedorNombre : vendedorActual ? vendedorActual.nombre : ""; })(),
      cajeroId: vendedorActual ? vendedorActual.id : null,
      cajeroNombre: vendedorActual ? vendedorActual.nombre : "",
    };
    persistVentas([...ventas, venta]);
    const productosActualizados = productos.map((p) => {
      const item = cart.find((i) => i.productoId === p.id);
      return item ? { ...p, stock: p.stock - Number(item.cantidad) } : p;
    });
    persistProductos(productosActualizados);
    if (cotizacionOrigenId) {
      persistCotizaciones(cotizaciones.map((c) => (c.id === cotizacionOrigenId ? { ...c, estado: "facturada", ventaId: venta.id } : c)));
    }
    const detalle = cart
      .map((i) => {
        const antes = productos.find((p) => p.id === i.productoId)?.stock ?? "?";
        const despues = productosActualizados.find((p) => p.id === i.productoId)?.stock ?? "?";
        return `${i.nombre}: ${antes}→${despues}`;
      })
      .join(" · ");
    notify(`Factura ${venta.numero} generada por ${formatCOP(total)}` + (venta.cambio != null ? `. Cambio: ${formatCOP(venta.cambio)}` : "") + `. Stock: ${detalle}`);
    setUltimaFactura(venta);
    setPreguntaImprimir(venta);
    limpiar();
    enfocarBuscador();
  }

  return (
    <div>
      <PageHeader title="Caja" subtitle="Aprueba los pedidos enviados desde el punto de ventas y cobra" />

      <CajaTurno cajas={cajas} persistCajas={persistCajas} ventas={ventas} recibos={recibos} egresos={egresos} devoluciones={devoluciones} empresa={empresa} vendedorActual={vendedorActual} notify={notify} />

      {ultimaFactura && (
        <div className="srtf-card srtf-lastinvoice">
          <div>
            <div className="srtf-row-title">Última factura generada: {ultimaFactura.numero}</div>
            <div className="srtf-row-sub">{ultimaFactura.clienteNombre} · {formatCOP(ultimaFactura.total)}</div>
          </div>
          <button className="srtf-btn-secondary" onClick={() => setVerUltimaFactura(true)}>👁 Ver / Imprimir</button>
        </div>
      )}
      {verUltimaFactura && ultimaFactura && (
        <FacturaVista venta={ultimaFactura} empresa={empresa} plantilla={plantilla} notify={notify} onClose={() => { setVerUltimaFactura(false); enfocarBuscador(); }} />
      )}

      <div className="srtf-card">
        <h3>Pedidos esperando cobro ({pendientes.length})</h3>
        {pendientes.length === 0 && <p className="srtf-empty">No hay pedidos pendientes en este momento.</p>}
        {pendientes.map((c) => (
          <div key={c.id} className="srtf-row">
            <div>
              <div className="srtf-row-title">{c.numero} · {c.clienteNombre}</div>
              <div className="srtf-row-sub">{c.hora} · {c.items.length} producto(s){c.notas ? ` · ${c.notas}` : ""}</div>
            </div>
            <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
              <div className="srtf-row-value">{formatCOP(c.total)}</div>
              <button className="srtf-btn-secondary" onClick={() => cargarPedido(c)}>Cargar</button>
              <button className="srtf-icon-btn" onClick={() => anularPedido(c)} title="Anular pedido">✕</button>
            </div>
          </div>
        ))}
      </div>

      <div className="srtf-pos-layout">
        <div className="srtf-card">
          {cotizacionOrigenId && (
            <div className="srtf-hint" style={{ marginBottom: 10 }}>
              Cobrando pedido cargado desde vendedor. <button className="srtf-linklike" onClick={limpiar}>Empezar venta directa en su lugar</button>
            </div>
          )}
          <div className="srtf-searchwrap">
            <input
              ref={buscadorRef}
              className="srtf-input"
              placeholder="Buscar, o escanea el código de barras…"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              onKeyDown={handleSearchKeyDown}
            />
          </div>
          {matches.length > 0 && (
            <>
              <p className="srtf-row-sub" style={{ margin: "0 0 6px" }}>
                {matches.length} resultado{matches.length === 1 ? "" : "s"}
                {matches.length > LIMITE_SUGERENCIAS ? ` · mostrando los primeros ${LIMITE_SUGERENCIAS}, sigue escribiendo para afinar` : ""}
              </p>
              <div className="srtf-suggest">
                {matchesVisibles.map((p) => (
                  <button key={p.id} className="srtf-suggest-item" onClick={() => addToCart(p)}>
                    <div className="srtf-suggest-main">
                      <ProductThumb url={p.imagenUrl} nombre={p.nombre} size={32} />
                      <div>
                        <div className="srtf-row-title">{p.nombre}</div>
                        <div className="srtf-row-sub">{p.codigo} · Stock: {p.stock} {p.unidad}</div>
                      </div>
                    </div>
                    <div className="srtf-row-value">{formatCOP(p.precio)}</div>
                  </button>
                ))}
              </div>
            </>
          )}

          <table className="srtf-table">
            <thead><tr><th></th><th>Producto</th><th>Cant.</th><th>Precio</th><th>Subtotal</th><th></th></tr></thead>
            <tbody>
              {cart.map((i) => (
                <tr key={i.productoId} className={insuficientesIds.has(i.productoId) ? "srtf-row-warn" : ""}>
                  <td><ProductThumb url={i.imagenUrl} nombre={i.nombre} size={32} /></td>
                  <td>{i.nombre}<div className="srtf-row-sub">{i.codigo}</div></td>
                  <td>
                    <input type="number" min="0.001" step="any" className="srtf-input-qty" value={i.cantidad} onChange={(e) => changeQty(i.productoId, e.target.value)} onBlur={() => blurQty(i.productoId)} />
                    {insuficientesIds.has(i.productoId) && (
                      <div className="srtf-cell-warn" style={{ fontSize: 11 }}>
                        Disp.: {itemsInsuficientes.find((x) => x.productoId === i.productoId)?.disponible}
                      </div>
                    )}
                  </td>
                  <td>
                    {config.permitirCambiarPrecio ? (() => {
                      const prod = productos.find((p) => p.id === i.productoId);
                      const lista = prod ? Number(prod.precio) || 0 : null;
                      const costo = prod ? Number(prod.costo) || 0 : 0;
                      const p = Number(i.precio) || 0;
                      return (
                        <div>
                          <input type="number" min="0" step="any" className="srtf-input-qty" style={{ width: 96 }} value={i.precio} onChange={(e) => changePrecio(i.productoId, e.target.value)} onBlur={() => blurPrecio(i.productoId)} aria-label={"Precio de " + i.nombre} />
                          {lista != null && p !== lista && <div className="srtf-row-sub">Lista: {formatCOP(lista)}</div>}
                          {costo > 0 && p < costo && <div className="srtf-cell-warn" style={{ fontSize: 11 }}>Bajo el costo ({formatCOP(costo)})</div>}
                        </div>
                      );
                    })() : formatCOP(i.precio)}
                  </td>
                  <td>{formatCOP((Number(i.precio) || 0) * (Number(i.cantidad) || 0))}</td>
                  <td><button className="srtf-icon-btn" onClick={() => removeItem(i.productoId)}>✕</button></td>
                </tr>
              ))}
              {cart.length === 0 && <tr><td colSpan={6} className="srtf-empty">Carga un pedido de arriba o busca un producto para una venta directa.</td></tr>}
            </tbody>
          </table>
        </div>

        <div className="srtf-card srtf-pos-summary">
          <h3>Cobro</h3>

          <div className="srtf-togglerow" style={{ marginBottom: 14, paddingBottom: 12, borderBottom: "1px solid #EEF1F2" }}>
            <div>
              <div className="srtf-row-title">Preguntar con cuánto paga</div>
              <div className="srtf-row-sub">Calcula el cambio antes de facturar (solo en efectivo)</div>
            </div>
            <label className="srtf-switch">
              <input
                type="checkbox"
                checked={config.solicitarValorRecibido !== false}
                onChange={(e) => persistConfig({ ...config, solicitarValorRecibido: e.target.checked })}
              />
              <span className="srtf-switch-track"><span className="srtf-switch-thumb"></span></span>
            </label>
          </div>

          <div className="srtf-togglerow" style={{ marginBottom: 14, paddingBottom: 12, borderBottom: "1px solid #EEF1F2" }}>
            <div>
              <div className="srtf-row-title">Permitir modificar el precio</div>
              <div className="srtf-row-sub">Edita el precio de cada producto antes de facturar (no cambia el precio de lista)</div>
            </div>
            <label className="srtf-switch">
              <input type="checkbox" checked={!!config.permitirCambiarPrecio} onChange={(e) => persistConfig({ ...config, permitirCambiarPrecio: e.target.checked })} />
              <span className="srtf-switch-track"><span className="srtf-switch-thumb"></span></span>
            </label>
          </div>

          <label className="srtf-label">Cliente</label>
          <select className="srtf-input" value={clienteId} onChange={(e) => setClienteId(e.target.value)}>
            {clientes.map((c) => <option key={c.id} value={c.id}>{c.nombre}</option>)}
          </select>

          <label className="srtf-label">Método de pago</label>
          <select className="srtf-input" value={metodoPago} onChange={(e) => setMetodoPago(e.target.value)}>
            <option value="efectivo">Efectivo</option>
            <option value="transferencia">Transferencia</option>
            <option value="credito">Crédito (cartera)</option>
          </select>

          <label className="srtf-label">Descuento (COP)</label>
          <input className="srtf-input" type="number" min="0" value={descuento} onChange={(e) => setDescuento(e.target.value)} />

          <div className="srtf-summary-line"><span>Subtotal</span><span>{formatCOP(subtotal)}</span></div>
          <div className="srtf-summary-line"><span>Descuento</span><span>-{formatCOP(descuento)}</span></div>
          <div className="srtf-summary-total"><span>Total</span><span>{formatCOP(total)}</span></div>

          {itemsInsuficientes.length > 0 && (
            <p className="srtf-hint" style={{ color: "#C0432F" }}>
              No se puede cobrar: {itemsInsuficientes.map((i) => `${i.nombre} (pediste ${i.cantidad}, hay ${i.disponible})`).join(", ")}.
              Ajusta la cantidad, quita el producto, o activa "Permitir facturar sin existencia" en Inventario.
            </p>
          )}
          <div className="srtf-cobro-acciones">
            <button className="srtf-btn-secondary" onClick={() => setVerResumen(true)} disabled={cart.length === 0}>🖨 Imprimir resumen</button>
            <button className="srtf-btn-primary" onClick={iniciarCobro} disabled={itemsInsuficientes.length > 0}>Cobrar y facturar</button>
          </div>
        </div>
      </div>

      {mostrarValorRecibido && (
        <div className="srtf-modal-backdrop">
          <div className="srtf-modal">
            <h3>¿Con cuánto paga el cliente?</h3>
            <p className="srtf-hint" style={{ marginTop: -4 }}>Total a cobrar: <strong>{formatCOP(total)}</strong></p>

            <div className="srtf-quickpay">
              {sugerirValoresPago(total).map((v) => (
                <button
                  key={v}
                  className={"srtf-quickpay-btn" + (Number(valorRecibido) === v ? " active" : "")}
                  onClick={() => setValorRecibido(String(v))}
                >
                  {formatCOP(v)}
                </button>
              ))}
            </div>

            <label className="srtf-label">O escribe el valor exacto recibido</label>
            <input
              className="srtf-input"
              type="number"
              min="0"
              value={valorRecibido}
              onChange={(e) => setValorRecibido(e.target.value)}
              autoFocus
            />

            <div className="srtf-summary-line"><span>Total</span><span>{formatCOP(total)}</span></div>
            <div className="srtf-summary-line"><span>Recibe</span><span>{formatCOP(valorRecibido || 0)}</span></div>
            {Number(valorRecibido || 0) >= total ? (
              <div className="srtf-summary-total"><span>Cambio a devolver</span><span>{formatCOP(Number(valorRecibido || 0) - total)}</span></div>
            ) : (
              <div className="srtf-summary-total"><span>Falta</span><span className="srtf-cell-warn">{formatCOP(total - Number(valorRecibido || 0))}</span></div>
            )}

            <div className="srtf-modal-actions">
              <button className="srtf-btn-secondary" onClick={() => setMostrarValorRecibido(false)}>Cancelar</button>
              <button
                className="srtf-btn-primary"
                disabled={Number(valorRecibido || 0) < total}
                onClick={() => { finalizarVenta(Number(valorRecibido)); setMostrarValorRecibido(false); }}
              >
                Confirmar cobro
              </button>
            </div>
          </div>
        </div>
      )}

      {verResumen && (
        <FacturaVista
          venta={{
            numero: "Pendiente de generar",
            fecha: todayISO(),
            hora: new Date().toTimeString().slice(0, 5),
            clienteNombre: clientes.find((c) => c.id === clienteId)?.nombre || "Cliente Mostrador",
            metodoPago,
            items: cart.map((i) => ({ nombre: i.nombre, codigo: i.codigo, cantidad: Number(i.cantidad) || 0, precio: i.precio })),
            subtotal,
            descuento: Number(descuento || 0),
            total,
          }}
          empresa={empresa}
          plantilla={plantilla}
          titulo="RESUMEN DE COBRO (aún no facturado)"
          notify={notify}
          onClose={() => setVerResumen(false)}
        />
      )}

      {preguntaImprimir && (
        <div className="srtf-modal-backdrop">
          <div className="srtf-modal srtf-noprint">
            <h3>Factura {preguntaImprimir.numero} generada</h3>
            <p className="srtf-hint" style={{ marginTop: -4 }}>Total cobrado: {formatCOP(preguntaImprimir.total)}. ¿Deseas imprimirla ahora?</p>
            <div className="srtf-modal-actions">
              <button className="srtf-btn-secondary" onClick={() => { setPreguntaImprimir(null); enfocarBuscador(); }}>No, gracias</button>
              <button className="srtf-btn-primary" onClick={() => { setVerUltimaFactura(true); setPreguntaImprimir(null); }}>Sí, imprimir</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

/* =========================== FACTURAS DE VENTA =========================== */
function FacturasVenta({ ventas, persistVentas, productos, persistProductos, clientes, persistClientes, cotizaciones, persistCotizaciones, empresa, plantilla, usuarios, vendedorActual, config, siguienteNumero, notify, pedidoFacturar, setPedidoFacturar }) {
  const [creando, setCreando] = useState(!!pedidoFacturar);
  const [editandoFactura, setEditandoFactura] = useState(null);
  const [verCarta, setVerCarta] = useState(null);
  const [search, setSearch] = useState("");
  const [viewing, setViewing] = useState(null);
  const [editing, setEditing] = useState(null);
  const [confirmDeleteId, setConfirmDeleteId] = useState(null);
  const [page, setPage] = useState(1);
  const perPage = 20;

  const filtered = useMemo(() => {
    const s = search.toLowerCase();
    return [...ventas]
      .filter((v) => !s || v.numero.toLowerCase().includes(s) || v.clienteNombre.toLowerCase().includes(s))
      .sort((a, b) => (a.fecha + a.hora < b.fecha + b.hora ? 1 : -1));
  }, [ventas, search]);

  const totalPages = Math.max(1, Math.ceil(filtered.length / perPage));
  const pageItems = filtered.slice((page - 1) * perPage, page * perPage);

  function eliminarFactura(v) {
    if (!v.importado) persistProductos(productos.map((p) => {
      const item = v.items.find((i) => i.productoId === p.id);
      return item ? { ...p, stock: p.stock + item.cantidad } : p;
    }));
    persistVentas(ventas.filter((x) => x.id !== v.id));
    if (v.pedidoId) devolverPedidoAPendiente(v.pedidoId);
    if (v.cotizacionId) {
      persistCotizaciones(cotizaciones.map((c) => (c.id === v.cotizacionId ? { ...c, estado: "pendiente", ventaId: null } : c)));
    }
    notify(v.importado ? `Factura ${v.numero} eliminada (importada: no mueve inventario)` : `Factura ${v.numero} eliminada y stock repuesto`);
    setConfirmDeleteId(null);
  }

  function guardarEdicion(ventaEditada) {
    const original = ventas.find((v) => v.id === ventaEditada.id);
    if (original && original.importado) {
      persistVentas(ventas.map((v) => (v.id === ventaEditada.id ? ventaEditada : v)));
      notify(`Factura ${ventaEditada.numero} actualizada (importada: no mueve inventario)`);
      setEditing(null);
      return;
    }
    const oldMap = new Map(original.items.map((i) => [i.productoId, i.cantidad]));
    const newMap = new Map(ventaEditada.items.map((i) => [i.productoId, i.cantidad]));
    const ids = new Set([...oldMap.keys(), ...newMap.keys()]);
    persistProductos(productos.map((p) => {
      if (!ids.has(p.id)) return p;
      const oldQty = oldMap.get(p.id) || 0;
      const newQty = newMap.get(p.id) || 0;
      return { ...p, stock: p.stock - (newQty - oldQty) };
    }));
    persistVentas(ventas.map((v) => (v.id === ventaEditada.id ? ventaEditada : v)));
    notify(`Factura ${ventaEditada.numero} actualizada`);
    setEditing(null);
  }

  function emitirFactura(v) {
    const numero = siguienteNumero("facturas");
    const nueva = { ...v, numero };
    persistVentas([...ventas, nueva]);
    persistProductos(productos.map((p) => {
      const q = nueva.items.filter((i) => i.productoId === p.id).reduce((s, i) => s + Number(i.cantidad), 0);
      return q ? { ...p, stock: p.stock - q } : p;
    }));
    notify(`Factura ${numero} emitida por ${formatCOP(nueva.total)}`);
    if (pedidoFacturar) {
      marcarPedido(pedidoFacturar.id, { estado: "facturado", numero, fecha: nueva.fecha });
      setPedidoFacturar(null);
    }
    setCreando(false);
    setVerCarta(nueva);
  }

  function guardarEdicionFactura(v) {
    guardarEdicion(v);
    setEditandoFactura(null);
    setVerCarta(v);
  }

  if (creando) {
    return <NuevaFacturaVenta productos={productos} clientes={clientes} persistClientes={persistClientes} usuarios={usuarios || []} vendedorActual={vendedorActual} empresa={empresa} config={config || {}} pedido={pedidoFacturar} onCancel={() => { setCreando(false); if (setPedidoFacturar) setPedidoFacturar(null); }} onSave={emitirFactura} notify={notify} />;
  }
  if (editandoFactura) {
    return <NuevaFacturaVenta venta={editandoFactura} productos={productos} clientes={clientes} persistClientes={persistClientes} usuarios={usuarios || []} vendedorActual={vendedorActual} empresa={empresa} config={config || {}} onCancel={() => setEditandoFactura(null)} onSave={guardarEdicionFactura} notify={notify} />;
  }

  return (
    <div>
      <PageHeader title="Facturas de venta" subtitle={`${ventas.length} facturas registradas · historial completo`}
        action={<button className="srtf-btn-primary" onClick={() => setCreando(true)}>+ Nueva factura de venta</button>} />

      <div className="srtf-card">
        <input className="srtf-input" placeholder="Buscar por número o cliente…" value={search} onChange={(e) => { setSearch(e.target.value); setPage(1); }} />

        <table className="srtf-table">
          <thead><tr><th>No.</th><th>Cliente</th><th>Fecha</th><th>Pago</th><th>Total</th><th></th></tr></thead>
          <tbody>
            {pageItems.map((v) => (
              <tr key={v.id}>
                <td>{v.numero}<div className="srtf-row-sub">{v.formato === "factura" ? "Factura · " : ""}{v.items.length} producto(s){v.vencimiento ? ` · vence ${fmtDate(v.vencimiento)}` : ""}</div></td>
                <td>{v.clienteNombre}</td>
                <td>{fmtDate(v.fecha)} {v.hora}</td>
                <td><span className="srtf-badge off">{labelPago(v.metodoPago)}</span></td>
                <td>{formatCOP(v.total)}</td>
                <td>
                  {confirmDeleteId === v.id ? (
                    <span style={{ display: "flex", gap: 6 }}>
                      <button className="srtf-btn-secondary" onClick={() => setConfirmDeleteId(null)}>No</button>
                      <button className="srtf-btn-primary" onClick={() => eliminarFactura(v)}>Sí, eliminar</button>
                    </span>
                  ) : (
                    <span style={{ display: "flex", gap: 6 }}>
                      <button className="srtf-icon-btn" title="Ver / imprimir" onClick={() => (v.formato === "factura" ? setVerCarta(v) : setViewing(v))}>👁</button>
                      <button className="srtf-icon-btn" title="Editar" onClick={() => (v.formato === "factura" ? setEditandoFactura(v) : setEditing(v))}>✎</button>
                      <button className="srtf-icon-btn" title="Eliminar" onClick={() => setConfirmDeleteId(v.id)}>✕</button>
                    </span>
                  )}
                </td>
              </tr>
            ))}
            {pageItems.length === 0 && <tr><td colSpan={6} className="srtf-empty">No hay facturas para este filtro.</td></tr>}
          </tbody>
        </table>

        <div className="srtf-pagination">
          <button className="srtf-btn-secondary" disabled={page <= 1} onClick={() => setPage((p) => p - 1)}>Anterior</button>
          <span>Página {page} de {totalPages}</span>
          <button className="srtf-btn-secondary" disabled={page >= totalPages} onClick={() => setPage((p) => p + 1)}>Siguiente</button>
        </div>
      </div>

      {verCarta && <FacturaCartaVista venta={verCarta} empresa={empresa} plantilla={plantilla} clientes={clientes} notify={notify} onClose={() => setVerCarta(null)} />}
      {viewing && <FacturaVista venta={viewing} empresa={empresa} plantilla={plantilla} notify={notify} onClose={() => setViewing(null)} />}

      {editing && (
        <FacturaVentaForm
          venta={editing}
          productos={productos}
          clientes={clientes}
          onCancel={() => setEditing(null)}
          onSave={guardarEdicion}
        />
      )}
    </div>
  );
}

/* =================== NUEVA FACTURA DE VENTA (formato factura, tamaño carta) =================== */

const IVA_TARIFAS = [0, 5, 19];
const PLAZOS_CREDITO = [8, 15, 30, 45, 60, 90];

// ---- Condiciones comerciales por cliente y listas de precios ----
// Cliente: formaPago ("contado" | "credito"), plazoDias, listaPreciosId ("" = precio base), vigente (false = ya no compra).
// Listas: config.listasPrecios = [{ id, nombre }] (máximo 2). El precio de cada lista vive en cada producto: producto.precios[idLista].
const LISTAS_MAX = 2;
const listasDePrecios = (config) => (config && Array.isArray(config.listasPrecios) ? config.listasPrecios : []);
const clienteVigente = (c) => !c || c.vigente !== false;
function precioParaCliente(prod, cliente) {
  const lid = cliente && cliente.listaPreciosId;
  if (lid && prod && prod.precios) { const v = Number(prod.precios[lid]); if (v > 0) return v; }
  return Number(prod && prod.precio) || 0;
}
function condicionesCliente(c, config) {
  if (!c) return "";
  const pago = c.formaPago === "credito" ? `Crédito ${c.plazoDias || 30} días` : "Contado";
  const l = listasDePrecios(config).find((x) => x.id === c.listaPreciosId);
  return pago + " · " + (l ? l.nombre : "Precio base");
}

function addDaysISO(iso, d) {
  const dt = new Date(iso + "T12:00:00");
  dt.setDate(dt.getDate() + Number(d || 0));
  return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, "0")}-${String(dt.getDate()).padStart(2, "0")}`;
}

function numeroALetras(valor) {
  const n = Math.round(Number(valor) || 0);
  if (n === 0) return "CERO PESOS M/CTE";
  const U = ["", "UN", "DOS", "TRES", "CUATRO", "CINCO", "SEIS", "SIETE", "OCHO", "NUEVE", "DIEZ", "ONCE", "DOCE", "TRECE", "CATORCE", "QUINCE", "DIECISÉIS", "DIECISIETE", "DIECIOCHO", "DIECINUEVE", "VEINTE", "VEINTIÚN", "VEINTIDÓS", "VEINTITRÉS", "VEINTICUATRO", "VEINTICINCO", "VEINTISÉIS", "VEINTISIETE", "VEINTIOCHO", "VEINTINUEVE"];
  const D = ["", "", "", "TREINTA", "CUARENTA", "CINCUENTA", "SESENTA", "SETENTA", "OCHENTA", "NOVENTA"];
  const C = ["", "CIENTO", "DOSCIENTOS", "TRESCIENTOS", "CUATROCIENTOS", "QUINIENTOS", "SEISCIENTOS", "SETECIENTOS", "OCHOCIENTOS", "NOVECIENTOS"];
  function menos1000(x) {
    if (x === 0) return "";
    if (x === 100) return "CIEN";
    const c = Math.floor(x / 100), r = x % 100;
    let s = c ? C[c] : "";
    if (r === 0) return s;
    if (r < 30) return (s ? s + " " : "") + U[r];
    const d = Math.floor(r / 10), u = r % 10;
    return (s ? s + " " : "") + D[d] + (u ? " Y " + U[u] : "");
  }
  function grupo(x) {
    // x < 1.000.000
    const miles = Math.floor(x / 1000), resto = x % 1000;
    let s = "";
    if (miles) s += miles === 1 ? "MIL" : menos1000(miles).replace(/\bUN$/, "UN") + " MIL";
    if (resto) s += (s ? " " : "") + menos1000(resto);
    return s;
  }
  const millones = Math.floor(n / 1000000), resto = n % 1000000;
  let s = "";
  if (millones) {
    const m = millones >= 1000000 ? null : millones;
    if (m == null) return "VALOR MUY ALTO";
    s += m === 1 ? "UN MILLÓN" : grupo(m) + " MILLONES";
  }
  if (resto) s += (s ? " " : "") + grupo(resto);
  const termina = millones && !resto ? " DE" : "";
  return `${s}${termina} PESOS M/CTE`;
}

function calcularTotalesFactura(items) {
  let bruto = 0, descuentos = 0, subtotal = 0;
  const porTarifa = {};
  for (const i of items) {
    const cant = Number(i.cantidad) || 0;
    const lista = Number(i.precioLista) || 0;
    const d = Math.min(100, Math.max(0, Number(i.descuentoPct) || 0));
    const b = cant * lista;
    const desc = Math.round((b * d) / 100);
    const base = Math.round(b - desc);
    bruto += Math.round(b); descuentos += desc; subtotal += base;
    const t = Number(i.ivaPct) || 0;
    if (!porTarifa[t]) porTarifa[t] = { base: 0, iva: 0 };
    porTarifa[t].base += base;
  }
  let iva = 0;
  for (const t of Object.keys(porTarifa)) {
    porTarifa[t].iva = Math.round((porTarifa[t].base * Number(t)) / 100);
    iva += porTarifa[t].iva;
  }
  return { bruto, descuentos, subtotal, iva, total: subtotal + iva, porTarifa };
}

function normBusq(x) {
  return String(x || "").toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "");
}

function fmtMoneda(v) {
  const n = Number(v) || 0;
  return "$" + n.toLocaleString("es-CO", { minimumFractionDigits: 0, maximumFractionDigits: 2 });
}

// Ventana para agregar o editar un producto de la factura: 1) buscar (lista desplegable con todo el inventario que coincide,
// flechas ↑ ↓ y Enter; carga 60 más al bajar) y 2) indicar cantidad, precio, descuento e IVA.
function ItemFacturaModal({ indice, inicial, existentes, disponible, precioDe, ivaDefault, onGuardar, onCerrar }) {
  const [paso, setPaso] = useState(inicial ? "detalle" : "buscar");
  const [texto, setTexto] = useState("");
  const [activo, setActivo] = useState(0);
  const [limite, setLimite] = useState(60);
  const [d, setD] = useState(inicial ? { ...inicial } : null);
  const [aviso, setAviso] = useState("");
  const q = useDeferredValue(texto);
  const listaRef = useRef(null);

  const resultados = useMemo(() => {
    const tok = normBusq(q).split(/\s+/).filter(Boolean);
    if (tok.length === 0) return indice;
    const f = indice.filter((e) => tok.every((t) => e.s.includes(t)));
    const q0 = tok.join(" ");
    const pri = (e) => (e.c.startsWith(q0) ? 0 : e.n.startsWith(q0) ? 1 : 2);
    return f.map((e) => [pri(e), e]).sort((a, b) => a[0] - b[0]).map((x) => x[1]);
  }, [q, indice]);

  useEffect(() => {
    if (paso !== "buscar" || !listaRef.current) return;
    const el = listaRef.current.querySelector('[data-activo="1"]');
    if (el && el.scrollIntoView) el.scrollIntoView({ block: "nearest" });
  }, [activo, paso]);

  useEffect(() => {
    function esc(e) { if (e.key === "Escape") onCerrar(); }
    window.addEventListener("keydown", esc);
    return () => window.removeEventListener("keydown", esc);
  }, [onCerrar]);

  function elegir(p) {
    const ex = existentes.find((i) => i.productoId === p.id);
    if (ex) { setD({ ...ex }); setAviso("Este producto ya está en la factura: ajusta la cantidad."); }
    else { setD({ lid: null, productoId: p.id, nombre: p.nombre, codigo: p.codigo || "", unidad: p.unidad || "", cantidad: 1, precioLista: precioDe ? precioDe(p) : Number(p.precio) || 0, descuentoPct: 0, ivaPct: ivaDefault, costo: Number(p.costo) || 0 }); setAviso(""); }
    setPaso("detalle");
  }
  function elegirLibre() {
    const t = texto.trim();
    if (!t) return;
    setD({ lid: null, productoId: "libre-" + uid(), nombre: t, codigo: "", unidad: "", cantidad: 1, precioLista: 0, descuentoPct: 0, ivaPct: ivaDefault, costo: 0 });
    setAviso(""); setPaso("detalle");
  }
  function onKeyBuscar(e) {
    const vis = Math.min(resultados.length, limite);
    if (e.key === "ArrowDown") { e.preventDefault(); setActivo((a) => Math.min(a + 1, Math.max(vis - 1, 0))); if (activo >= vis - 3 && limite < resultados.length) setLimite((l) => l + 60); }
    else if (e.key === "ArrowUp") { e.preventDefault(); setActivo((a) => Math.max(a - 1, 0)); }
    else if (e.key === "Enter") { e.preventDefault(); if (resultados[activo]) elegir(resultados[activo].p); else elegirLibre(); }
  }
  function onScroll(e) {
    const el = e.currentTarget;
    if (el.scrollTop + el.clientHeight >= el.scrollHeight - 60 && limite < resultados.length) setLimite((l) => l + 60);
  }

  const cant = d ? Number(d.cantidad) : 0;
  const base = d ? Math.round(cant * (Number(d.precioLista) || 0) * (1 - (Number(d.descuentoPct) || 0) / 100)) : 0;
  const iva = d ? Math.round((base * (Number(d.ivaPct) || 0)) / 100) : 0;
  const disp = d ? disponible(d.productoId) : null;
  const libre = d && String(d.productoId).startsWith("libre-");
  const valido = d && String(d.nombre).trim() && cant > 0 && Number(d.precioLista) >= 0 && Number(d.descuentoPct) >= 0 && Number(d.descuentoPct) <= 100;
  function set(campo, v) { setD((x) => ({ ...x, [campo]: v })); }
  function guardar(seguir) {
    if (!valido) return;
    onGuardar({ ...d, nombre: String(d.nombre).trim(), cantidad: cant, precioLista: Number(d.precioLista) || 0, descuentoPct: Number(d.descuentoPct) || 0 }, seguir);
  }
  function enterDetalle(e) { if (e.key === "Enter") { e.preventDefault(); guardar(false); } }

  return (
    <div className="srtf-modal-backdrop" onMouseDown={(e) => { if (e.target === e.currentTarget) onCerrar(); }}>
      <div className="srtf-modal srtf-itemmodal">
        {paso === "buscar" ? (
          <>
            <h3>Agregar producto o servicio</h3>
            <input
              autoFocus
              className="srtf-input"
              placeholder="Escribe el nombre o el código…"
              value={texto}
              onChange={(e) => { setTexto(e.target.value); setActivo(0); setLimite(60); }}
              onKeyDown={onKeyBuscar}
              autoComplete="off"
            />
            <div className="srtf-itemlista" ref={listaRef} onScroll={onScroll}>
              <div className="srtf-combo-info">
                {resultados.length.toLocaleString("es-CO")} producto(s){texto.trim() ? ` con “${texto.trim()}”` : " en el inventario"} · usa ↑ ↓ y Enter
              </div>
              {resultados.slice(0, limite).map((e, idx) => {
                const p = e.p;
                return (
                  <div key={p.id} data-activo={idx === activo ? "1" : "0"} className={"srtf-combo-item" + (idx === activo ? " activo" : "")}
                    onMouseDown={(ev) => { ev.preventDefault(); elegir(p); }} onMouseEnter={() => setActivo(idx)}>
                    <span className="srtf-combo-cod">{p.codigo || "—"}</span>
                    <span className="srtf-combo-nom">{p.nombre}</span>
                    <span className="srtf-combo-meta">
                      <span style={{ color: p.stock <= 0 ? "#B3261E" : "#5F717C" }}>{p.stock <= 0 ? "Sin stock" : `Stock ${p.stock}`}</span> · {fmtMoneda(precioDe ? precioDe(p) : p.precio)}
                    </span>
                  </div>
                );
              })}
              {resultados.length === 0 && <div className="srtf-combo-info">No hay productos con esa búsqueda.</div>}
              {texto.trim() && (
                <div className="srtf-combo-item srtf-combo-libre" onMouseDown={(ev) => { ev.preventDefault(); elegirLibre(); }}>
                  ➕ Usar “{texto.trim()}” como ítem libre (servicio, flete… no mueve inventario)
                </div>
              )}
            </div>
            <div className="srtf-modal-actions"><button className="srtf-btn-secondary" onClick={onCerrar}>Cancelar</button></div>
          </>
        ) : (
          <>
            <h3>{d.lid ? "Editar producto" : "Agregar producto"}</h3>
            {libre ? (
              <div className="srtf-formgrid">
                <div style={{ gridColumn: "1 / -1" }}><label className="srtf-label">Descripción</label><input className="srtf-input" value={d.nombre} onChange={(e) => set("nombre", e.target.value)} /></div>
                <div style={{ gridColumn: "1 / -1" }}><label className="srtf-label">Código (opcional)</label><input className="srtf-input" value={d.codigo} onChange={(e) => set("codigo", e.target.value)} /></div>
              </div>
            ) : (
              <div style={{ marginBottom: 12 }}>
                <div className="srtf-item-nom">{d.nombre}</div>
                <div className="srtf-item-sub">{d.codigo}</div>
              </div>
            )}
            {aviso && <p className="srtf-hint" style={{ color: "#B26B00" }}>{aviso}</p>}
            <div className="srtf-formgrid" onKeyDown={enterDetalle}>
              <div><label className="srtf-label">Cantidad</label><input autoFocus onFocus={(e) => e.target.select()} type="number" min="0" step="any" className="srtf-input" value={d.cantidad} onChange={(e) => set("cantidad", e.target.value)} /></div>
              <div><label className="srtf-label">Precio unitario</label><input onFocus={(e) => e.target.select()} type="number" min="0" step="any" className="srtf-input" value={d.precioLista} onChange={(e) => set("precioLista", e.target.value)} /></div>
              <div><label className="srtf-label">Descuento %</label><input onFocus={(e) => e.target.select()} type="number" min="0" max="100" step="any" className="srtf-input" value={d.descuentoPct} onChange={(e) => set("descuentoPct", e.target.value)} /></div>
              <div><label className="srtf-label">IVA</label>
                <select className="srtf-input" value={d.ivaPct} onChange={(e) => set("ivaPct", Number(e.target.value))}>
                  {IVA_TARIFAS.map((x) => <option key={x} value={x}>{x}%</option>)}
                </select>
              </div>
            </div>
            {disp != null && <div className="srtf-row-sub" style={{ color: cant > disp ? "#B3261E" : undefined }}>Disponible en inventario: {disp}{cant > disp ? " · la cantidad supera el stock" : ""}</div>}
            <div className="srtf-tirilla-row" style={{ marginTop: 10 }}><span>Valor (sin IVA)</span><span>{fmtMoneda(base)}</span></div>
            {iva > 0 && <div className="srtf-tirilla-row"><span>IVA {d.ivaPct}%</span><span>{fmtMoneda(iva)}</span></div>}
            <div className="srtf-modal-actions" style={{ flexWrap: "wrap" }}>
              {!d.lid && <button className="srtf-btn-secondary" onClick={() => { setPaso("buscar"); setAviso(""); }}>← Cambiar</button>}
              <button className="srtf-btn-secondary" onClick={onCerrar}>Cancelar</button>
              {!d.lid && <button className="srtf-btn-secondary" disabled={!valido} onClick={() => guardar(true)}>Agregar y seguir</button>}
              <button className="srtf-btn-primary" disabled={!valido} onClick={() => guardar(false)}>{d.lid ? "Guardar" : "Agregar"}</button>
            </div>
          </>
        )}
      </div>
    </div>
  );
}

function MetasVendedores({ ventas, notify }) {
  const [filas, setFilas] = useState(null);
  const [metas, setMetas] = useState({});
  const [guardando, setGuardando] = useState("");
  const ym = todayISO().slice(0, 7);
  useEffect(() => {
    (async () => {
      try {
        const pedidos = await cargarPedidosVendedores();
        const m = await loadKey(KEY_METAS, {});
        const mapa = new Map();
        for (const p of pedidos) if (p.vendedorId) mapa.set(p.vendedorId, p.vendedorNombre || "");
        const perf = window.storage.vendedores ? await window.storage.vendedores() : [];
        for (const v of perf) mapa.set(v.user_id, v.nombre || mapa.get(v.user_id) || "");
        setMetas(Object.fromEntries([...mapa.keys()].map((u) => [u, m[u] != null ? String(m[u]) : ""])));
        setFilas([...mapa.entries()].map(([uid, nombre]) => {
          const rep = armarReporteVendedor({ uid, nombre, ventas, pedidos, meta: m[uid] });
          return { uid, nombre, mes: ventasDelMes(rep.dias, ym), hoy: (rep.dias[todayISO()] || { t: 0 }).t };
        }));
      } catch (e) { setFilas([]); }
    })();
  }, []);
  async function guardar(uid) {
    setGuardando(uid);
    const todas = await loadKey(KEY_METAS, {});
    todas[uid] = Number(String(metas[uid]).replace(/[^0-9.]/g, "")) || 0;
    const ok = await saveKey(KEY_METAS, todas);
    if (ok) { await publicarReportesVendedores(ventas, true); notify("Meta guardada. El vendedor la verá en su reporte"); }
    else notify("No se pudo guardar la meta", "error");
    setGuardando("");
  }
  return (
    <div>
      {!filas && <p className="srtf-hint">Cargando vendedores…</p>}
      {filas && filas.length === 0 && <p className="srtf-hint">Aún no hay vendedores registrados. Cuando crees uno en Supabase (tabla perfiles) aparecerá aquí.</p>}
      {filas && filas.map((f) => {
        const meta = Number(String(metas[f.uid] || "").replace(/[^0-9.]/g, "")) || 0;
        const pct = meta ? Math.round((f.mes / meta) * 100) : null;
        return (
          <div key={f.uid} className="srtf-item" style={{ gridTemplateColumns: "1fr auto" }}>
            <div>
              <div className="srtf-item-nom">{f.nombre || "Vendedor"}</div>
              <div className="srtf-item-sub">Vendido este mes (antes de IVA): <strong>{formatCOP(f.mes)}</strong> · hoy {formatCOP(f.hoy)}</div>
              <div className="srtf-progreso" style={{ maxWidth: 360 }}><div style={{ width: Math.min(100, pct || 0) + "%", background: pct >= 100 ? "#1B9E4B" : "#2563EB" }} /></div>
              <div className="srtf-item-sub" style={{ marginTop: 4 }}>{pct == null ? "Sin meta definida" : `${pct}% de la meta`}</div>
            </div>
            <div style={{ textAlign: "right" }}>
              <label className="srtf-label">Meta mensual ($, antes de IVA)</label>
              <input className="srtf-input" style={{ width: 160, marginBottom: 6 }} inputMode="numeric" placeholder="Ej.: 20000000" value={metas[f.uid] || ""} onChange={(e) => setMetas({ ...metas, [f.uid]: e.target.value })} />
              <div><button className="srtf-btn-primary" disabled={guardando === f.uid} onClick={() => guardar(f.uid)}>{guardando === f.uid ? "Guardando…" : "Guardar meta"}</button></div>
            </div>
          </div>
        );
      })}
    </div>
  );
}

function PedidosVendedores({ productos, clientes, persistClientes, ventas, setPedidoFacturar, irA, notify }) {
  const [lista, setLista] = useState(null);
  const [error, setError] = useState("");
  const [filtro, setFiltro] = useState("pendiente");
  const [abierto, setAbierto] = useState(null);
  const [cargando, setCargando] = useState(false);

  async function cargar() {
    setCargando(true); setError("");
    try {
      let l = await cargarPedidosVendedores();
      // Un pedido figura como facturado pero su factura ya no existe (se eliminó): vuelve a pendientes.
      const huerfanos = l.filter((p) => p.estado === "facturado" && !(ventas || []).some((v) => v.pedidoId === p.id));
      if (huerfanos.length) {
        for (const p of huerfanos) await devolverPedidoAPendiente(p.id);
        l = await cargarPedidosVendedores();
        notify(`${huerfanos.length} pedido(s) cuya factura se eliminó volvieron a Pendientes`);
      }
      setLista(l);
    }
    catch (e) { setError(String((e && e.message) || e)); }
    setCargando(false);
  }
  useEffect(() => { cargar(); }, []);

  const EN_BODEGA = ["porSeparar", "enSeparacion"];
  const total = (p) => (p.items || []).reduce((s, i) => s + Math.round(Number(i.cantidad) * Number(i.precio)), 0);
  const cuenta = (f) => (lista || []).filter(f).length;
  const grupos = {
    pendiente: (p) => p.estado === "pendiente" || EN_BODEGA.includes(p.estado),
    preparado: (p) => p.estado === "despachado",
    facturado: (p) => p.estado === "facturado",
    rechazado: (p) => p.estado === "rechazado",
    todos: () => true,
    metas: () => false,
  };
  const visibles = (lista || []).filter(grupos[filtro]);

  // Líneas realmente separadas por bodega (solo lo que hay disponible).
  function lineasPreparadas(p) {
    const pk = p.picking && p.picking.items ? p.picking.items : {};
    return (p.items || []).map((i) => {
      const r = pk[i.productoId];
      if (!r) return { ...i, solicitado: i.cantidad, separado: i.cantidad, estadoPick: "completo", obs: "" };
      return { ...i, solicitado: i.cantidad, separado: r.estado === "eliminado" ? 0 : Number(r.separado) || 0, estadoPick: r.estado, obs: r.obs || "" };
    });
  }

  function prepararCliente(p) {
    let clienteId = p.clienteId || "";
    if (!clienteId && p.clienteNuevo && p.clienteNuevo.nombre) {
      const n = p.clienteNuevo;
      const existente = n.nit ? clientes.find((c) => (c.nit || "").trim() === n.nit.trim()) : null;
      if (existente) clienteId = existente.id;
      else {
        const c = { id: uid(), nombre: n.nombre.trim(), nit: (n.nit || "").trim(), telefono: (n.telefono || "").trim(), direccion: (n.direccion || "").trim(), correo: "" };
        persistClientes([...clientes, c]);
        clienteId = c.id;
        notify(`Cliente nuevo "${c.nombre}" creado desde el pedido`);
      }
    }
    return clienteId;
  }
  function facturar(p) {
    setPedidoFacturar({ ...p, clienteId: prepararCliente(p) });
    irA("facturas");
  }
  function facturarPreparado(p) {
    const lineas = lineasPreparadas(p).filter((l) => l.separado > 0);
    if (lineas.length === 0) { notify("Bodega no separó ningún producto de este pedido: no hay nada que facturar.", "error"); return; }
    const faltantes = lineasPreparadas(p).filter((l) => l.separado < l.solicitado)
      .map((l) => `${l.nombre}: pedido ${l.solicitado}, despachado ${l.separado}${l.obs ? " (" + l.obs + ")" : ""}`);
    const notas = [p.notas, faltantes.length ? "Faltantes: " + faltantes.join("; ") : ""].filter(Boolean).join(" · ");
    setPedidoFacturar({ ...p, items: lineas.map((l) => ({ productoId: l.productoId, nombre: l.nombre, codigo: l.codigo, unidad: l.unidad, cantidad: l.separado, precio: l.precio })), notas, clienteId: prepararCliente(p) });
    irA("facturas");
  }
  async function preparar(p) {
    const ok = await marcarPedido(p.id, { estado: "porSeparar", enviadoBodega: new Date().toISOString() });
    if (!ok) { notify("No se pudo enviar a bodega", "error"); return; }
    notify(`Pedido ${p.numero} enviado a bodega`);
    irA("logistica");
  }
  async function rechazar(p) {
    if (!window.confirm(`¿Rechazar el pedido ${p.numero}? No se factura y el vendedor lo verá como rechazado.`)) return;
    const ok = await marcarPedido(p.id, { estado: "rechazado", fecha: todayISO() });
    notify(ok ? "Pedido rechazado" : "No se pudo guardar el estado", ok ? "ok" : "error");
    cargar();
  }

  const pestanas = [["pendiente", "Pendientes", cuenta(grupos.pendiente)], ["preparado", "Preparados", cuenta(grupos.preparado)], ["facturado", "Facturados", null], ["rechazado", "Rechazados", null], ["todos", "Todos", null], ["metas", "Metas y desempeño", null]];

  return (
    <div>
      <PageHeader title="Pedidos de vendedores" subtitle={lista ? `${cuenta((p) => p.estado === "pendiente")} por revisar · ${cuenta((p) => EN_BODEGA.includes(p.estado))} en bodega · ${cuenta((p) => p.estado === "despachado")} listos para facturar` : "Cargando…"}
        action={<button className="srtf-btn-secondary" onClick={cargar} disabled={cargando}>{cargando ? "Actualizando…" : "↻ Actualizar"}</button>} />
      <div className="srtf-card">
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 12 }}>
          {pestanas.map(([k, l, n]) => (
            <button key={k} className={filtro === k ? "srtf-btn-primary" : "srtf-btn-secondary"} onClick={() => setFiltro(k)}>{l}{n ? ` (${n})` : ""}</button>
          ))}
        </div>
        {filtro === "metas" && <MetasVendedores ventas={ventas || []} notify={notify} />}
        {error && <p className="srtf-hint" style={{ color: "#B3261E" }}>{error}. Si es la primera vez, ejecuta el archivo 02_vendedores.sql en Supabase.</p>}
        {filtro !== "metas" && lista && visibles.length === 0 && <p className="srtf-hint">No hay pedidos en esta lista.</p>}
        {filtro !== "metas" && visibles.map((p) => {
          const lineas = p.estado === "despachado" || p.estado === "facturado" ? lineasPreparadas(p) : null;
          const totalPrep = lineas ? lineas.reduce((s, l) => s + Math.round(l.separado * l.precio), 0) : null;
          return (
            <div key={p.id} className="srtf-item" style={{ gridTemplateColumns: "1fr auto" }}>
              <div className="srtf-item-main" onClick={() => setAbierto(abierto === p.id ? null : p.id)} style={{ cursor: "pointer" }}>
                <div className="srtf-item-nom">{p.numero} · {p.clienteNombre || (p.clienteNuevo && p.clienteNuevo.nombre) || "Sin cliente"}{!p.clienteId && p.clienteNuevo ? " (cliente nuevo)" : ""}</div>
                <div className="srtf-item-sub">{p.fecha} {p.hora} · {p.vendedorNombre || "Vendedor"} · {(p.items || []).length} producto(s)</div>
                <div style={{ marginTop: 6, fontSize: 13 }}>
                  <Semaforo estado={p.estado} />{p.facturaNumero ? ` · ${p.facturaNumero}` : ""}
                  {EN_BODEGA.includes(p.estado) && p.enviadoBodega ? <span className="srtf-item-sub"> · enviado {haceCuanto(p.enviadoBodega)}</span> : null}
                  {p.estado === "despachado" && p.picking ? <span className="srtf-item-sub"> · {p.picking.bultos || 0} bulto(s) · {p.picking.responsable || ""}</span> : null}
                </div>
                {abierto === p.id && (
                  <div style={{ marginTop: 8, fontSize: 13.5 }}>
                    {lineas ? lineas.map((l, k) => (
                      <div key={k} style={{ opacity: l.estadoPick === "eliminado" ? 0.55 : 1, textDecoration: l.estadoPick === "eliminado" ? "line-through" : "none" }}>
                        {l.separado} / {l.solicitado} × {l.nombre}
                        {l.separado < l.solicitado && <span style={{ color: "#B3261E", fontWeight: 600 }}> · {l.estadoPick === "eliminado" ? "eliminado" : l.separado === 0 ? "sin stock" : "parcial"}{l.obs ? ": " + l.obs : ""}</span>}
                      </div>
                    )) : (p.items || []).map((i, k) => <div key={k}>{i.cantidad} × {i.nombre} <span className="srtf-row-sub">({i.codigo}) · {formatCOP(i.precio)}</span></div>)}
                    {p.notas && <div style={{ marginTop: 6 }}><strong>Notas del vendedor:</strong> {p.notas}</div>}
                    {p.picking && p.picking.notaEmpaque && <div style={{ marginTop: 4 }}><strong>Nota de bodega:</strong> {p.picking.notaEmpaque}</div>}
                    {p.clienteNuevo && !p.clienteId && <div className="srtf-row-sub" style={{ marginTop: 6 }}>Cliente nuevo: NIT {p.clienteNuevo.nit || "—"} · {p.clienteNuevo.telefono || "sin teléfono"} · {p.clienteNuevo.direccion || "sin dirección"}</div>}
                  </div>
                )}
              </div>
              <div style={{ textAlign: "right" }}>
                <div className="srtf-item-tot">{formatCOP(totalPrep != null ? totalPrep : total(p))}</div>
                <div className="srtf-item-calc">{totalPrep != null ? "preparado, antes de IVA" : "antes de IVA"}</div>
                <div style={{ marginTop: 8, display: "flex", gap: 6, justifyContent: "flex-end", flexWrap: "wrap" }}>
                  {p.estado === "pendiente" && (
                    <>
                      <button className="srtf-btn-secondary" onClick={() => rechazar(p)}>Rechazar</button>
                      <button className="srtf-btn-secondary" onClick={() => facturar(p)}>Facturar</button>
                      <button className="srtf-btn-primary" onClick={() => preparar(p)}>Preparar</button>
                    </>
                  )}
                  {EN_BODEGA.includes(p.estado) && <button className="srtf-btn-secondary" onClick={() => irA("logistica")}>Ver en Logística</button>}
                  {p.estado === "despachado" && <button className="srtf-btn-primary" onClick={() => facturarPreparado(p)}>Facturar lo preparado</button>}
                </div>
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
}

// Módulo de bodega: picking (separar) y packing (empacar) de los pedidos enviados con "Preparar".
function Logistica({ vendedorActual, notify }) {
  const [lista, setLista] = useState(null);
  const [error, setError] = useState("");
  const [filtro, setFiltro] = useState("activos");
  const [pid, setPid] = useState(null);
  const [pk, setPk] = useState(null);
  const [cargando, setCargando] = useState(false);
  const quien = vendedorActual ? vendedorActual.nombre : "";

  async function cargar() {
    setCargando(true); setError("");
    try { setLista((await cargarPedidosVendedores()).filter((p) => ["porSeparar", "enSeparacion", "despachado"].includes(p.estado) || (p.estado === "facturado" && p.picking))); }
    catch (e) { setError(String((e && e.message) || e)); }
    setCargando(false);
  }
  useEffect(() => { cargar(); }, []);

  const pedido = lista && pid ? lista.find((p) => p.id === pid) : null;
  const nuevoPk = (p) => ({ items: Object.fromEntries((p.items || []).map((i) => [i.productoId, { estado: "pendiente", separado: 0, obs: "" }])), bultos: "", notaEmpaque: "", responsable: quien, iniciado: null, finalizado: null });

  function abrir(p) { setPid(p.id); setPk(p.picking && p.picking.items ? p.picking : nuevoPk(p)); }
  function cambiarEstadoLocal(id, estado) { setLista((l) => l.map((p) => (p.id === id ? { ...p, estado } : p))); }

  async function iniciar() {
    const n = { ...pk, iniciado: new Date().toISOString(), responsable: pk.responsable || quien };
    setPk(n); cambiarEstadoLocal(pedido.id, "enSeparacion");
    await guardarPicking(pedido.id, n);
    await marcarPedido(pedido.id, { estado: "enSeparacion" });
  }
  function persistir(n) { guardarPicking(pedido.id, n); setLista((l) => l.map((p) => (p.id === pedido.id ? { ...p, picking: n } : p))); }
  function editar(prodId, patch, guardar) {
    const sol = Number(pedido.items.find((i) => i.productoId === prodId).cantidad);
    let it = { ...pk.items[prodId], ...patch };
    if ("separado" in patch) {
      const n = Math.max(0, Math.min(sol, Number(patch.separado) || 0));
      it.separado = patch.separado === "" ? "" : n;
      it.estado = patch.separado === "" ? "pendiente" : n === sol ? "completo" : n === 0 ? "sinStock" : "parcial";
    }
    const n = { ...pk, items: { ...pk.items, [prodId]: it } };
    setPk(n);
    if (guardar) persistir(n);
    if (pedido.estado === "porSeparar" && !pk.iniciado) { const m = { ...n, iniciado: new Date().toISOString(), responsable: n.responsable || quien }; setPk(m); cambiarEstadoLocal(pedido.id, "enSeparacion"); guardarPicking(pedido.id, m); marcarPedido(pedido.id, { estado: "enSeparacion" }); }
  }
  const accion = {
    completo: (i) => editar(i.productoId, { separado: Number(i.cantidad), estado: "completo" }, true),
    sinStock: (i) => editar(i.productoId, { separado: 0, estado: "sinStock", obs: pk.items[i.productoId].obs || "Sin existencia" }, true),
    eliminar: (i) => editar(i.productoId, { separado: 0, estado: "eliminado" }, true),
    restaurar: (i) => editar(i.productoId, { separado: 0, estado: "pendiente" }, true),
  };

  const items = pedido ? pedido.items || [] : [];
  const resumen = useMemo(() => {
    const r = { completo: 0, parcial: 0, sinStock: 0, eliminado: 0, pendiente: 0 };
    if (pk && pedido) for (const i of items) r[(pk.items[i.productoId] || { estado: "pendiente" }).estado]++;
    return r;
  }, [pk, pedido]);
  const resueltos = items.length - resumen.pendiente;
  const bloqueado = pedido && pedido.estado !== "porSeparar" && pedido.estado !== "enSeparacion";

  async function finalizar() {
    for (const i of items) {
      const r = pk.items[i.productoId];
      if (r.estado === "pendiente") { notify(`Falta resolver "${i.nombre}": márcalo completo, parcial, sin stock o elimínalo`, "error"); return; }
      if (["parcial", "sinStock", "eliminado"].includes(r.estado) && !String(r.obs || "").trim()) { notify(`Escribe la observación de "${i.nombre}" (por qué no se separó completo)`, "error"); return; }
    }
    const separadas = items.reduce((s, i) => s + (Number(pk.items[i.productoId].separado) || 0), 0);
    if (separadas > 0 && !(Number(pk.bultos) >= 1)) { notify("Indica cuántos bultos o cajas se empacaron", "error"); return; }
    const n = { ...pk, finalizado: new Date().toISOString(), responsable: pk.responsable || quien };
    await guardarPicking(pedido.id, n);
    const ok = await marcarPedido(pedido.id, { estado: "despachado", despachado: n.finalizado });
    if (!ok) { notify("No se pudo guardar el despacho", "error"); return; }
    notify(`Pedido ${pedido.numero} despachado. Ya aparece en Preparados para facturar`);
    setPid(null); setPk(null); cargar();
  }

  // ---------- lista de pedidos ----------
  if (!pedido) {
    const f = (p) => (filtro === "activos" ? ["porSeparar", "enSeparacion"].includes(p.estado) : filtro === "despachados" ? p.estado === "despachado" : true);
    const visibles = (lista || []).filter(f);
    const nPor = (lista || []).filter((p) => p.estado === "porSeparar").length, nEn = (lista || []).filter((p) => p.estado === "enSeparacion").length;
    return (
      <div>
        <PageHeader title="Logística · picking y packing" subtitle={lista ? `🔴 ${nPor} por separar · 🟡 ${nEn} en separación` : "Cargando…"}
          action={<button className="srtf-btn-secondary" onClick={cargar} disabled={cargando}>{cargando ? "Actualizando…" : "↻ Actualizar"}</button>} />
        <div className="srtf-card">
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 12 }}>
            {[["activos", "Por separar y en separación"], ["despachados", "Despachados"], ["todos", "Todos"]].map(([k, l]) => (
              <button key={k} className={filtro === k ? "srtf-btn-primary" : "srtf-btn-secondary"} onClick={() => setFiltro(k)}>{l}</button>
            ))}
          </div>
          {error && <p className="srtf-hint" style={{ color: "#B3261E" }}>{error}</p>}
          {lista && visibles.length === 0 && <p className="srtf-hint">No hay pedidos para separar. Los pedidos llegan aquí cuando pulsas “Preparar” en Pedidos de vendedores.</p>}
          {visibles.map((p) => {
            const hechos = p.picking && p.picking.items ? Object.values(p.picking.items).filter((x) => x.estado !== "pendiente").length : 0;
            return (
              <div key={p.id} className="srtf-item" style={{ gridTemplateColumns: "1fr auto", cursor: "pointer" }} onClick={() => abrir(p)}>
                <div>
                  <div className="srtf-item-nom">{p.numero} · {p.clienteNombre || "Sin cliente"}</div>
                  <div className="srtf-item-sub">{p.vendedorNombre} · {(p.items || []).length} ítem(s) · enviado {haceCuanto(p.enviadoBodega)}</div>
                  <div style={{ marginTop: 6, fontSize: 13 }}><Semaforo estado={p.estado} /></div>
                </div>
                <div style={{ textAlign: "right" }}>
                  <div className="srtf-item-tot">{hechos}/{(p.items || []).length}</div>
                  <div className="srtf-item-calc">ítems resueltos</div>
                  <button className="srtf-btn-primary" style={{ marginTop: 8 }}>{p.estado === "despachado" || p.estado === "facturado" ? "Ver" : p.estado === "porSeparar" ? "Empezar" : "Continuar"}</button>
                </div>
              </div>
            );
          })}
        </div>
      </div>
    );
  }

  // ---------- pantalla de picking de un pedido ----------
  return (
    <div>
      <PageHeader title={`Picking · ${pedido.numero}`} subtitle={`${pedido.clienteNombre || "Sin cliente"} · vendedor: ${pedido.vendedorNombre || "—"}`}
        action={<button className="srtf-btn-secondary" onClick={() => { setPid(null); setPk(null); cargar(); }}>← Volver a la lista</button>} />
      <div className="srtf-card">
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 8 }}>
          <Semaforo estado={pedido.estado} />
          <div style={{ fontSize: 13.5 }}>{resueltos}/{items.length} ítems resueltos</div>
          {pedido.estado === "porSeparar" && <button className="srtf-btn-primary" onClick={iniciar}>Iniciar separación</button>}
        </div>
        <div className="srtf-progreso"><div style={{ width: (items.length ? (resueltos / items.length) * 100 : 0) + "%" }} /></div>
        {pedido.notas && <p className="srtf-hint" style={{ marginTop: 14 }}><strong>Notas del vendedor:</strong> {pedido.notas}</p>}
        {bloqueado && <p className="srtf-hint" style={{ marginTop: 10 }}>Este pedido ya fue despachado: solo lectura.</p>}
      </div>

      <div className="srtf-card">
        {items.map((i) => {
          const r = pk.items[i.productoId] || { estado: "pendiente", separado: 0, obs: "" };
          const color = { completo: "#1B9E4B", parcial: "#E8A200", sinStock: "#D93025", eliminado: "#8B98A8", pendiente: "#D8DEE2" }[r.estado];
          return (
            <div key={i.productoId} className="srtf-pick" style={{ borderLeft: "5px solid " + color, opacity: r.estado === "eliminado" ? 0.6 : 1 }}>
              <div style={{ display: "flex", justifyContent: "space-between", gap: 10, flexWrap: "wrap" }}>
                <div style={{ minWidth: 0 }}>
                  <div className="srtf-item-nom" style={{ textDecoration: r.estado === "eliminado" ? "line-through" : "none" }}>{i.nombre}</div>
                  <div className="srtf-item-sub">{i.codigo} · pedido: <strong style={{ color: "#182228" }}>{i.cantidad} {i.unidad || "und"}</strong></div>
                </div>
                <div style={{ textAlign: "right", fontSize: 13, color }}><strong>{{ completo: "Completo", parcial: "Parcial", sinStock: "Sin stock", eliminado: "Eliminado", pendiente: "Por separar" }[r.estado]}</strong></div>
              </div>
              {!bloqueado && (
                <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center", marginTop: 8 }}>
                  <label className="srtf-label" style={{ margin: 0 }}>Separado</label>
                  <input type="number" min="0" max={i.cantidad} step="any" className="srtf-input" style={{ width: 90, marginBottom: 0 }} disabled={r.estado === "eliminado"} value={r.estado === "pendiente" && r.separado === 0 ? "" : r.separado}
                    onFocus={(e) => e.target.select()} onChange={(e) => editar(i.productoId, { separado: e.target.value }, false)} onBlur={() => persistir(pk)} />
                  <button className="srtf-btn-secondary" disabled={r.estado === "eliminado"} onClick={() => accion.completo(i)}>✔ Completo</button>
                  <button className="srtf-btn-secondary" disabled={r.estado === "eliminado"} onClick={() => accion.sinStock(i)}>Sin stock</button>
                  {r.estado === "eliminado"
                    ? <button className="srtf-btn-secondary" onClick={() => accion.restaurar(i)}>↺ Restaurar</button>
                    : <button className="srtf-btn-secondary" style={{ color: "#B3261E" }} onClick={() => accion.eliminar(i)}>✕ Eliminar del pedido</button>}
                </div>
              )}
              {(bloqueado ? r.obs : true) && (
                <input className="srtf-input" style={{ marginTop: 8, marginBottom: 0 }} disabled={bloqueado} placeholder={["parcial", "sinStock", "eliminado"].includes(r.estado) ? "Observación obligatoria: ¿por qué?" : "Observación (opcional)"}
                  value={r.obs || ""} onChange={(e) => editar(i.productoId, { obs: e.target.value }, false)} onBlur={() => persistir(pk)} />
              )}
            </div>
          );
        })}
      </div>

      <div className="srtf-card">
        <h3>Empaque (packing)</h3>
        <div className="srtf-formgrid">
          <div><label className="srtf-label">Bultos / cajas</label><input type="number" min="0" className="srtf-input" disabled={bloqueado} value={pk.bultos} onChange={(e) => setPk({ ...pk, bultos: e.target.value })} onBlur={() => persistir(pk)} /></div>
          <div><label className="srtf-label">Responsable</label><input className="srtf-input" disabled={bloqueado} value={pk.responsable || ""} onChange={(e) => setPk({ ...pk, responsable: e.target.value })} onBlur={() => persistir(pk)} /></div>
          <div style={{ gridColumn: "1 / -1" }}><label className="srtf-label">Nota de empaque / despacho</label><input className="srtf-input" disabled={bloqueado} placeholder="Ej.: frágil, entregar al transportador X…" value={pk.notaEmpaque || ""} onChange={(e) => setPk({ ...pk, notaEmpaque: e.target.value })} onBlur={() => persistir(pk)} /></div>
        </div>
        <div className="srtf-hint" style={{ marginTop: 10 }}>✔ {resumen.completo} completos · {resumen.parcial} parciales · {resumen.sinStock} sin stock · {resumen.eliminado} eliminados · {resumen.pendiente} por resolver</div>
        {!bloqueado && <button className="srtf-btn-primary" style={{ marginTop: 8 }} disabled={resumen.pendiente > 0} onClick={finalizar}>Finalizar y despachar</button>}
      </div>
    </div>
  );
}

function NuevaFacturaVenta({ venta, pedido, productos, clientes, persistClientes, usuarios, vendedorActual, empresa, config, onCancel, onSave, notify }) {
  const editando = !!venta;
  const ivaDefault = empresa && /no responsable/i.test(empresa.responsabilidadTributaria || "") ? 0 : 19;
  const [clienteId, setClienteId] = useState(venta ? venta.clienteId : pedido && pedido.clienteId ? pedido.clienteId : "");
  const [busquedaCli, setBusquedaCli] = useState("");
  const [fecha, setFecha] = useState(venta ? venta.fecha : todayISO());
  const cli0 = !venta && pedido && pedido.clienteId ? clientes.find((c) => c.id === pedido.clienteId) : null;
  const [formaPago, setFormaPago] = useState(venta ? (venta.metodoPago === "credito" ? "credito" : "contado") : cli0 && cli0.formaPago === "credito" ? "credito" : "contado");
  const [medioPago, setMedioPago] = useState(venta && venta.metodoPago !== "credito" ? venta.metodoPago : "transferencia");
  const [plazo, setPlazo] = useState(venta && venta.plazoDias != null ? venta.plazoDias : cli0 && cli0.plazoDias ? cli0.plazoDias : 30);
  const [referencia, setReferencia] = useState(venta ? venta.referencia || "" : pedido ? `Pedido ${pedido.numero}` : "");
  const [observaciones, setObservaciones] = useState(venta ? venta.observaciones || "" : pedido ? pedido.notas || "" : "");
  const [vendedorId, setVendedorId] = useState(venta ? venta.vendedorId || "" : pedido ? "" : vendedorActual ? vendedorActual.id : "");
  const [items, setItems] = useState(
    venta
      ? venta.items.map((i) => ({
          lid: uid(), productoId: i.productoId || ("libre-" + uid()), nombre: i.nombre, codigo: i.codigo || "", unidad: i.unidad || "",
          cantidad: i.cantidad, precioLista: i.precioLista != null ? i.precioLista : i.precio,
          descuentoPct: i.descuentoPct || 0, ivaPct: i.ivaPct || 0, costo: i.costo || 0,
        }))
      : pedido
      ? (pedido.items || []).map((i) => {
          const pr = productos.find((x) => x.id === i.productoId);
          return {
            lid: uid(), productoId: i.productoId, nombre: pr ? pr.nombre : i.nombre, codigo: (pr ? pr.codigo : i.codigo) || "", unidad: (pr ? pr.unidad : i.unidad) || "",
            cantidad: i.cantidad, precioLista: pr ? precioParaCliente(pr, cli0) : Number(i.precio) || 0, descuentoPct: 0, ivaPct: ivaDefault, costo: pr ? Number(pr.costo) || 0 : 0,
          };
        })
      : []
  );
  const [modal, setModal] = useState(null); // null | { inicial, k }
  const [menuId, setMenuId] = useState(null);
  const [nuevoCli, setNuevoCli] = useState(null);

  const cliente = clientes.find((c) => c.id === clienteId);
  // Al elegir un cliente se cargan sus condiciones (contado o crédito, plazo) y sus precios (lista asignada).
  function elegirCliente(c) {
    setClienteId(c.id); setBusquedaCli("");
    if (c.id === "cli-generico") return;
    setFormaPago(c.formaPago === "credito" ? "credito" : "contado");
    if (c.formaPago === "credito") setPlazo(c.plazoDias || 30);
    setItems((its) => its.map((i) => {
      if (String(i.productoId).startsWith("libre-")) return i;
      const p = productos.find((x) => x.id === i.productoId);
      return p ? { ...i, precioLista: precioParaCliente(p, c) } : i;
    }));
  }
  const matchesCli = useMemo(() => {
    const s = busquedaCli.trim().toLowerCase();
    if (!s) return [];
    return clientes.filter((c) => c.id !== "cli-generico" && clienteVigente(c) && ((c.nombre || "").toLowerCase().includes(s) || (c.nit || "").toLowerCase().includes(s))).slice(0, 6);
  }, [busquedaCli, clientes]);

  const indice = useMemo(
    () => productos
      .map((p) => ({ p, c: normBusq(p.codigo), n: normBusq(p.nombre), s: normBusq((p.codigo || "") + " " + (p.nombre || "") + " " + (p.codigoBarras || "") + " " + (p.categoria || "")) }))
      .sort((a, b) => (a.n < b.n ? -1 : a.n > b.n ? 1 : 0)),
    [productos]
  );

  const cantAnterior = useMemo(() => {
    const m = new Map();
    if (venta && !venta.importado) for (const i of venta.items) if (i.productoId) m.set(i.productoId, (m.get(i.productoId) || 0) + i.cantidad);
    return m;
  }, [venta]);

  function guardarItem(d, seguir) {
    setItems((its) => (d.lid ? its.map((i) => (i.lid === d.lid ? d : i)) : [...its, { ...d, lid: uid() }]));
    setModal(seguir ? { inicial: null, k: uid() } : null);
  }
  function quitar(lid) { setItems((its) => its.filter((i) => i.lid !== lid)); setMenuId(null); }
  const disponible = (pid) => {
    const p = productos.find((x) => x.id === pid);
    return p ? p.stock + (cantAnterior.get(pid) || 0) : null;
  };
  const llenas = items;

  const t = calcularTotalesFactura(llenas);
  const vencimiento = formaPago === "credito" ? addDaysISO(fecha, plazo) : null;

  function crearCliente() {
    if (!nuevoCli.nombre.trim()) { notify("Indica el nombre o razón social del cliente", "error"); return; }
    const c = { id: uid(), nombre: nuevoCli.nombre.trim(), nit: nuevoCli.nit.trim(), telefono: nuevoCli.telefono.trim(), direccion: nuevoCli.direccion.trim(), correo: nuevoCli.correo.trim() };
    persistClientes([...clientes, c]);
    setNuevoCli(null); elegirCliente(c);
    notify("Cliente creado y seleccionado");
  }

  function guardar() {
    if (!cliente) { notify("Selecciona el cliente de la factura", "error"); return; }
    if (formaPago === "credito" && cliente.id === "cli-generico") { notify("Para vender a crédito selecciona un cliente registrado", "error"); return; }
    if (llenas.length === 0) { notify("Agrega al menos un producto: busca en cualquiera de las líneas", "error"); return; }
    for (const i of llenas) {
      if (!String(i.nombre).trim()) { notify("Hay un ítem sin descripción", "error"); return; }
      if (!(Number(i.cantidad) > 0)) { notify(`Revisa la cantidad de "${i.nombre}"`, "error"); return; }
      if (!(Number(i.precioLista) >= 0)) { notify(`Revisa el precio de "${i.nombre}"`, "error"); return; }
      if (Number(i.descuentoPct) < 0 || Number(i.descuentoPct) > 100) { notify(`El descuento de "${i.nombre}" debe estar entre 0 y 100`, "error"); return; }
    }
    if (!fecha) { notify("Indica la fecha de emisión", "error"); return; }
    if (!(venta && venta.importado) && !config.permitirSinStock) {
      for (const i of llenas) {
        const prod = productos.find((p) => p.id === i.productoId);
        if (!prod) continue;
        const disp = (prod ? prod.stock : 0) + (cantAnterior.get(i.productoId) || 0);
        if (Number(i.cantidad) > disp) { notify(`No hay existencia suficiente de "${i.nombre}" (disponible: ${disp})`, "error"); return; }
      }
    }
    const vend = usuarios.find((u) => u.id === vendedorId);
    const lineas = llenas.map((i) => {
      const cant = Number(i.cantidad), lista = Number(i.precioLista), d = Number(i.descuentoPct) || 0;
      const base = Math.round(cant * lista - Math.round((cant * lista * d) / 100));
      return {
        productoId: i.productoId, nombre: String(i.nombre).trim(), codigo: i.codigo, unidad: i.unidad, cantidad: cant,
        precio: cant ? base / cant : 0, // precio neto de descuento (así lo leen los reportes)
        precioLista: lista, descuentoPct: d, ivaPct: Number(i.ivaPct) || 0, costo: Number(i.costo) || 0,
      };
    });
    const hora = new Date().toTimeString().slice(0, 5);
    const resultado = {
      ...(venta || {}),
      id: venta ? venta.id : uid(),
      formato: "factura",
      fecha,
      hora: venta ? venta.hora : hora,
      clienteId: cliente.id,
      clienteNombre: cliente.nombre,
      items: lineas,
      subtotal: t.subtotal,
      descuento: 0,
      descuentoLineas: t.descuentos,
      iva: t.iva,
      ivaDetalle: t.porTarifa,
      total: t.total,
      metodoPago: formaPago === "credito" ? "credito" : medioPago,
      formaPago,
      plazoDias: formaPago === "credito" ? Number(plazo) : null,
      vencimiento,
      referencia: referencia.trim(),
      observaciones: observaciones.trim(),
      vendedorId: vend ? vend.id : null,
      vendedorNombre: vend ? vend.nombre : (pedido ? pedido.vendedorNombre || "" : (venta ? venta.vendedorNombre || "" : "")),
      ...(pedido ? { pedidoId: pedido.id, pedidoNumero: pedido.numero } : {}),
      valorRecibido: null, cambio: null,
    };
    onSave(resultado);
  }

  const inp = { className: "srtf-input", style: { marginBottom: 0 } };
  return (
    <div>
      <PageHeader title={editando ? `Editar factura ${venta.numero}` : "Nueva factura de venta"} subtitle="Factura con cliente, IVA, plazo de pago y formato carta"
        action={<button className="srtf-btn-secondary" onClick={onCancel}>← Volver a facturas</button>} />

      <div className="srtf-card">
        <h3>Cliente y condiciones</h3>
        <div className="srtf-formgrid">
          <div>
            <label className="srtf-label">Cliente</label>
            {cliente ? (
              <div className="srtf-hint" style={{ margin: 0, padding: "8px 10px", border: "1px solid #D8DEE2", borderRadius: 6, background: "#F6F8F9" }}>
                <strong>{cliente.nombre}</strong>{cliente.nit ? ` · NIT ${cliente.nit}` : ""}
                <div className="srtf-row-sub">{[cliente.direccion, cliente.telefono, cliente.correo].filter(Boolean).join(" · ") || "Sin datos de contacto"}</div>
                <button className="srtf-linklike" onClick={() => { setClienteId(""); setBusquedaCli(""); }}>Cambiar cliente</button>
              </div>
            ) : (
              <>
                <input {...inp} placeholder="Buscar cliente por nombre o NIT…" value={busquedaCli} onChange={(e) => setBusquedaCli(e.target.value)} />
                {matchesCli.length > 0 && (
                  <div className="srtf-suggest">
                    {matchesCli.map((c) => (
                      <button key={c.id} className="srtf-suggest-item" onClick={() => elegirCliente(c)}>
                        <div className="srtf-row-title">{c.nombre}</div>
                        <div className="srtf-row-sub">NIT {c.nit || "—"} · {condicionesCliente(c, config)}</div>
                      </button>
                    ))}
                  </div>
                )}
                <div style={{ display: "flex", gap: 10, marginTop: 6 }}>
                  <button className="srtf-linklike" onClick={() => setNuevoCli({ nombre: "", nit: "", telefono: "", direccion: "", correo: "" })}>+ Crear cliente nuevo</button>
                  <button className="srtf-linklike" onClick={() => elegirCliente({ id: "cli-generico" })}>Usar Cliente Mostrador</button>
                </div>
              </>
            )}
          </div>
          <div>
            <label className="srtf-label">Fecha de emisión</label>
            <input {...inp} type="date" value={fecha} onChange={(e) => setFecha(e.target.value)} />
          </div>
          <div>
            <label className="srtf-label">Forma de pago</label>
            <select {...inp} value={formaPago} onChange={(e) => setFormaPago(e.target.value)}>
              <option value="contado">Contado</option>
              <option value="credito">Crédito (va a cartera)</option>
            </select>
          </div>
          {formaPago === "contado" ? (
            <div>
              <label className="srtf-label">Medio de pago</label>
              <select {...inp} value={medioPago} onChange={(e) => setMedioPago(e.target.value)}>
                <option value="transferencia">Transferencia</option>
                <option value="efectivo">Efectivo</option>
              </select>
            </div>
          ) : (
            <div>
              <label className="srtf-label">Plazo (días) · vence {fmtDate(vencimiento)}</label>
              <div style={{ display: "flex", gap: 6 }}>
                <select {...inp} value={PLAZOS_CREDITO.includes(Number(plazo)) ? plazo : "otro"} onChange={(e) => e.target.value !== "otro" && setPlazo(Number(e.target.value))}>
                  {PLAZOS_CREDITO.map((d) => <option key={d} value={d}>{d} días</option>)}
                  <option value="otro">Otro…</option>
                </select>
                <input {...inp} type="number" min="1" style={{ marginBottom: 0, width: 90 }} value={plazo} onChange={(e) => setPlazo(e.target.value)} />
              </div>
            </div>
          )}
          <div>
            <label className="srtf-label">Orden de compra / referencia (opcional)</label>
            <input {...inp} value={referencia} onChange={(e) => setReferencia(e.target.value)} />
          </div>
          <div>
            <label className="srtf-label">Vendedor</label>
            <select {...inp} value={vendedorId} onChange={(e) => setVendedorId(e.target.value)}>
              <option value="">— Sin vendedor —</option>
              {usuarios.map((u) => <option key={u.id} value={u.id}>{u.nombre}</option>)}
            </select>
          </div>
        </div>

        {nuevoCli && (
          <div className="srtf-hint" style={{ border: "1px solid #D8DEE2", borderRadius: 8, padding: 12, marginTop: 10 }}>
            <strong>Nuevo cliente</strong>
            <div className="srtf-formgrid" style={{ marginTop: 8 }}>
              <div><label className="srtf-label">Nombre o razón social *</label><input {...inp} value={nuevoCli.nombre} onChange={(e) => setNuevoCli({ ...nuevoCli, nombre: e.target.value })} /></div>
              <div><label className="srtf-label">NIT / Cédula</label><input {...inp} value={nuevoCli.nit} onChange={(e) => setNuevoCli({ ...nuevoCli, nit: e.target.value })} /></div>
              <div><label className="srtf-label">Teléfono</label><input {...inp} value={nuevoCli.telefono} onChange={(e) => setNuevoCli({ ...nuevoCli, telefono: e.target.value })} /></div>
              <div><label className="srtf-label">Correo</label><input {...inp} value={nuevoCli.correo} onChange={(e) => setNuevoCli({ ...nuevoCli, correo: e.target.value })} /></div>
              <div style={{ gridColumn: "1 / -1" }}><label className="srtf-label">Dirección</label><input {...inp} value={nuevoCli.direccion} onChange={(e) => setNuevoCli({ ...nuevoCli, direccion: e.target.value })} /></div>
            </div>
            <div className="srtf-modal-actions">
              <button className="srtf-btn-secondary" onClick={() => setNuevoCli(null)}>Cancelar</button>
              <button className="srtf-btn-primary" onClick={crearCliente}>Guardar cliente</button>
            </div>
          </div>
        )}
      </div>

      <div className="srtf-card">
        <h3>Producto o servicio <span style={{ color: "#2563EB" }}>*</span></h3>
        {items.map((i) => {
          const libre = String(i.productoId).startsWith("libre-");
          const base = Math.round(Number(i.cantidad) * Number(i.precioLista) * (1 - (Number(i.descuentoPct) || 0) / 100));
          const sub = [i.codigo, `IVA ${i.ivaPct}%`, Number(i.descuentoPct) ? `Desc. ${i.descuentoPct}%` : null, libre ? "Ítem libre" : null].filter(Boolean).join(" · ");
          return (
            <div className="srtf-item" key={i.lid}>
              <div className="srtf-item-main">
                <div className="srtf-item-nom">{i.nombre}</div>
                <div className="srtf-item-sub">{sub}</div>
              </div>
              <div className="srtf-item-val">
                <div className="srtf-item-tot">{fmtMoneda(base)}</div>
                <div className="srtf-item-calc">{i.cantidad} × {fmtMoneda(i.precioLista)}</div>
              </div>
              <div className="srtf-item-menu">
                <button className="srtf-item-dots" aria-label="Opciones del producto" onClick={() => setMenuId(menuId === i.lid ? null : i.lid)}>⋮</button>
                {menuId === i.lid && (
                  <>
                    <div className="srtf-item-overlay" onClick={() => setMenuId(null)} />
                    <div className="srtf-item-popup">
                      <button onClick={() => { setMenuId(null); setModal({ inicial: i, k: uid() }); }}>✎ Editar</button>
                      <button style={{ color: "#B3261E" }} onClick={() => quitar(i.lid)}>🗑 Eliminar</button>
                    </div>
                  </>
                )}
              </div>
            </div>
          );
        })}
        <button className="srtf-addbtn" onClick={() => setModal({ inicial: null, k: uid() })}>+ Agrega un producto o servicio</button>
      </div>

      {modal && (
        <ItemFacturaModal key={modal.k} indice={indice} inicial={modal.inicial} existentes={items} disponible={disponible} precioDe={(p) => precioParaCliente(p, cliente)} ivaDefault={ivaDefault} onGuardar={guardarItem} onCerrar={() => setModal(null)} />
      )}

      <div className="srtf-twocol">
        <div className="srtf-card">
          <h3>Observaciones</h3>
          <textarea className="srtf-input" rows={4} placeholder="Notas que saldrán impresas en la factura (condiciones, datos de despacho, cuenta bancaria…)" value={observaciones} onChange={(e) => setObservaciones(e.target.value)} />
        </div>
        <div className="srtf-card">
          <h3>Totales</h3>
          <div className="srtf-tirilla-row"><span>Subtotal</span><span>{formatCOP(t.bruto)}</span></div>
          {t.descuentos > 0 && <div className="srtf-tirilla-row"><span>Descuentos</span><span>-{formatCOP(t.descuentos)}</span></div>}
          <div className="srtf-tirilla-row"><span>Base gravable</span><span>{formatCOP(t.subtotal)}</span></div>
          {Object.keys(t.porTarifa).sort((a, b) => a - b).map((k) => Number(k) > 0 && (
            <div key={k} className="srtf-tirilla-row"><span>IVA {k}% (base {formatCOP(t.porTarifa[k].base)})</span><span>{formatCOP(t.porTarifa[k].iva)}</span></div>
          ))}
          <div className="srtf-summary-total"><span>Total a pagar</span><span>{formatCOP(t.total)}</span></div>
          <div className="srtf-row-sub">{numeroALetras(t.total)}</div>
          {formaPago === "credito" && <p className="srtf-hint">Quedará en cartera del cliente hasta el {fmtDate(vencimiento)}.</p>}
          {!(venta && venta.importado) && <p className="srtf-hint">Al guardar se descuenta el inventario de los productos (los ítems libres no lo mueven).</p>}
          <div className="srtf-modal-actions">
            <button className="srtf-btn-secondary" onClick={onCancel}>Cancelar</button>
            <button className="srtf-btn-primary" onClick={guardar}>{editando ? "Guardar cambios" : "Emitir factura"}</button>
          </div>
        </div>
      </div>
    </div>
  );
}

function buildFacturaCartaHtml({ venta, empresa, plantilla, cliente, auto }) {
  const emp = empresa || EMPRESA_DEFAULT;
  const t = plantilla || PLANTILLA_DEFAULT;
  const filas = venta.items.map((i, n) => {
    const base = Math.round(i.cantidad * (i.precioLista != null ? i.precioLista : i.precio) * (1 - (i.descuentoPct || 0) / 100));
    return `<tr><td>${n + 1}</td><td>${escapeHtml(i.codigo || "")}</td><td>${escapeHtml(i.nombre)}</td><td class="r">${i.cantidad}</td><td class="r">${formatCOP(i.precioLista != null ? i.precioLista : i.precio)}</td><td class="r">${i.descuentoPct ? i.descuentoPct + "%" : "—"}</td><td class="r">${i.ivaPct || 0}%</td><td class="r">${formatCOP(base)}</td></tr>`;
  }).join("");
  const tarifas = Object.keys(venta.ivaDetalle || {}).sort((a, b) => a - b).filter((k) => Number(k) > 0)
    .map((k) => `<tr><td>IVA ${k}% <span class="m">(base ${formatCOP(venta.ivaDetalle[k].base)})</span></td><td class="r">${formatCOP(venta.ivaDetalle[k].iva)}</td></tr>`).join("");
  const bruto = venta.items.reduce((s, i) => s + Math.round(i.cantidad * (i.precioLista != null ? i.precioLista : i.precio)), 0);
  return `<!DOCTYPE html>
<html lang="es"><head><meta charset="utf-8" />
<title>Factura de venta ${escapeHtml(venta.numero)}</title>
<style>
  @page { size: letter; margin: 14mm; }
  * { box-sizing: border-box; }
  body { font-family: Arial, Helvetica, sans-serif; font-size: 11.5px; color:#182228; margin:0; padding:18px; }
  .top { display:flex; justify-content:space-between; gap:16px; align-items:flex-start; }
  .emp { font-size:18px; font-weight:800; text-transform:uppercase; }
  .m { color:#6B7A85; font-size:10.5px; }
  .caja { border:1.5px solid #182228; border-radius:6px; padding:8px 12px; min-width:230px; }
  .caja .tt { font-weight:800; font-size:13px; letter-spacing:.5px; }
  .caja .nro { font-size:18px; font-weight:800; margin:2px 0 6px; }
  .bloque { border:1px solid #C9D1D6; border-radius:6px; padding:8px 12px; margin:12px 0; display:grid; grid-template-columns:1fr 1fr; gap:3px 18px; }
  table { width:100%; border-collapse:collapse; }
  .items th { background:#EEF2F4; text-align:left; padding:6px 6px; border-bottom:1.5px solid #182228; font-size:10.5px; }
  .items td { padding:5px 6px; border-bottom:1px solid #E3E8EB; vertical-align:top; }
  .r { text-align:right; }
  .tot { width:300px; margin-left:auto; margin-top:10px; }
  .tot td { padding:3px 6px; }
  .tot .g td { font-weight:800; font-size:14px; border-top:1.5px solid #182228; padding-top:6px; }
  .letras { margin-top:8px; font-weight:700; font-size:11px; }
  .obs { margin-top:12px; border:1px solid #C9D1D6; border-radius:6px; padding:8px 12px; min-height:44px; white-space:pre-wrap; }
  .firmas { display:flex; gap:40px; margin-top:46px; }
  .firmas div { flex:1; border-top:1px solid #182228; padding-top:4px; text-align:center; font-size:10.5px; }
  .legal { margin-top:18px; text-align:center; font-size:9.5px; color:#8894A0; }
</style></head><body>
  <div class="top">
    <div style="display:flex;gap:12px;align-items:flex-start">
      <div style="width:54px;height:54px;flex-shrink:0">${BRAND_LOGO_SVG.replace("<svg ", '<svg width="54" height="54" ')}</div>
      <div>
      <div class="emp">${escapeHtml(emp.nombre || "Mi empresa")}</div>
      ${emp.nit ? `<div>NIT ${escapeHtml(emp.nit)}</div>` : ""}
      ${emp.direccion ? `<div>${escapeHtml(emp.direccion)}</div>` : ""}
      ${emp.responsabilidadTributaria ? `<div class="m">${escapeHtml(emp.responsabilidadTributaria)}</div>` : ""}
      ${emp.correo ? `<div class="m">${escapeHtml(emp.correo)}</div>` : ""}
      </div>
    </div>
    <div class="caja">
      <div class="tt">FACTURA DE VENTA</div>
      <div class="nro">No. ${escapeHtml(venta.numero)}</div>
      <div>Fecha de emisión: <strong>${escapeHtml(fmtDate(venta.fecha))}</strong></div>
      <div>Forma de pago: <strong>${venta.metodoPago === "credito" ? "Crédito" : "Contado"}</strong></div>
      ${venta.vencimiento ? `<div>Vencimiento: <strong>${escapeHtml(fmtDate(venta.vencimiento))}</strong></div>` : `<div>Medio: <strong>${escapeHtml(labelPago(venta.metodoPago))}</strong></div>`}
    </div>
  </div>
  <div class="bloque">
    <div><strong>Cliente:</strong> ${escapeHtml(venta.clienteNombre)}</div>
    <div><strong>NIT / CC:</strong> ${escapeHtml((cliente && cliente.nit) || "—")}</div>
    <div><strong>Dirección:</strong> ${escapeHtml((cliente && cliente.direccion) || "—")}</div>
    <div><strong>Teléfono:</strong> ${escapeHtml((cliente && cliente.telefono) || "—")}</div>
    ${cliente && cliente.correo ? `<div><strong>Correo:</strong> ${escapeHtml(cliente.correo)}</div>` : "<div></div>"}
    <div>${venta.referencia ? `<strong>Orden/Ref.:</strong> ${escapeHtml(venta.referencia)}` : ""}${venta.vendedorNombre ? ` &nbsp; <strong>Vendedor:</strong> ${escapeHtml(venta.vendedorNombre)}` : ""}</div>
  </div>
  <table class="items">
    <thead><tr><th>#</th><th>Código</th><th>Descripción</th><th class="r">Cant.</th><th class="r">Vr. unitario</th><th class="r">Desc.</th><th class="r">IVA</th><th class="r">Valor</th></tr></thead>
    <tbody>${filas}</tbody>
  </table>
  <table class="tot">
    <tr><td>Subtotal</td><td class="r">${formatCOP(bruto)}</td></tr>
    ${venta.descuentoLineas ? `<tr><td>Descuentos</td><td class="r">-${formatCOP(venta.descuentoLineas)}</td></tr>` : ""}
    <tr><td>Base gravable</td><td class="r">${formatCOP(venta.subtotal)}</td></tr>
    ${tarifas}
    <tr class="g"><td>TOTAL</td><td class="r">${formatCOP(venta.total)}</td></tr>
  </table>
  <div class="letras">Son: ${escapeHtml(numeroALetras(venta.total))}</div>
  <div class="obs"><strong>Observaciones:</strong> ${escapeHtml(venta.observaciones || "")}${t.piePersonalizado ? `\n${escapeHtml(t.piePersonalizado)}` : ""}</div>
  <div class="firmas"><div>Elaboró${venta.vendedorNombre ? `: ${escapeHtml(venta.vendedorNombre)}` : ""}</div><div>Recibí conforme (firma, nombre y fecha)</div></div>
  <div class="legal">Representación gráfica generada por el sistema · No incluye validación ni CUFE de la DIAN.</div>
  ${auto ? `<script>window.onload = function(){ setTimeout(function(){ window.print(); }, 350); };</script>` : ""}
</body></html>`;
}

function FacturaCartaVista({ venta, empresa, plantilla, clientes, notify, onClose }) {
  const cliente = (clientes || []).find((c) => c.id === venta.clienteId);
  const html = useMemo(() => buildFacturaCartaHtml({ venta, empresa, plantilla, cliente, auto: false }), [venta, empresa, plantilla, cliente]);
  function abrirParaImprimir() {
    try {
      const h = buildFacturaCartaHtml({ venta, empresa, plantilla, cliente, auto: true });
      const url = URL.createObjectURL(new Blob([h], { type: "text/html;charset=utf-8" }));
      const w = window.open(url, "_blank");
      if (!w) notify("El navegador bloqueó la ventana. Usa 'Descargar' y ábrelo desde tus descargas.", "error");
    } catch (e) { notify("No se pudo abrir la factura para imprimir", "error"); }
  }
  function descargar() {
    try {
      const h = buildFacturaCartaHtml({ venta, empresa, plantilla, cliente, auto: true });
      const url = URL.createObjectURL(new Blob([h], { type: "text/html;charset=utf-8" }));
      const a = document.createElement("a");
      a.href = url; a.download = `factura-${venta.numero}.html`;
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (e) { notify("No se pudo generar el archivo", "error"); }
  }
  return (
    <div className="srtf-modal-backdrop">
      <div className="srtf-modal" style={{ maxWidth: 860 }}>
        <iframe title="Factura" srcDoc={html} style={{ width: "100%", height: "62vh", border: "1px solid #D8DEE2", borderRadius: 6, background: "#fff" }} />
        <p className="srtf-hint">En el cuadro de impresión elige <strong>Guardar como PDF</strong> para enviarla al cliente.</p>
        <div className="srtf-modal-actions">
          <button className="srtf-btn-secondary" onClick={onClose}>Cerrar</button>
          <button className="srtf-btn-secondary" onClick={descargar}>⬇ Descargar</button>
          <button className="srtf-btn-primary" onClick={abrirParaImprimir}>🖨 Imprimir / PDF</button>
        </div>
      </div>
    </div>
  );
}

function escapeHtml(s) {
  return String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

function buildReciboHtml({ venta, empresa, plantilla, titulo }) {
  const emp = empresa || EMPRESA_DEFAULT;
  const t = plantilla || PLANTILLA_DEFAULT;
  const filas = venta.items.map((i) => `
    <div class="item">
      <div class="nombre">${escapeHtml(i.nombre)}</div>
      <div class="row"><span>${i.cantidad} x ${formatCOP(i.precio)}</span><span>${formatCOP(i.cantidad * i.precio)}</span></div>
    </div>`).join("");

  return `<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8" />
<title>${escapeHtml(titulo || "Factura de venta")} ${escapeHtml(venta.numero)}</title>
<style>
  @page { size: 80mm auto; margin: 4mm; }
  body { font-family: ui-monospace, "SFMono-Regular", Consolas, "Liberation Mono", Menlo, monospace; font-size:12px; color:#182228; width:302px; max-width:100%; margin:0 auto; padding:14px 12px; }
  .empresa { text-align:center; font-size:15px; font-weight:800; text-transform:uppercase; letter-spacing:.5px; }
  .sub { text-align:center; font-size:11px; color:#55636B; }
  .divider { border-top:1px dashed #A9B3B9; margin:8px 0; }
  .titulo { text-align:center; font-weight:700; font-size:12px; letter-spacing:1px; margin-bottom:4px; }
  .row { display:flex; justify-content:space-between; gap:8px; }
  .item { margin-bottom:4px; }
  .nombre { font-weight:600; }
  .total { font-weight:800; font-size:14px; margin-top:2px; }
  .pie { text-align:center; font-style:italic; margin-top:4px; }
  .legal { text-align:center; font-size:9.5px; color:#8894A0; margin-top:8px; }
</style>
</head>
<body>
  <div class="empresa">${escapeHtml(emp.nombre || "Mi empresa")}</div>
  ${t.mostrarDireccion && emp.direccion ? `<div class="sub">${escapeHtml(emp.direccion)}</div>` : ""}
  ${t.mostrarNit && emp.nit ? `<div class="sub">NIT ${escapeHtml(emp.nit)}</div>` : ""}
  ${t.mostrarResponsabilidad && emp.responsabilidadTributaria ? `<div class="sub">${escapeHtml(emp.responsabilidadTributaria)}</div>` : ""}
  ${t.mostrarCorreo && emp.correo ? `<div class="sub">${escapeHtml(emp.correo)}</div>` : ""}
  <div class="divider"></div>
  <div class="titulo">${escapeHtml(titulo || "FACTURA DE VENTA")}</div>
  <div class="row"><span>No.</span><span>${escapeHtml(venta.numero)}</span></div>
  <div class="row"><span>Fecha</span><span>${escapeHtml(fmtDate(venta.fecha))} ${escapeHtml(venta.hora)}</span></div>
  <div class="row"><span>Cliente</span><span>${escapeHtml(venta.clienteNombre)}</span></div>
  <div class="row"><span>Pago</span><span>${escapeHtml(labelPago(venta.metodoPago))}</span></div>
  <div class="divider"></div>
  ${filas}
  <div class="divider"></div>
  <div class="row"><span>Subtotal</span><span>${formatCOP(venta.subtotal)}</span></div>
  <div class="row"><span>Descuento</span><span>-${formatCOP(venta.descuento)}</span></div>
  <div class="row total"><span>TOTAL</span><span>${formatCOP(venta.total)}</span></div>
  <div class="divider"></div>
  ${t.piePersonalizado ? `<div class="pie">${escapeHtml(t.piePersonalizado)}</div>` : ""}
  <div class="legal">Documento generado por el sistema · No constituye factura electrónica DIAN.</div>
  <script>window.onload = function(){ setTimeout(function(){ window.print(); }, 350); };</script>
</body>
</html>`;
}

function descargarRecibo(venta, empresa, plantilla, titulo, notify) {
  try {
    const html = buildReciboHtml({ venta, empresa, plantilla, titulo });
    const blob = new Blob([html], { type: "text/html;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `recibo-${venta.numero}.html`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  } catch (e) {
    if (notify) notify("No se pudo generar el archivo del recibo", "error");
  }
}

function FacturaVista({ venta, empresa, plantilla, titulo, notify, onClose }) {
  return (
    <div className="srtf-modal-backdrop">
      <div className="srtf-modal">
        <div id="srtf-print-area">
          <TirillaRecibo venta={venta} empresa={empresa} plantilla={plantilla} titulo={titulo} />
        </div>

        <p className="srtf-hint srtf-noprint">
          Si el botón "Imprimir aquí" no abre nada, usa <strong>"Descargar recibo"</strong>: se guarda un archivo que abres en tu navegador (fuera de esta ventana de Claude) y ahí sí se abre el cuadro de impresión automáticamente — desde ese cuadro puedes imprimir o elegir <strong>Guardar como PDF</strong>.
        </p>
        <div className="srtf-modal-actions srtf-noprint">
          <button className="srtf-btn-secondary" onClick={onClose}>Cerrar</button>
          <button className="srtf-btn-secondary" onClick={() => window.print()}>🖨 Imprimir aquí</button>
          <button className="srtf-btn-primary" onClick={() => descargarRecibo(venta, empresa, plantilla, titulo, notify)}>⬇ Descargar recibo</button>
        </div>
      </div>
    </div>
  );
}

function TirillaRecibo({ venta, empresa, plantilla, titulo }) {
  const emp = empresa || EMPRESA_DEFAULT;
  const t = plantilla || PLANTILLA_DEFAULT;
  return (
    <div className="srtf-tirilla">
      <div className="srtf-tirilla-empresa">{emp.nombre || "Mi empresa"}</div>
      {t.mostrarDireccion && emp.direccion && <div className="srtf-tirilla-sub">{emp.direccion}</div>}
      {t.mostrarNit && emp.nit && <div className="srtf-tirilla-sub">NIT {emp.nit}</div>}
      {t.mostrarResponsabilidad && emp.responsabilidadTributaria && <div className="srtf-tirilla-sub">{emp.responsabilidadTributaria}</div>}
      {t.mostrarCorreo && emp.correo && <div className="srtf-tirilla-sub">{emp.correo}</div>}

      <div className="srtf-tirilla-divider" />
      <div className="srtf-tirilla-titulo">{titulo || "FACTURA DE VENTA"}</div>
      <div className="srtf-tirilla-row"><span>No.</span><span>{venta.numero}</span></div>
      <div className="srtf-tirilla-row"><span>Fecha</span><span>{fmtDate(venta.fecha)} {venta.hora}</span></div>
      <div className="srtf-tirilla-row"><span>Cliente</span><span>{venta.clienteNombre}</span></div>
      <div className="srtf-tirilla-row"><span>Pago</span><span>{labelPago(venta.metodoPago)}</span></div>

      <div className="srtf-tirilla-divider" />
      {venta.items.map((i, idx) => (
        <div key={idx} className="srtf-tirilla-item">
          <div className="srtf-tirilla-item-nombre">{i.nombre}</div>
          <div className="srtf-tirilla-row">
            <span>{i.cantidad} x {formatCOP(i.precio)}</span>
            <span>{formatCOP(i.cantidad * i.precio)}</span>
          </div>
        </div>
      ))}

      <div className="srtf-tirilla-divider" />
      <div className="srtf-tirilla-row"><span>Subtotal</span><span>{formatCOP(venta.subtotal)}</span></div>
      <div className="srtf-tirilla-row"><span>Descuento</span><span>-{formatCOP(venta.descuento)}</span></div>
      <div className="srtf-tirilla-row srtf-tirilla-total"><span>TOTAL</span><span>{formatCOP(venta.total)}</span></div>
      {venta.valorRecibido != null && (
        <>
          <div className="srtf-tirilla-row"><span>Recibido</span><span>{formatCOP(venta.valorRecibido)}</span></div>
          <div className="srtf-tirilla-row"><span>Cambio</span><span>{formatCOP(venta.cambio)}</span></div>
        </>
      )}

      <div className="srtf-tirilla-divider" />
      {t.piePersonalizado && <div className="srtf-tirilla-pie">{t.piePersonalizado}</div>}
      <div className="srtf-tirilla-legal">Documento generado por el sistema · No constituye factura electrónica DIAN.</div>
    </div>
  );
}

function FacturaVentaForm({ venta, productos, clientes, onCancel, onSave }) {
  const [clienteId, setClienteId] = useState(venta.clienteId);
  const [metodoPago, setMetodoPago] = useState(venta.metodoPago);
  const [descuento, setDescuento] = useState(venta.descuento);
  const [items, setItems] = useState(venta.items.map((i) => ({ ...i })));
  const [search, setSearch] = useState("");

  const matches = useMemo(() => {
    if (!search.trim()) return [];
    const s = search.toLowerCase();
    return productos.filter((p) => p.nombre.toLowerCase().includes(s) || p.codigo.toLowerCase().includes(s)).slice(0, 6);
  }, [search, productos]);

  function addItem(p) {
    setItems((its) => {
      const ex = its.find((i) => i.productoId === p.id);
      if (ex) return its.map((i) => (i.productoId === p.id ? { ...i, cantidad: i.cantidad + 1 } : i));
      return [...its, { productoId: p.id, nombre: p.nombre, codigo: p.codigo, cantidad: 1, precio: p.precio }];
    });
    setSearch("");
  }

  function updateItem(id, field, value) {
    setItems((its) => its.map((i) => (i.productoId === id ? { ...i, [field]: Number(value) } : i)));
  }

  function removeItem(id) { setItems((its) => its.filter((i) => i.productoId !== id)); }

  const subtotal = items.reduce((s, i) => s + i.precio * i.cantidad, 0);
  const total = Math.max(0, subtotal - Number(descuento || 0));

  function submit() {
    if (items.length === 0) return;
    const cliente = clientes.find((c) => c.id === clienteId);
    onSave({
      ...venta,
      clienteId,
      clienteNombre: cliente ? cliente.nombre : venta.clienteNombre,
      items,
      subtotal,
      descuento: Number(descuento || 0),
      total,
      metodoPago,
    });
  }

  return (
    <div className="srtf-modal-backdrop">
      <div className="srtf-modal wide">
        <h3>Editar factura {venta.numero}</h3>
        <div className="srtf-formgrid">
          <div>
            <label className="srtf-label">Cliente</label>
            <select className="srtf-input" value={clienteId} onChange={(e) => setClienteId(e.target.value)}>
              {clientes.map((c) => <option key={c.id} value={c.id}>{c.nombre}</option>)}
            </select>
          </div>
          <div>
            <label className="srtf-label">Método de pago</label>
            <select className="srtf-input" value={metodoPago} onChange={(e) => setMetodoPago(e.target.value)}>
              <option value="efectivo">Efectivo</option>
              <option value="transferencia">Transferencia</option>
              <option value="credito">Crédito (cartera)</option>
            </select>
          </div>
          <div>
            <label className="srtf-label">Descuento (COP)</label>
            <input className="srtf-input" type="number" min="0" value={descuento} onChange={(e) => setDescuento(e.target.value)} />
          </div>
        </div>

        <label className="srtf-label">Agregar producto</label>
        <input className="srtf-input" placeholder="Buscar producto…" value={search} onChange={(e) => setSearch(e.target.value)} />
        {matches.length > 0 && (
          <div className="srtf-suggest">
            {matches.map((p) => (
              <button key={p.id} className="srtf-suggest-item" onClick={() => addItem(p)}>
                <div className="srtf-row-title">{p.nombre}</div>
                <div className="srtf-row-sub">{p.codigo}</div>
              </button>
            ))}
          </div>
        )}

        <table className="srtf-table">
          <thead><tr><th>Producto</th><th>Cant.</th><th>Precio</th><th>Subtotal</th><th></th></tr></thead>
          <tbody>
            {items.map((i) => (
              <tr key={i.productoId}>
                <td>{i.nombre}</td>
                <td><input type="number" min="0.001" step="any" className="srtf-input-qty" value={i.cantidad} onChange={(e) => updateItem(i.productoId, "cantidad", e.target.value)} /></td>
                <td><input type="number" min="0" className="srtf-input-qty" value={i.precio} onChange={(e) => updateItem(i.productoId, "precio", e.target.value)} /></td>
                <td>{formatCOP(i.cantidad * i.precio)}</td>
                <td><button className="srtf-icon-btn" onClick={() => removeItem(i.productoId)}>✕</button></td>
              </tr>
            ))}
            {items.length === 0 && <tr><td colSpan={5} className="srtf-empty">La factura debe tener al menos un producto.</td></tr>}
          </tbody>
        </table>

        <div className="srtf-summary-total"><span>Total</span><span>{formatCOP(total)}</span></div>
        <p className="srtf-hint">El inventario se ajusta automáticamente según la diferencia entre las cantidades anteriores y las nuevas.</p>
        <div className="srtf-modal-actions">
          <button className="srtf-btn-secondary" onClick={onCancel}>Cancelar</button>
          <button className="srtf-btn-primary" onClick={submit}>Guardar cambios</button>
        </div>
      </div>
    </div>
  );
}

/* =========================== DEVOLUCIONES =========================== */
function Devoluciones({ ventas, persistVentas, productos, persistProductos, devoluciones, persistDevoluciones, siguienteNumero, notify }) {
  const [numeroBusqueda, setNumeroBusqueda] = useState("");
  const [ventaSel, setVentaSel] = useState(null);
  const [cantidades, setCantidades] = useState({});
  const [motivo, setMotivo] = useState("Producto defectuoso");
  const [editando, setEditando] = useState(null); // { dev, cantidades, motivo }
  const [confirmDeleteId, setConfirmDeleteId] = useState(null);
  const [verTodas, setVerTodas] = useState(false);
  const MOTIVOS = ["Producto defectuoso", "Cambio por otro producto", "Error de facturación", "Cliente no lo requiere", "Otro"];

  // unidades ya devueltas de una factura, por producto (se puede excluir una devolución, la que se está editando)
  function yaDevuelto(ventaId, productoId, excluirId) {
    return devoluciones.filter((d) => d.ventaId === ventaId && d.id !== excluirId)
      .reduce((s, d) => s + d.items.filter((i) => i.productoId === productoId).reduce((s2, i) => s2 + (Number(i.cantidad) || 0), 0), 0);
  }

  function buscar() {
    const v = ventas.find((v) => v.numero.toLowerCase() === numeroBusqueda.trim().toLowerCase());
    if (!v) { notify("No se encontró una factura con ese número", "error"); setVentaSel(null); return; }
    setVentaSel(v);
    setCantidades({});
  }

  const totalDevolucion = ventaSel
    ? ventaSel.items.reduce((s, i) => s + (cantidades[i.productoId] || 0) * i.precio, 0)
    : 0;

  function confirmarDevolucion() {
    if (!ventaSel) return;
    const items = ventaSel.items
      .map((i) => ({ ...i, cantidad: cantidades[i.productoId] || 0 }))
      .filter((i) => i.cantidad > 0);
    if (items.length === 0) { notify("Indica al menos una cantidad a devolver", "error"); return; }
    for (const it of items) {
      const original = ventaSel.items.find((i) => i.productoId === it.productoId);
      const disponible = original.cantidad - yaDevuelto(ventaSel.id, it.productoId);
      if (it.cantidad > disponible) { notify(`De ${it.nombre} solo quedan ${disponible} unidades por devolver en esta factura`, "error"); return; }
    }
    const dev = {
      id: uid(),
      numero: siguienteNumero("devoluciones"),
      fecha: todayISO(),
      ventaId: ventaSel.id,
      ventaNumero: ventaSel.numero,
      items,
      total: totalDevolucion,
      motivo,
    };
    persistDevoluciones([...devoluciones, dev]);
    const next = productos.map((p) => {
      const it = items.find((i) => i.productoId === p.id);
      return it ? { ...p, stock: p.stock + it.cantidad } : p;
    });
    persistProductos(next);
    notify(`Devolución ${dev.numero} registrada por ${formatCOP(totalDevolucion)}`);
    setVentaSel(null);
    setNumeroBusqueda("");
    setCantidades({});
  }

  function abrirEdicion(d) {
    const venta = ventas.find((v) => v.id === d.ventaId);
    const cant = {};
    for (const i of d.items) cant[i.productoId] = Number(i.cantidad) || 0;
    // se pueden agregar otros renglones de la factura original que antes no se devolvieron
    const renglones = venta ? venta.items : d.items;
    setEditando({ dev: d, venta, renglones, cantidades: cant, motivo: d.motivo });
    setConfirmDeleteId(null);
  }

  // Cambio de existencias que provoca pasar de las cantidades viejas a las nuevas. Devolver suma stock; quitar la devolución lo resta.
  function ajustarStock(deltas) {
    for (const [pid, delta] of deltas) {
      if (delta >= 0) continue;
      const p = productos.find((x) => x.id === pid);
      if (p && Number(p.stock) + delta < 0) return `No se puede: de "${p.nombre}" ya se vendió parte de lo devuelto (en inventario hay ${p.stock} y se necesitan descontar ${-delta}).`;
    }
    persistProductos(productos.map((p) => (deltas.has(p.id) ? { ...p, stock: Number(p.stock) + deltas.get(p.id) } : p)));
    return null;
  }

  function guardarEdicion() {
    const { dev, renglones, cantidades: cant, motivo: mot } = editando;
    const items = [];
    for (const r of renglones) {
      const q = Number(cant[r.productoId]) || 0;
      if (q <= 0) continue;
      const maxQ = (editando.venta ? r.cantidad : q) - yaDevuelto(dev.ventaId, r.productoId, dev.id);
      if (q > maxQ) { notify(`De ${r.nombre} solo se pueden devolver ${maxQ} unidades en esta factura`, "error"); return; }
      items.push({ ...r, cantidad: q });
    }
    if (!items.length) { notify("Una devolución necesita al menos un producto. Si quieres quitarla por completo, elimínala.", "error"); return; }
    const deltas = new Map();
    for (const i of dev.items) deltas.set(i.productoId, (deltas.get(i.productoId) || 0) - (Number(i.cantidad) || 0));
    for (const i of items) deltas.set(i.productoId, (deltas.get(i.productoId) || 0) + i.cantidad);
    const err = ajustarStock(deltas);
    if (err) { notify(err, "error"); return; }
    const total = items.reduce((s, i) => s + i.cantidad * i.precio, 0);
    persistDevoluciones(devoluciones.map((d) => (d.id === dev.id ? { ...d, items, total, motivo: mot, editada: true } : d)));
    notify(`Devolución ${dev.numero} actualizada: ${formatCOP(total)}`);
    setEditando(null);
  }

  function eliminar(d) {
    const deltas = new Map();
    for (const i of d.items) deltas.set(i.productoId, (deltas.get(i.productoId) || 0) - (Number(i.cantidad) || 0));
    const err = ajustarStock(deltas);
    if (err) { notify(err, "error"); setConfirmDeleteId(null); return; }
    persistDevoluciones(devoluciones.filter((x) => x.id !== d.id));
    notify(`Devolución ${d.numero} eliminada y existencias descontadas de nuevo`);
    setConfirmDeleteId(null);
  }

  const ordenadas = [...devoluciones].sort((a, b) => (a.fecha < b.fecha ? 1 : a.fecha > b.fecha ? -1 : a.numero < b.numero ? 1 : -1));
  const recientes = verTodas ? ordenadas : ordenadas.slice(0, 10);

  return (
    <div>
      <PageHeader title="Devoluciones" subtitle="Busca la factura original por número para procesar la devolución" />
      <div className="srtf-card">
        <div className="srtf-inline-form">
          <input
            className="srtf-input"
            placeholder="Número de factura, ej: FV-000001"
            value={numeroBusqueda}
            onChange={(e) => setNumeroBusqueda(e.target.value)}
            onKeyDown={(e) => e.key === "Enter" && buscar()}
          />
          <button className="srtf-btn-secondary" onClick={buscar}>Buscar</button>
        </div>

        {ventaSel && (
          <div style={{ marginTop: 16 }}>
            <div className="srtf-row-sub">{ventaSel.clienteNombre} · {fmtDate(ventaSel.fecha)} · Pago: {labelPago(ventaSel.metodoPago)}</div>
            <table className="srtf-table">
              <thead><tr><th>Producto</th><th>Facturado</th><th>Ya devuelto</th><th>Precio</th><th>Cant. a devolver</th></tr></thead>
              <tbody>
                {ventaSel.items.map((i) => {
                  const ya = yaDevuelto(ventaSel.id, i.productoId);
                  return (
                    <tr key={i.productoId}>
                      <td>{i.nombre}</td>
                      <td>{i.cantidad}</td>
                      <td>{ya || "—"}</td>
                      <td>{formatCOP(i.precio)}</td>
                      <td>
                        <input
                          type="number" min="0" max={i.cantidad - ya}
                          className="srtf-input-qty"
                          value={cantidades[i.productoId] || 0}
                          onChange={(e) => setCantidades((c) => ({ ...c, [i.productoId]: Number(e.target.value) }))}
                        />
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>

            <label className="srtf-label">Motivo</label>
            <select className="srtf-input" value={motivo} onChange={(e) => setMotivo(e.target.value)}>
              {MOTIVOS.map((m) => <option key={m}>{m}</option>)}
            </select>

            <div className="srtf-summary-total"><span>Total a devolver</span><span>{formatCOP(totalDevolucion)}</span></div>
            <button className="srtf-btn-primary" onClick={confirmarDevolucion}>Confirmar devolución</button>
          </div>
        )}
      </div>

      {editando && (
        <div className="srtf-card" style={{ borderColor: "#2563EB" }}>
          <h3>Modificar devolución {editando.dev.numero} <span className="srtf-row-sub">factura {editando.dev.ventaNumero}</span></h3>
          {!editando.venta && <div className="srtf-hint">La factura original ya no existe: solo puedes reducir cantidades.</div>}
          <table className="srtf-table">
            <thead><tr><th>Producto</th><th>Facturado</th><th>Devuelto en otras</th><th>Precio</th><th>Cant. a devolver</th></tr></thead>
            <tbody>
              {editando.renglones.map((r) => {
                const otras = yaDevuelto(editando.dev.ventaId, r.productoId, editando.dev.id);
                const tope = editando.venta ? r.cantidad - otras : (editando.cantidades[r.productoId] || 0);
                return (
                  <tr key={r.productoId}>
                    <td>{r.nombre}</td>
                    <td>{editando.venta ? r.cantidad : "—"}</td>
                    <td>{otras || "—"}</td>
                    <td>{formatCOP(r.precio)}</td>
                    <td>
                      <input type="number" min="0" max={tope} className="srtf-input-qty" value={editando.cantidades[r.productoId] || 0}
                        onChange={(e) => setEditando((s) => ({ ...s, cantidades: { ...s.cantidades, [r.productoId]: Number(e.target.value) } }))} />
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
          <label className="srtf-label">Motivo</label>
          <select className="srtf-input" value={editando.motivo} onChange={(e) => setEditando((s) => ({ ...s, motivo: e.target.value }))}>
            {[...new Set([...MOTIVOS, editando.motivo])].map((m) => <option key={m}>{m}</option>)}
          </select>
          <div className="srtf-summary-total"><span>Nuevo total devuelto</span><span>{formatCOP(editando.renglones.reduce((s, r) => s + (editando.cantidades[r.productoId] || 0) * r.precio, 0))}</span></div>
          <div style={{ display: "flex", gap: 8 }}>
            <button className="srtf-btn-primary" onClick={guardarEdicion}>Guardar cambios</button>
            <button className="srtf-btn-secondary" onClick={() => setEditando(null)}>Cancelar</button>
          </div>
          <div className="srtf-hint" style={{ marginTop: 6 }}>Las existencias se ajustan solas por la diferencia entre lo anterior y lo nuevo.</div>
        </div>
      )}

      <div className="srtf-card">
        <h3>{verTodas ? "Todas las devoluciones" : "Devoluciones recientes"}</h3>
        {recientes.length === 0 && <p className="srtf-empty">No se han registrado devoluciones.</p>}
        {recientes.map((d) => (
          <div key={d.id} className="srtf-row">
            <div>
              <div className="srtf-row-title">{d.numero} <span className="srtf-row-sub">ref. {d.ventaNumero}{d.editada ? " · modificada" : ""}</span></div>
              <div className="srtf-row-sub">{fmtDate(d.fecha)} · {d.motivo}</div>
            </div>
            <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
              <div className="srtf-row-value">{formatCOP(d.total)}</div>
              {confirmDeleteId === d.id ? (
                <>
                  <span style={{ fontSize: 12.5 }}>¿Eliminar y descontar las existencias?</span>
                  <button className="srtf-btn-primary" onClick={() => eliminar(d)}>Sí, eliminar</button>
                  <button className="srtf-btn-secondary" onClick={() => setConfirmDeleteId(null)}>No</button>
                </>
              ) : (
                <>
                  <button className="srtf-linklike" onClick={() => abrirEdicion(d)}>Modificar</button>
                  <button className="srtf-linklike" style={{ color: "#C0432F" }} onClick={() => { setConfirmDeleteId(d.id); setEditando(null); }}>Eliminar</button>
                </>
              )}
            </div>
          </div>
        ))}
        {ordenadas.length > 10 && <button className="srtf-linklike" onClick={() => setVerTodas((v) => !v)}>{verTodas ? "Ver solo las recientes" : `Ver todas (${ordenadas.length})`}</button>}
      </div>
    </div>
  );
}

function labelPago(m) {
  return m === "credito" ? "Crédito" : m === "transferencia" ? "Transferencia" : "Efectivo";
}

/* =========================== CAJA: APERTURA Y CIERRE DE TURNO =========================== */

function ahoraLocal() {
  const d = new Date();
  return { fecha: todayISO(), hora: d.toTimeString().slice(0, 5) };
}

/* Suma lo que pasó en un turno. Las ventas se ubican por fecha y hora; recibos, egresos y devoluciones
   solo guardan la fecha, así que entran por rango de días (con un turno por día no hay confusión). */
function resumenTurno(turno, { ventas, recibos, egresos, devoluciones }) {
  const ini = turno.abiertaFecha + " " + turno.abiertaHora;
  const fin = turno.cerradaFecha ? turno.cerradaFecha + " " + turno.cerradaHora : "9999-12-31 99:99";
  const desde = turno.abiertaFecha, hasta = turno.cerradaFecha || "9999-12-31";
  const r = { ventasEfectivo: 0, ventasTransferencia: 0, ventasCredito: 0, nVentas: 0, recibosEfectivo: 0, recibosTransferencia: 0, egresosEfectivo: 0, devolucionesEfectivo: 0 };
  for (const v of ventas) {
    if (v.importado) continue;
    const k = v.fecha + " " + (v.hora || "00:00");
    if (k < ini || k > fin) continue;
    r.nVentas++;
    if (v.metodoPago === "credito") r.ventasCredito += v.total;
    else if (v.metodoPago === "transferencia") r.ventasTransferencia += v.total;
    else r.ventasEfectivo += v.total;
  }
  for (const x of recibos || []) {
    if (x.fecha < desde || x.fecha > hasta) continue;
    if (x.metodo === "transferencia" || x.metodo === "cheque") r.recibosTransferencia += Number(x.valor) || 0; else r.recibosEfectivo += Number(x.valor) || 0;
  }
  for (const e of egresos || []) {
    if (e.fecha < desde || e.fecha > hasta) continue;
    if (!e.metodo || e.metodo === "efectivo") r.egresosEfectivo += Number(e.valor) || 0;
  }
  const ventaPorId = new Map(ventas.map((v) => [v.id, v]));
  for (const d of devoluciones || []) {
    if (d.fecha < desde || d.fecha > hasta) continue;
    const v = ventaPorId.get(d.ventaId);
    if (v && v.metodoPago !== "credito" && v.metodoPago !== "transferencia") r.devolucionesEfectivo += Number(d.total) || 0;
  }
  r.esperado = (Number(turno.base) || 0) + r.ventasEfectivo + r.recibosEfectivo - r.egresosEfectivo - r.devolucionesEfectivo;
  return r;
}

function descargarCierre(turno, empresa) {
  const c = turno.cierre;
  const fila = (a, b, fuerte) => `<tr${fuerte ? ' class="t"' : ""}><td>${escapeHtml(a)}</td><td style="text-align:right">${escapeHtml(b)}</td></tr>`;
  const html = `<!doctype html><html><head><meta charset="utf-8"><title>Cierre de caja ${escapeHtml(turno.cerradaFecha || "")}</title>
<style>body{font-family:Arial,sans-serif;max-width:420px;margin:24px auto;color:#182228;font-size:13px}h1{font-size:17px;margin:0}table{width:100%;border-collapse:collapse;margin-top:12px}td{padding:6px 4px;border-bottom:1px solid #e3e7ea}tr.t td{font-weight:700;border-top:2px solid #182228}.s{color:#667}</style></head><body>
<h1>${escapeHtml((empresa && empresa.nombre) || "Cierre de caja")}</h1><div class="s">Cierre de caja · ${escapeHtml(fmtDate(turno.cerradaFecha))} ${escapeHtml(turno.cerradaHora || "")}</div>
<div class="s">Abierta: ${escapeHtml(fmtDate(turno.abiertaFecha))} ${escapeHtml(turno.abiertaHora)} por ${escapeHtml(turno.abiertaPor || "—")} · Cerrada por ${escapeHtml(turno.cerradaPor || "—")}</div>
<table>${fila("Base inicial", formatCOP(turno.base))}${fila("+ Ventas en efectivo (" + c.nVentas + " facturas en total)", formatCOP(c.ventasEfectivo))}${fila("+ Recibos de caja en efectivo", formatCOP(c.recibosEfectivo))}
${fila("− Egresos en efectivo", formatCOP(c.egresosEfectivo))}${fila("− Devoluciones en efectivo", formatCOP(c.devolucionesEfectivo))}${fila("Efectivo esperado", formatCOP(c.esperado), true)}
${fila("Efectivo contado", formatCOP(c.contado), true)}${fila(c.diferencia === 0 ? "Diferencia" : c.diferencia > 0 ? "Sobrante" : "Faltante", formatCOP(Math.abs(c.diferencia)), true)}</table>
<table>${fila("Ventas por transferencia (no entran a caja)", formatCOP(c.ventasTransferencia))}${fila("Ventas a crédito (no entran a caja)", formatCOP(c.ventasCredito))}${fila("Recibos por transferencia", formatCOP(c.recibosTransferencia))}</table>
${turno.observaciones ? `<p><strong>Observaciones:</strong> ${escapeHtml(turno.observaciones)}</p>` : ""}
<p style="margin-top:48px">______________________________<br>Firma de quien cierra</p>
<script>window.onload = function(){ setTimeout(function(){ window.print(); }, 350); };</script></body></html>`;
  const blob = new Blob([html], { type: "text/html;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = `cierre-de-caja-${turno.cerradaFecha || todayISO()}.html`;
  document.body.appendChild(a); a.click(); document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

function CajaTurno({ cajas, persistCajas, ventas, recibos, egresos, devoluciones, empresa, vendedorActual, notify }) {
  const [base, setBase] = useState("");
  const [cerrando, setCerrando] = useState(false);
  const [contado, setContado] = useState("");
  const [obs, setObs] = useState("");
  const [verHistorial, setVerHistorial] = useState(false);
  const [expandido, setExpandido] = useState(() => { try { return localStorage.getItem("srtf-panel-caja") !== "0"; } catch (e) { return true; } });
  function alternarPanel() {
    setExpandido((v) => { const n = !v; try { localStorage.setItem("srtf-panel-caja", n ? "1" : "0"); } catch (e) { /* sin almacenamiento: solo en memoria */ } return n; });
  }

  const abierta = useMemo(() => [...cajas].reverse().find((t) => t.estado === "abierta") || null, [cajas]);
  const datos = { ventas, recibos, egresos, devoluciones };
  const res = useMemo(() => (abierta ? resumenTurno(abierta, datos) : null), [abierta, ventas, recibos, egresos, devoluciones]);
  const cerradas = useMemo(() => cajas.filter((t) => t.estado === "cerrada").reverse(), [cajas]);
  const quien = vendedorActual ? vendedorActual.nombre : "";

  function abrir() {
    const b = Number(base);
    if (base === "" || isNaN(b) || b < 0) { notify("Indica con cuánto dinero inicia la caja (puede ser 0)", "error"); return; }
    const t = ahoraLocal();
    persistCajas([...cajas, { id: uid(), estado: "abierta", abiertaFecha: t.fecha, abiertaHora: t.hora, base: b, abiertaPor: quien }]);
    setBase("");
    notify(`Caja abierta con base de ${formatCOP(b)}`);
  }

  const dif = contado === "" || !res ? null : Number(contado) - res.esperado;

  function cerrar() {
    if (contado === "" || isNaN(Number(contado)) || Number(contado) < 0) { notify("Indica el efectivo que contaste en la caja", "error"); return; }
    const t = ahoraLocal();
    const turno = { ...abierta, estado: "cerrada", cerradaFecha: t.fecha, cerradaHora: t.hora, cerradaPor: quien, observaciones: obs.trim() };
    const final = resumenTurno(turno, datos);
    const cierre = { ...final, contado: Number(contado), diferencia: Number(contado) - final.esperado };
    persistCajas(cajas.map((x) => (x.id === abierta.id ? { ...turno, cierre } : x)));
    setCerrando(false); setContado(""); setObs("");
    notify(cierre.diferencia === 0 ? "Caja cerrada: cuadra exacta" : `Caja cerrada con ${cierre.diferencia > 0 ? "sobrante" : "faltante"} de ${formatCOP(Math.abs(cierre.diferencia))}`);
  }

  const lin = (a, b, signo, fuerte) => (
    <div style={{ display: "flex", justifyContent: "space-between", padding: "5px 0", borderBottom: "1px solid #EEF1F2", fontWeight: fuerte ? 700 : 400, fontSize: 13.5 }}>
      <span>{signo ? signo + " " : ""}{a}</span><span>{formatCOP(b)}</span>
    </div>
  );

  const vencida = abierta && abierta.abiertaFecha !== todayISO();
  return (
    <div className="srtf-card">
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
        <div style={{ fontSize: 13.5, minWidth: 0 }}>
          <strong>Turno de caja</strong>{" "}
          <span style={{ color: vencida ? "#C0432F" : "#5F717C" }}>
            {abierta && res ? `· abierta desde ${fmtDate(abierta.abiertaFecha)} ${abierta.abiertaHora} · efectivo esperado ${formatCOP(res.esperado)}${vencida ? " · sin cerrar del día anterior" : ""}` : "· cerrada"}
          </span>
        </div>
        <button className="srtf-linklike" onClick={alternarPanel} aria-expanded={expandido}>{expandido ? "▲ Minimizar" : "▼ Expandir"}</button>
      </div>
      {expandido && (
      <div style={{ marginTop: 10 }}>
      {!abierta && (
        <div>
          <h3>La caja está cerrada</h3>
          <p className="srtf-hint">Antes de cobrar, indica con cuánto dinero en efectivo inicia la caja hoy. Al final del día cierras y la app compara lo esperado contra lo que cuentes.</p>
          <div className="srtf-inline-form">
            <input className="srtf-input" type="number" min="0" placeholder="Base inicial, ej: 200000" value={base} onChange={(e) => setBase(e.target.value)} onKeyDown={(e) => e.key === "Enter" && abrir()} style={{ maxWidth: 240 }} />
            <button className="srtf-btn-primary" onClick={abrir}>Abrir caja</button>
          </div>
        </div>
      )}

      {abierta && res && (
        <div>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 8 }}>
            <h3 style={{ margin: 0 }}>Caja abierta desde {fmtDate(abierta.abiertaFecha)} {abierta.abiertaHora}</h3>
            {!cerrando && <button className="srtf-btn-secondary" onClick={() => setCerrando(true)}>Cerrar caja</button>}
          </div>
          {abierta.abiertaFecha !== todayISO() && <div className="srtf-banner-error" style={{ marginTop: 8 }}>Esta caja se abrió el {fmtDate(abierta.abiertaFecha)} y no se cerró. Ciérrala para que el arqueo no mezcle días.</div>}
          <div style={{ marginTop: 10 }}>
            {lin("Base inicial", abierta.base)}
            {lin(`Ventas en efectivo (${res.nVentas} facturas en el turno)`, res.ventasEfectivo, "+")}
            {lin("Recibos de caja en efectivo", res.recibosEfectivo, "+")}
            {lin("Egresos en efectivo", res.egresosEfectivo, "−")}
            {lin("Devoluciones en efectivo", res.devolucionesEfectivo, "−")}
            {lin("Efectivo que debe haber en caja", res.esperado, "", true)}
            <div className="srtf-hint" style={{ marginTop: 6 }}>Aparte, sin entrar a la caja: transferencias {formatCOP(res.ventasTransferencia + res.recibosTransferencia)} · ventas a crédito {formatCOP(res.ventasCredito)}.</div>
          </div>

          {cerrando && (
            <div style={{ marginTop: 12, paddingTop: 12, borderTop: "1px solid #D8DEE2" }}>
              <label className="srtf-label">Efectivo contado en la caja</label>
              <input className="srtf-input" type="number" min="0" autoFocus value={contado} onChange={(e) => setContado(e.target.value)} style={{ maxWidth: 240 }} />
              {dif != null && (
                <div style={{ fontWeight: 700, marginBottom: 10, color: dif === 0 ? "#2F8F6B" : "#C0432F" }}>
                  {dif === 0 ? "La caja cuadra exacta" : dif > 0 ? `Sobrante de ${formatCOP(dif)}` : `Faltante de ${formatCOP(-dif)}`}
                </div>
              )}
              <label className="srtf-label">Observaciones (opcional)</label>
              <input className="srtf-input" value={obs} onChange={(e) => setObs(e.target.value)} placeholder="Ej: se prestaron $20.000 para el almuerzo" />
              <div style={{ display: "flex", gap: 8 }}>
                <button className="srtf-btn-primary" onClick={cerrar}>Confirmar cierre</button>
                <button className="srtf-btn-secondary" onClick={() => setCerrando(false)}>Cancelar</button>
              </div>
            </div>
          )}
        </div>
      )}

      {cerradas.length > 0 && (
        <div style={{ marginTop: 12 }}>
          <button className="srtf-linklike" onClick={() => setVerHistorial((v) => !v)}>{verHistorial ? "Ocultar" : "Ver"} cierres anteriores ({cerradas.length})</button>
          {verHistorial && (
            <table className="srtf-table">
              <thead><tr><th>Cierre</th><th style={{ textAlign: "right" }}>Base</th><th style={{ textAlign: "right" }}>Esperado</th><th style={{ textAlign: "right" }}>Contado</th><th style={{ textAlign: "right" }}>Diferencia</th><th></th></tr></thead>
              <tbody>
                {cerradas.slice(0, 20).map((t) => (
                  <tr key={t.id}>
                    <td>{fmtDate(t.cerradaFecha)} {t.cerradaHora}<div className="srtf-row-sub">{t.cerradaPor}</div></td>
                    <td style={{ textAlign: "right" }}>{formatCOP(t.base)}</td>
                    <td style={{ textAlign: "right" }}>{formatCOP(t.cierre.esperado)}</td>
                    <td style={{ textAlign: "right" }}>{formatCOP(t.cierre.contado)}</td>
                    <td style={{ textAlign: "right", color: t.cierre.diferencia === 0 ? "#2F8F6B" : "#C0432F", fontWeight: 600 }}>{t.cierre.diferencia === 0 ? "Cuadra" : (t.cierre.diferencia > 0 ? "+" : "−") + formatCOP(Math.abs(t.cierre.diferencia))}</td>
                    <td><button className="srtf-linklike" onClick={() => descargarCierre(t, empresa)}>Descargar</button></td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}
        </div>
      )}
      </div>
      )}
    </div>
  );
}

/* =========================== INVENTARIO =========================== */
function Inventario({ productos, persistProductos, config, persistConfig, categorias, persistCategorias, clientes, persistClientes, ventas, compras, devoluciones, notify }) {
  const [submodulo, setSubmodulo] = useState("productos");
  const [search, setSearch] = useState("");
  const [categoria, setCategoria] = useState("");
  const [page, setPage] = useState(1);
  const [editing, setEditing] = useState(null);
  const [showForm, setShowForm] = useState(false);
  const [showImport, setShowImport] = useState(false);
  const [importResumen, setImportResumen] = useState(null);
  const [trazabilidad, setTrazabilidad] = useState(null);
  const fileInputRef = useRef(null);
  const perPage = 25;

  function descargarPlantilla() {
    const encabezados = ["codigo", "nombre", "categoria", "unidad", "precio", "costo", "stock", "stockMin", "imagenUrl", "codigoBarras"];
    const ejemplo = ["SL-00100", "Ejemplo de producto", "Herramientas", "UND", "25000", "18000", "50", "5", "https://.../foto.jpg", "7701234567890"];
    const csv = encabezados.join(",") + "\n" + ejemplo.join(",") + "\n";
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "plantilla-productos-salue.csv";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }

  function procesarImportacion(rows) {
    if (!rows.length) { notify("El archivo no tiene filas de datos", "error"); return; }
    const norm = (obj) => {
      const out = {};
      for (const k of Object.keys(obj)) out[String(k).trim().toLowerCase()] = obj[k];
      return out;
    };
    let creados = 0, actualizados = 0, omitidos = 0, siguiente = productos.length;
    const resultado = [...productos];

    for (const raw of rows) {
      const r = norm(raw);
      const nombre = String(r.nombre || r.producto || "").trim();
      if (!nombre) { omitidos++; continue; }
      const codigo = String(r.codigo || r["código"] || "").trim();
      const categoria2 = String(r.categoria || r["categoría"] || "").trim() || categorias[0]?.nombre || "Sin categoría";
      const unidad = String(r.unidad || "").trim().toUpperCase() || "UND";
      const precio = Number(r.precio || r["precio de venta"] || 0) || 0;
      const costo = Number(r.costo || 0) || 0;
      const stock = Number(r.stock || r["stock actual"] || 0) || 0;
      const stockMin = Number(r.stockmin || r["stock minimo"] || r["stock mínimo"] || 0) || Math.max(5, Math.round(stock * 0.1));
      const imagenUrl = String(r.imagenurl || r.imagen || r.foto || r["url imagen"] || "").trim();
      const codigoBarras = String(r.codigobarras || r["código de barras"] || r["codigo de barras"] || r.barcode || r.ean || "").trim();

      const existenteIdx = codigo ? resultado.findIndex((p) => p.codigo.toLowerCase() === codigo.toLowerCase()) : -1;

      if (existenteIdx >= 0) {
        resultado[existenteIdx] = { ...resultado[existenteIdx], nombre, categoria: categoria2, unidad, precio, costo, stock, stockMin, imagenUrl: imagenUrl || resultado[existenteIdx].imagenUrl, codigoBarras: codigoBarras || resultado[existenteIdx].codigoBarras };
        actualizados++;
      } else {
        siguiente++;
        resultado.push({
          id: uid(),
          codigo: codigo || "SL-" + String(siguiente).padStart(5, "0"),
          nombre, categoria: categoria2, unidad, precio, costo, stock, stockMin, imagenUrl, codigoBarras,
        });
        creados++;
      }
    }

    persistProductos(resultado);
    setImportResumen({ creados, actualizados, omitidos, total: rows.length });
    notify(`Importación completa: ${creados} creados, ${actualizados} actualizados` + (omitidos ? `, ${omitidos} filas omitidas` : ""));
  }

  function handleImportFile(file) {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const data = new Uint8Array(evt.target.result);
        const wb = XLSX.read(data, { type: "array" });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
        procesarImportacion(rows);
      } catch (err) {
        notify("No se pudo leer el archivo. Verifica que sea .xlsx o .csv", "error");
      }
    };
    reader.readAsArrayBuffer(file);
  }

  const filtered = useMemo(() => {
    const s = search.toLowerCase();
    return productos.filter((p) =>
      (!s || p.nombre.toLowerCase().includes(s) || p.codigo.toLowerCase().includes(s)) &&
      (!categoria || p.categoria === categoria)
    );
  }, [productos, search, categoria]);

  const totalPages = Math.max(1, Math.ceil(filtered.length / perPage));
  const pageItems = filtered.slice((page - 1) * perPage, page * perPage);

  function saveProducto(data) {
    if (editing && editing.id) {
      persistProductos(productos.map((p) => (p.id === editing.id ? { ...p, ...data } : p)));
      notify("Producto actualizado");
    } else {
      const nuevo = { id: uid(), codigo: data.codigo || "SL-" + String(productos.length + 1).padStart(5, "0"), ...data };
      persistProductos([...productos, nuevo]);
      notify("Producto creado");
    }
    setShowForm(false);
    setEditing(null);
  }

  return (
    <div>
      <PageHeader
        title="Inventario"
        subtitle={`${productos.length} productos · pensado para catálogos de 1500+ referencias`}
        action={
          submodulo === "productos" ? (
            <div style={{ display: "flex", gap: 10 }}>
              <button className="srtf-btn-secondary" onClick={() => { setImportResumen(null); setShowImport(true); }}>⇧ Importar productos</button>
              <button className="srtf-btn-primary" onClick={() => { setEditing({}); setShowForm(true); }}>+ Nuevo producto</button>
            </div>
          ) : undefined
        }
      />

      <div className="srtf-card">
        <div className="srtf-reportmodules">
          <button className={"srtf-reportmodule" + (submodulo === "productos" ? " active" : "")} onClick={() => setSubmodulo("productos")}>Productos</button>
          <button className={"srtf-reportmodule" + (submodulo === "categorias" ? " active" : "")} onClick={() => setSubmodulo("categorias")}>Categorías</button>
          <button className={"srtf-reportmodule" + (submodulo === "listas" ? " active" : "")} onClick={() => setSubmodulo("listas")}>Lista de precios</button>
        </div>
      </div>

      {submodulo === "listas" && (
        <InventarioListasPrecios productos={productos} persistProductos={persistProductos} config={config} persistConfig={persistConfig} clientes={clientes} persistClientes={persistClientes} notify={notify} />
      )}

      {submodulo === "categorias" && (
        <InventarioCategorias categorias={categorias} persistCategorias={persistCategorias} productos={productos} persistProductos={persistProductos} notify={notify} />
      )}

      {submodulo === "productos" && (
        <>
      <div className="srtf-card">
        <div className="srtf-togglerow">
          <div>
            <div className="srtf-row-title">Permitir facturar productos sin existencia</div>
            <div className="srtf-row-sub">
              {config.permitirSinStock
                ? "Activado: la caja puede vender aunque el stock esté en cero o sea insuficiente."
                : "Desactivado: la caja no podrá cobrar productos si no hay existencia suficiente."}
            </div>
          </div>
          <label className="srtf-switch">
            <input
              type="checkbox"
              checked={config.permitirSinStock}
              onChange={(e) => persistConfig({ ...config, permitirSinStock: e.target.checked })}
            />
            <span className="srtf-switch-track"><span className="srtf-switch-thumb"></span></span>
          </label>
        </div>
      </div>

      <div className="srtf-card">
        <div className="srtf-inline-form">
          <input className="srtf-input" placeholder="Buscar por nombre o código…" value={search} onChange={(e) => { setSearch(e.target.value); setPage(1); }} />
          <select className="srtf-input" value={categoria} onChange={(e) => { setCategoria(e.target.value); setPage(1); }}>
            <option value="">Todas las categorías</option>
            {categorias.map((c) => <option key={c.id} value={c.nombre}>{c.nombre}</option>)}
          </select>
        </div>

        <table className="srtf-table">
          <thead><tr><th></th><th>Código</th><th>Producto</th><th>Categoría</th><th>Stock</th><th>Costo</th><th>Precio</th><th></th></tr></thead>
          <tbody>
            {pageItems.map((p) => (
              <tr key={p.id} className={p.stock <= p.stockMin ? "srtf-row-warn" : ""}>
                <td><ProductThumb url={p.imagenUrl} nombre={p.nombre} size={32} /></td>
                <td>{p.codigo}</td>
                <td>{p.nombre}</td>
                <td>{p.categoria}</td>
                <td>{p.stock} {p.unidad}</td>
                <td>{formatCOP(p.costo)}</td>
                <td>{formatCOP(p.precio)}</td>
                <td>
                  <span style={{ display: "flex", gap: 6 }}>
                    <button className="srtf-icon-btn" title="Ver trazabilidad" onClick={() => setTrazabilidad(p)}>🕘</button>
                    <button className="srtf-icon-btn" title="Editar" onClick={() => { setEditing(p); setShowForm(true); }}>✎</button>
                  </span>
                </td>
              </tr>
            ))}
            {pageItems.length === 0 && <tr><td colSpan={8} className="srtf-empty">Sin resultados para este filtro.</td></tr>}
          </tbody>
        </table>

        <div className="srtf-pagination">
          <button className="srtf-btn-secondary" disabled={page <= 1} onClick={() => setPage((p) => p - 1)}>Anterior</button>
          <span>Página {page} de {totalPages}</span>
          <button className="srtf-btn-secondary" disabled={page >= totalPages} onClick={() => setPage((p) => p + 1)}>Siguiente</button>
        </div>
      </div>

      {showForm && (
        <ProductoForm
          initial={editing}
          categorias={categorias}
          onCancel={() => { setShowForm(false); setEditing(null); }}
          onSave={saveProducto}
          notify={notify}
        />
      )}

      {trazabilidad && (
        <TrazabilidadProducto
          producto={trazabilidad}
          ventas={ventas}
          compras={compras}
          devoluciones={devoluciones}
          onClose={() => setTrazabilidad(null)}
        />
      )}

      {showImport && (
        <div className="srtf-modal-backdrop">
          <div className="srtf-modal wide">
            <h3>Importar productos masivamente</h3>
            <p className="srtf-hint" style={{ marginTop: -6 }}>
              Sube un archivo .xlsx o .csv con columnas: <strong>codigo, nombre, categoria, unidad, precio, costo, stock, stockMin, imagenUrl</strong> (esta última es opcional, con el link de la foto).
              El código es opcional: si coincide con uno existente, se actualiza ese producto; si no, se crea uno nuevo. Solo "nombre" es obligatorio.
            </p>
            <button className="srtf-btn-secondary" onClick={descargarPlantilla} style={{ marginBottom: 14 }}>
              ⇩ Descargar plantilla de ejemplo (.csv)
            </button>

            <label className="srtf-label">Archivo</label>
            <input
              ref={fileInputRef}
              className="srtf-input"
              type="file"
              accept=".csv,.xlsx,.xls"
              onChange={(e) => handleImportFile(e.target.files && e.target.files[0])}
            />

            {importResumen && (
              <div className="srtf-card" style={{ margin: "10px 0 0", background: "#F7F8F9" }}>
                <div className="srtf-row"><div className="srtf-row-title">Filas leídas</div><div className="srtf-row-value">{importResumen.total}</div></div>
                <div className="srtf-row"><div className="srtf-row-title">Productos creados</div><div className="srtf-row-value ok">{importResumen.creados}</div></div>
                <div className="srtf-row"><div className="srtf-row-title">Productos actualizados</div><div className="srtf-row-value">{importResumen.actualizados}</div></div>
                {importResumen.omitidos > 0 && (
                  <div className="srtf-row"><div className="srtf-row-title">Filas omitidas (sin nombre)</div><div className="srtf-row-value warn">{importResumen.omitidos}</div></div>
                )}
              </div>
            )}

            <div className="srtf-modal-actions">
              <button className="srtf-btn-secondary" onClick={() => { setShowImport(false); if (fileInputRef.current) fileInputRef.current.value = ""; }}>Cerrar</button>
            </div>
          </div>
        </div>
      )}
      </>
      )}
    </div>
  );
}

function InventarioListasPrecios({ productos, persistProductos, config, persistConfig, clientes, persistClientes, notify }) {
  const listas = listasDePrecios(config);
  const [nombres, setNombres] = useState({});
  const [search, setSearch] = useState("");
  const [page, setPage] = useState(1);
  const [pct, setPct] = useState({});
  const perPage = 25;

  const usan = (id) => clientes.filter((c) => c.listaPreciosId === id);
  const conPrecio = (id) => productos.filter((p) => p.precios && Number(p.precios[id]) > 0).length;

  function crearLista() {
    if (listas.length >= LISTAS_MAX) return;
    const id = "lp" + (listas.some((l) => l.id === "lp1") ? "2" : "1");
    persistConfig({ ...config, listasPrecios: [...listas, { id, nombre: id === "lp1" ? "Lista 1" : "Lista 2" }] });
    notify("Lista creada. Ponle nombre y define los precios");
  }
  function renombrar(l) {
    const n = (nombres[l.id] != null ? nombres[l.id] : l.nombre).trim();
    if (!n) { notify("La lista necesita un nombre", "error"); return; }
    if (listas.some((x) => x.id !== l.id && x.nombre.toLowerCase() === n.toLowerCase())) { notify("Ya existe una lista con ese nombre", "error"); return; }
    persistConfig({ ...config, listasPrecios: listas.map((x) => (x.id === l.id ? { ...x, nombre: n } : x)) });
    setNombres((m) => { const c = { ...m }; delete c[l.id]; return c; });
    notify("Nombre guardado");
  }
  function eliminar(l) {
    const u = usan(l.id);
    if (u.length) { notify(`No se puede eliminar: ${u.length} cliente(s) usan "${l.nombre}". Cámbiales la lista primero.`, "error"); return; }
    if (!window.confirm(`¿Eliminar la lista "${l.nombre}" y todos sus precios?`)) return;
    persistProductos(productos.map((p) => { if (!p.precios || !(l.id in p.precios)) return p; const pr = { ...p.precios }; delete pr[l.id]; return { ...p, precios: pr }; }));
    persistConfig({ ...config, listasPrecios: listas.filter((x) => x.id !== l.id) });
    notify("Lista eliminada");
  }
  function fijarPrecio(prod, id, texto) {
    const v = Number(String(texto).replace(/[^0-9.]/g, "")) || 0;
    const actual = Number(prod.precios && prod.precios[id]) || 0;
    if (v === actual) return;
    persistProductos(productos.map((p) => {
      if (p.id !== prod.id) return p;
      const pr = { ...(p.precios || {}) };
      if (v > 0) pr[id] = v; else delete pr[id];
      return { ...p, precios: pr };
    }));
  }
  function llenarDesdeBase(l) {
    const n = Number(pct[l.id]);
    if (!Number.isFinite(n) || n === 0 && pct[l.id] === undefined) { notify("Escribe el porcentaje (ej.: -5 para 5% menos, 8 para 8% más)", "error"); return; }
    if (!window.confirm(`Esto reemplaza TODOS los precios de "${l.nombre}" con el precio base ${n >= 0 ? "+" : ""}${n}% (redondeado a 50). ¿Continuar?`)) return;
    persistProductos(productos.map((p) => {
      const v = Math.round(((Number(p.precio) || 0) * (1 + n / 100)) / 50) * 50;
      const pr = { ...(p.precios || {}) };
      if (v > 0) pr[l.id] = v; else delete pr[l.id];
      return { ...p, precios: pr };
    }));
    notify(`Precios de "${l.nombre}" recalculados`);
  }

  const filtrados = useMemo(() => {
    const s = search.trim().toLowerCase();
    return productos.filter((p) => !s || (p.nombre || "").toLowerCase().includes(s) || (p.codigo || "").toLowerCase().includes(s));
  }, [productos, search]);
  const totalPages = Math.max(1, Math.ceil(filtrados.length / perPage));
  const pagina = filtrados.slice((page - 1) * perPage, page * perPage);

  return (
    <div>
      <div className="srtf-card">
        <h3>Listas de precios</h3>
        <p className="srtf-hint">Puedes tener hasta {LISTAS_MAX} listas (por ejemplo, Mayoristas y Distribuidores). Cada cliente se asigna a una en Clientes, y al facturarle (o cuando su vendedor toma el pedido) se usa el precio de su lista. Si un producto no tiene precio en la lista, se usa el precio base.</p>
        {listas.map((l) => (
          <div key={l.id} className="srtf-item" style={{ gridTemplateColumns: "1fr auto" }}>
            <div>
              <input className="srtf-input" style={{ maxWidth: 280, marginBottom: 6 }} value={nombres[l.id] != null ? nombres[l.id] : l.nombre} onChange={(e) => setNombres({ ...nombres, [l.id]: e.target.value })} />
              <div className="srtf-item-sub">{usan(l.id).length} cliente(s) · {conPrecio(l.id)} de {productos.length} productos con precio propio</div>
              <div style={{ display: "flex", gap: 6, alignItems: "center", marginTop: 8, flexWrap: "wrap" }}>
                <span className="srtf-row-sub">Llenar desde el precio base:</span>
                <input className="srtf-input" style={{ width: 80, marginBottom: 0 }} placeholder="± %" inputMode="decimal" value={pct[l.id] ?? ""} onChange={(e) => setPct({ ...pct, [l.id]: e.target.value })} />
                <button className="srtf-btn-secondary" onClick={() => llenarDesdeBase(l)}>Aplicar a todos</button>
              </div>
            </div>
            <div style={{ display: "flex", gap: 6, alignItems: "flex-start" }}>
              <button className="srtf-btn-primary" onClick={() => renombrar(l)}>Guardar nombre</button>
              <button className="srtf-btn-secondary" style={{ color: "#B3261E" }} onClick={() => eliminar(l)}>Eliminar</button>
            </div>
          </div>
        ))}
        {listas.length < LISTAS_MAX && <button className="srtf-addbtn" style={{ marginTop: 10, padding: 14, fontSize: 15 }} onClick={crearLista}>+ Crear lista de precios ({listas.length}/{LISTAS_MAX})</button>}
      </div>

      {listas.length > 0 && (
        <div className="srtf-card">
          <h3>Precios por producto</h3>
          <input className="srtf-input" placeholder="Buscar por nombre o código…" value={search} onChange={(e) => { setSearch(e.target.value); setPage(1); }} />
          <div style={{ overflowX: "auto" }}>
            <table className="srtf-table">
              <thead><tr><th>Código</th><th>Producto</th><th style={{ textAlign: "right" }}>Precio base</th>{listas.map((l) => <th key={l.id} style={{ textAlign: "right" }}>{l.nombre}</th>)}</tr></thead>
              <tbody>
                {pagina.map((p) => (
                  <tr key={p.id}>
                    <td>{p.codigo}</td><td>{p.nombre}</td>
                    <td style={{ textAlign: "right" }}>{formatCOP(p.precio)}</td>
                    {listas.map((l) => {
                      const v = Number(p.precios && p.precios[l.id]) || 0;
                      return (
                        <td key={l.id} style={{ textAlign: "right" }}>
                          <input key={p.id + l.id + v} className="srtf-input" inputMode="numeric" style={{ width: 110, marginBottom: 0, textAlign: "right", borderColor: v && p.costo && v < p.costo ? "#B3261E" : undefined }}
                            defaultValue={v || ""} placeholder={String(Math.round(p.precio || 0))}
                            onFocus={(e) => e.target.select()} onBlur={(e) => fijarPrecio(p, l.id, e.target.value)} onKeyDown={(e) => { if (e.key === "Enter") e.target.blur(); }} />
                          {v > 0 && p.costo && v < p.costo ? <div style={{ color: "#B3261E", fontSize: 11 }}>bajo el costo</div> : null}
                        </td>
                      );
                    })}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginTop: 10 }}>
            <button className="srtf-btn-secondary" disabled={page <= 1} onClick={() => setPage(page - 1)}>← Anterior</button>
            <span className="srtf-row-sub">Página {page} de {totalPages} · {filtrados.length} productos</span>
            <button className="srtf-btn-secondary" disabled={page >= totalPages} onClick={() => setPage(page + 1)}>Siguiente →</button>
          </div>
          <p className="srtf-hint">Deja la casilla vacía para usar el precio base. Se guarda al salir de la casilla o al pulsar Enter.</p>
        </div>
      )}
    </div>
  );
}

function InventarioCategorias({ categorias, persistCategorias, productos, persistProductos, notify }) {
  const [formTarget, setFormTarget] = useState(null); // null=cerrado, {}=nueva, objeto=editando
  const [nombre, setNombre] = useState("");
  const [confirmDeleteId, setConfirmDeleteId] = useState(null);

  function contarProductos(nombreCategoria) {
    return productos.filter((p) => p.categoria === nombreCategoria).length;
  }

  function abrirNueva() {
    setFormTarget({});
    setNombre("");
  }

  function abrirEdicion(c) {
    setFormTarget(c);
    setNombre(c.nombre);
  }

  function guardar() {
    const limpio = nombre.trim();
    if (!limpio) { notify("El nombre de la categoría es obligatorio", "error"); return; }
    const duplicada = categorias.some((c) => c.nombre.toLowerCase() === limpio.toLowerCase() && c.id !== formTarget.id);
    if (duplicada) { notify("Ya existe una categoría con ese nombre", "error"); return; }

    if (formTarget.id) {
      const nombreAnterior = formTarget.nombre;
      persistCategorias(categorias.map((c) => (c.id === formTarget.id ? { ...c, nombre: limpio } : c)));
      if (nombreAnterior !== limpio) {
        // Actualiza en cascada los productos que usaban el nombre anterior.
        persistProductos(productos.map((p) => (p.categoria === nombreAnterior ? { ...p, categoria: limpio } : p)));
      }
      notify(`Categoría renombrada a "${limpio}"`);
    } else {
      persistCategorias([...categorias, { id: uid(), nombre: limpio }]);
      notify(`Categoría "${limpio}" creada`);
    }
    setFormTarget(null);
  }

  function eliminar(c) {
    const enUso = contarProductos(c.nombre);
    persistCategorias(categorias.filter((x) => x.id !== c.id));
    if (enUso > 0) {
      persistProductos(productos.map((p) => (p.categoria === c.nombre ? { ...p, categoria: "" } : p)));
    }
    notify(`Categoría "${c.nombre}" eliminada` + (enUso > 0 ? ` · ${enUso} producto(s) quedaron sin categoría` : ""));
    setConfirmDeleteId(null);
  }

  return (
    <div>
      <div className="srtf-card">
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          <p className="srtf-hint" style={{ margin: 0 }}>
            Estas categorías aparecen al crear o editar un producto, y en el filtro de Inventario. Si renombras una, los productos que ya la usan se actualizan automáticamente.
          </p>
          <button className="srtf-btn-primary" onClick={abrirNueva}>+ Nueva categoría</button>
        </div>
      </div>

      <div className="srtf-card">
        <table className="srtf-table">
          <thead><tr><th>Categoría</th><th>Productos</th><th></th></tr></thead>
          <tbody>
            {categorias.map((c) => (
              <tr key={c.id}>
                <td>{c.nombre}</td>
                <td>{contarProductos(c.nombre)}</td>
                <td>
                  {confirmDeleteId === c.id ? (
                    <span style={{ display: "flex", gap: 6 }}>
                      <button className="srtf-btn-secondary" onClick={() => setConfirmDeleteId(null)}>No</button>
                      <button className="srtf-btn-primary" onClick={() => eliminar(c)}>Sí, eliminar</button>
                    </span>
                  ) : (
                    <span style={{ display: "flex", gap: 6 }}>
                      <button className="srtf-icon-btn" title="Editar" onClick={() => abrirEdicion(c)}>✎</button>
                      <button className="srtf-icon-btn" title="Eliminar" onClick={() => setConfirmDeleteId(c.id)}>✕</button>
                    </span>
                  )}
                </td>
              </tr>
            ))}
            {categorias.length === 0 && <tr><td colSpan={3} className="srtf-empty">No hay categorías creadas.</td></tr>}
          </tbody>
        </table>
      </div>

      {formTarget && (
        <div className="srtf-modal-backdrop">
          <div className="srtf-modal">
            <h3>{formTarget.id ? "Editar categoría" : "Nueva categoría"}</h3>
            <label className="srtf-label">Nombre</label>
            <input className="srtf-input" value={nombre} onChange={(e) => setNombre(e.target.value)} autoFocus />
            {formTarget.id && contarProductos(formTarget.nombre) > 0 && (
              <p className="srtf-hint">
                {contarProductos(formTarget.nombre)} producto(s) usan esta categoría — si cambias el nombre, se actualizan con ellos automáticamente.
              </p>
            )}
            <div className="srtf-modal-actions">
              <button className="srtf-btn-secondary" onClick={() => setFormTarget(null)}>Cancelar</button>
              <button className="srtf-btn-primary" onClick={guardar}>Guardar</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

const TIPO_MOVIMIENTO_LABEL = { venta: "Venta", compra: "Compra", devolucion: "Devolución" };
const TIPO_MOVIMIENTO_BADGE = { venta: "warn", compra: "ok", devolucion: "off" };

function TrazabilidadProducto({ producto, ventas, compras, devoluciones, onClose }) {
  const [filtroTipo, setFiltroTipo] = useState("todos");
  const [page, setPage] = useState(1);
  const perPage = 30;

  const eventos = useMemo(() => {
    const lista = [];

    for (const v of ventas) {
      const item = v.items.find((i) => i.productoId === producto.id);
      if (!item) continue;
      lista.push({
        id: "venta-" + v.id,
        fecha: v.fecha,
        hora: v.hora || "",
        tipo: "venta",
        documento: v.numero,
        contraparte: v.clienteNombre,
        cantidad: -Number(item.cantidad),
        valorUnitario: item.precio,
        total: item.precio * item.cantidad,
        detalle: labelPago(v.metodoPago),
      });
    }

    for (const c of compras) {
      const item = c.items.find((i) => i.productoId === producto.id);
      if (!item) continue;
      lista.push({
        id: "compra-" + c.id,
        fecha: c.fecha,
        hora: "",
        tipo: "compra",
        documento: c.numero,
        contraparte: c.proveedorNombre,
        cantidad: Number(item.cantidad),
        valorUnitario: item.costo,
        total: item.costo * item.cantidad,
        detalle: c.estado === "pagada" ? "Pagada" : "Pendiente de pago",
      });
    }

    for (const d of devoluciones) {
      const item = d.items.find((i) => i.productoId === producto.id);
      if (!item) continue;
      lista.push({
        id: "devolucion-" + d.id,
        fecha: d.fecha,
        hora: "",
        tipo: "devolucion",
        documento: d.numero,
        contraparte: "",
        cantidad: Number(item.cantidad),
        valorUnitario: item.precio,
        total: item.precio * item.cantidad,
        detalle: d.motivo || "",
      });
    }

    return lista.sort((a, b) => (a.fecha + a.hora < b.fecha + b.hora ? 1 : -1));
  }, [producto, ventas, compras, devoluciones]);

  const filtrados = filtroTipo === "todos" ? eventos : eventos.filter((e) => e.tipo === filtroTipo);
  const totalPages = Math.max(1, Math.ceil(filtrados.length / perPage));
  const pageItems = filtrados.slice((page - 1) * perPage, page * perPage);

  const totalVendido = eventos.filter((e) => e.tipo === "venta").reduce((s, e) => s - e.cantidad, 0);
  const totalComprado = eventos.filter((e) => e.tipo === "compra").reduce((s, e) => s + e.cantidad, 0);
  const totalDevuelto = eventos.filter((e) => e.tipo === "devolucion").reduce((s, e) => s + e.cantidad, 0);

  return (
    <div className="srtf-modal-backdrop">
      <div className="srtf-modal wide">
        <h3>Trazabilidad · {producto.nombre}</h3>
        <p className="srtf-row-sub" style={{ marginTop: -8, marginBottom: 14 }}>{producto.codigo} · Stock actual: {producto.stock} {producto.unidad}</p>

        <div className="srtf-grid-cards" style={{ marginBottom: 14 }}>
          <MetricCard label="Vendido (histórico)" value={`${totalVendido} ${producto.unidad}`} />
          <MetricCard label="Comprado (histórico)" value={`${totalComprado} ${producto.unidad}`} />
          <MetricCard label="Devuelto (histórico)" value={`${totalDevuelto} ${producto.unidad}`} />
        </div>

        <select className="srtf-input" value={filtroTipo} onChange={(e) => { setFiltroTipo(e.target.value); setPage(1); }}>
          <option value="todos">Todos los movimientos</option>
          <option value="venta">Solo ventas</option>
          <option value="compra">Solo compras</option>
          <option value="devolucion">Solo devoluciones</option>
        </select>

        {filtrados.length === 0 && <p className="srtf-empty">Este producto no tiene movimientos registrados todavía.</p>}
        {filtrados.length > 0 && (
          <>
            <table className="srtf-table">
              <thead><tr><th>Fecha</th><th>Tipo</th><th>Documento</th><th>Cliente / Proveedor</th><th>Cantidad</th><th>Valor unit.</th><th>Total</th><th>Detalle</th></tr></thead>
              <tbody>
                {pageItems.map((e) => (
                  <tr key={e.id}>
                    <td>{fmtDate(e.fecha)} {e.hora}</td>
                    <td><span className={"srtf-badge " + TIPO_MOVIMIENTO_BADGE[e.tipo]}>{TIPO_MOVIMIENTO_LABEL[e.tipo]}</span></td>
                    <td>{e.documento}</td>
                    <td>{e.contraparte || "—"}</td>
                    <td className={e.cantidad < 0 ? "srtf-cell-warn" : "srtf-cell-ok"}>{e.cantidad > 0 ? `+${e.cantidad}` : e.cantidad}</td>
                    <td>{formatCOP(e.valorUnitario)}</td>
                    <td>{formatCOP(e.total)}</td>
                    <td className="srtf-row-sub">{e.detalle}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            <div className="srtf-pagination">
              <button className="srtf-btn-secondary" disabled={page <= 1} onClick={() => setPage((p) => p - 1)}>Anterior</button>
              <span>Página {page} de {totalPages}</span>
              <button className="srtf-btn-secondary" disabled={page >= totalPages} onClick={() => setPage((p) => p + 1)}>Siguiente</button>
            </div>
          </>
        )}

        <p className="srtf-hint" style={{ marginTop: 12 }}>
          Muestra facturas de venta, compras y devoluciones que incluyeron este producto, de más reciente a más antiguo. Si una factura o compra fue editada después de crearse, aquí se refleja su estado actual, no el historial de cada edición.
        </p>

        <div className="srtf-modal-actions">
          <button className="srtf-btn-secondary" onClick={onClose}>Cerrar</button>
        </div>
      </div>
    </div>
  );
}

function ProductoForm({ initial, categorias, onSave, onCancel, notify }) {
  const [f, setF] = useState({
    codigo: initial.codigo || "",
    nombre: initial.nombre || "",
    categoria: initial.categoria || categorias[0]?.nombre || "",
    unidad: initial.unidad || UNIDADES[0],
    precio: initial.precio || 0,
    costo: initial.costo || 0,
    stock: initial.stock || 0,
    stockMin: initial.stockMin || 5,
    imagenUrl: initial.imagenUrl || "",
    codigoBarras: initial.codigoBarras || "",
  });
  const [subiendo, setSubiendo] = useState(false);

  function submit() {
    if (!f.nombre.trim()) return;
    onSave({ ...f, precio: Number(f.precio), costo: Number(f.costo), stock: Number(f.stock), stockMin: Number(f.stockMin) });
  }

  async function handleArchivo(e) {
    const file = e.target.files && e.target.files[0];
    if (!file) return;
    setSubiendo(true);
    try {
      const dataUrl = await comprimirImagen(file);
      setF((prev) => ({ ...prev, imagenUrl: dataUrl }));
    } catch (err) {
      if (notify) notify("No se pudo procesar la imagen", "error");
    }
    setSubiendo(false);
  }

  return (
    <div className="srtf-modal-backdrop">
      <div className="srtf-modal">
        <h3>{initial.id ? "Editar producto" : "Nuevo producto"}</h3>

        <div className="srtf-imgpicker">
          <ProductThumb url={f.imagenUrl} nombre={f.nombre} size={64} />
          <div className="srtf-imgpicker-controls">
            <label className="srtf-btn-secondary srtf-filelabel">
              {subiendo ? "Procesando…" : "Subir foto"}
              <input type="file" accept="image/*" style={{ display: "none" }} onChange={handleArchivo} disabled={subiendo} />
            </label>
            {f.imagenUrl && <button className="srtf-btn-secondary" onClick={() => setF((p) => ({ ...p, imagenUrl: "" }))}>Quitar imagen</button>}
          </div>
        </div>
        <label className="srtf-label">O pega el link de una imagen</label>
        <input className="srtf-input" value={f.imagenUrl.startsWith("data:") ? "" : f.imagenUrl} onChange={(e) => setF({ ...f, imagenUrl: e.target.value })} placeholder="https://..." />

        <label className="srtf-label">Nombre</label>
        <input className="srtf-input" value={f.nombre} onChange={(e) => setF({ ...f, nombre: e.target.value })} />
        <div className="srtf-formgrid">
          <div>
            <label className="srtf-label">Código</label>
            <input className="srtf-input" value={f.codigo} onChange={(e) => setF({ ...f, codigo: e.target.value })} placeholder="Autogenerado si se deja vacío" />
          </div>
          <div>
            <label className="srtf-label">Código de barras</label>
            <input className="srtf-input" value={f.codigoBarras} onChange={(e) => setF({ ...f, codigoBarras: e.target.value })} placeholder="Escanéalo aquí o escríbelo" />
          </div>
          <div>
            <label className="srtf-label">Categoría</label>
            <select className="srtf-input" value={f.categoria} onChange={(e) => setF({ ...f, categoria: e.target.value })}>
              {categorias.map((c) => <option key={c.id} value={c.nombre}>{c.nombre}</option>)}
            </select>
          </div>
          <div>
            <label className="srtf-label">Unidad</label>
            <select className="srtf-input" value={f.unidad} onChange={(e) => setF({ ...f, unidad: e.target.value })}>
              {UNIDADES.map((u) => <option key={u} value={u}>{u}</option>)}
            </select>
          </div>
          <div>
            <label className="srtf-label">Stock mínimo</label>
            <input className="srtf-input" type="number" value={f.stockMin} onChange={(e) => setF({ ...f, stockMin: e.target.value })} />
          </div>
          <div>
            <label className="srtf-label">Costo</label>
            <input className="srtf-input" type="number" value={f.costo} onChange={(e) => setF({ ...f, costo: e.target.value })} />
          </div>
          <div>
            <label className="srtf-label">Precio de venta</label>
            <input className="srtf-input" type="number" value={f.precio} onChange={(e) => setF({ ...f, precio: e.target.value })} />
          </div>
          <div>
            <label className="srtf-label">Stock actual</label>
            <input className="srtf-input" type="number" value={f.stock} onChange={(e) => setF({ ...f, stock: e.target.value })} />
          </div>
        </div>
        <div className="srtf-modal-actions">
          <button className="srtf-btn-secondary" onClick={onCancel}>Cancelar</button>
          <button className="srtf-btn-primary" onClick={submit}>Guardar</button>
        </div>
      </div>
    </div>
  );
}

/* =========================== COMPRAS =========================== */
function Compras({ compras, persistCompras, proveedores, productos, persistProductos, siguienteNumero, notify }) {
  const [formTarget, setFormTarget] = useState(null); // null=cerrado, {}=nueva, objeto=editando
  const [proveedorId, setProveedorId] = useState("");
  const [numeroFactura, setNumeroFactura] = useState("");
  const [estado, setEstado] = useState("pendiente");
  const [items, setItems] = useState([]);
  const [search, setSearch] = useState("");
  const [confirmDeleteId, setConfirmDeleteId] = useState(null);

  function abrirNueva() {
    setFormTarget({});
    setProveedorId(proveedores[0]?.id || "");
    setNumeroFactura("");
    setEstado("pendiente");
    setItems([]);
  }

  function abrirEdicion(c) {
    setFormTarget(c);
    setProveedorId(c.proveedorId);
    setNumeroFactura(c.numeroFactura === "-" ? "" : c.numeroFactura);
    setEstado(c.estado);
    setItems(c.items.map((i) => ({ ...i })));
  }

  const matches = useMemo(() => {
    if (!search.trim()) return [];
    const s = search.toLowerCase();
    return productos.filter((p) => p.nombre.toLowerCase().includes(s) || p.codigo.toLowerCase().includes(s)).slice(0, 6);
  }, [search, productos]);

  function addItem(p) {
    setItems((its) => {
      const ex = its.find((i) => i.productoId === p.id);
      if (ex) return its.map((i) => (i.productoId === p.id ? { ...i, cantidad: i.cantidad + 1 } : i));
      return [...its, { productoId: p.id, nombre: p.nombre, codigo: p.codigo, cantidad: 1, costo: p.costo }];
    });
    setSearch("");
  }

  function updateItem(id, field, value) {
    setItems(items.map((i) => (i.productoId === id ? { ...i, [field]: Number(value) } : i)));
  }

  function removeItem(id) { setItems(items.filter((i) => i.productoId !== id)); }

  const total = items.reduce((s, i) => s + i.cantidad * i.costo, 0);

  function guardarCompra() {
    if (!proveedorId) { notify("Selecciona un proveedor", "error"); return; }
    if (items.length === 0) { notify("Agrega al menos un producto", "error"); return; }
    const proveedor = proveedores.find((p) => p.id === proveedorId);
    const esEdicion = !!formTarget.id;

    if (esEdicion) {
      const original = compras.find((c) => c.id === formTarget.id);
      const oldMap = new Map(original.items.map((i) => [i.productoId, i.cantidad]));
      const newMap = new Map(items.map((i) => [i.productoId, i.cantidad]));
      const ids = new Set([...oldMap.keys(), ...newMap.keys()]);
      persistProductos(productos.map((p) => {
        if (!ids.has(p.id)) return p;
        const oldQty = oldMap.get(p.id) || 0;
        const newQty = newMap.get(p.id) || 0;
        const nuevoItem = items.find((i) => i.productoId === p.id);
        const stockAjustado = p.stock + (newQty - oldQty);
        return { ...p, stock: stockAjustado, costo: nuevoItem ? nuevoItem.costo : p.costo };
      }));
      const compraEditada = {
        ...original,
        numeroFactura: numeroFactura || "-",
        proveedorId,
        proveedorNombre: proveedor ? proveedor.nombre : "",
        items,
        total,
        estado,
      };
      persistCompras(compras.map((c) => (c.id === formTarget.id ? compraEditada : c)));
      notify(`Compra ${compraEditada.numero} actualizada`);
    } else {
      const compra = {
        id: uid(),
        numero: siguienteNumero("compras"),
        numeroFactura: numeroFactura || "-",
        fecha: todayISO(),
        proveedorId,
        proveedorNombre: proveedor ? proveedor.nombre : "",
        items,
        total,
        estado,
      };
      persistCompras([...compras, compra]);
      const productosActualizados = productos.map((p) => {
        const it = items.find((i) => i.productoId === p.id);
        return it ? { ...p, stock: p.stock + Number(it.cantidad), costo: it.costo } : p;
      });
      persistProductos(productosActualizados);
      const detalle = items
        .map((i) => {
          const antes = productos.find((p) => p.id === i.productoId)?.stock ?? "?";
          const despues = productosActualizados.find((p) => p.id === i.productoId)?.stock ?? "?";
          return `${i.nombre}: ${antes}→${despues}`;
        })
        .join(" · ");
      notify(`Compra ${compra.numero} registrada por ${formatCOP(total)}. Stock: ${detalle}`);
    }
    setFormTarget(null);
    setItems([]);
  }

  function eliminarCompra(c) {
    persistProductos(productos.map((p) => {
      const it = c.items.find((i) => i.productoId === p.id);
      return it ? { ...p, stock: p.stock - it.cantidad } : p;
    }));
    persistCompras(compras.filter((x) => x.id !== c.id));
    notify(`Compra ${c.numero} eliminada y stock revertido`);
    setConfirmDeleteId(null);
  }

  const recientes = [...compras].sort((a, b) => (a.fecha < b.fecha ? 1 : -1)).slice(0, 30);

  return (
    <div>
      <PageHeader
        title="Facturas de compra"
        subtitle="Registra compras a proveedores: actualiza inventario y costos automáticamente"
        action={<button className="srtf-btn-primary" onClick={abrirNueva}>+ Nueva compra</button>}
      />

      <div className="srtf-card">
        <h3>Compras registradas</h3>
        {recientes.length === 0 && <p className="srtf-empty">Aún no hay compras registradas.</p>}
        <table className="srtf-table">
          <thead><tr><th>No.</th><th>Proveedor</th><th>Fecha</th><th>Estado</th><th>Total</th><th></th></tr></thead>
          <tbody>
            {recientes.map((c) => (
              <tr key={c.id}>
                <td>{c.numero}<div className="srtf-row-sub">Fact. {c.numeroFactura}</div></td>
                <td>{c.proveedorNombre}</td>
                <td>{fmtDate(c.fecha)}</td>
                <td><span className={"srtf-badge " + (c.estado === "pagada" ? "ok" : "warn")}>{c.estado === "pagada" ? "Pagada" : "Pendiente"}</span></td>
                <td>{formatCOP(c.total)}</td>
                <td>
                  {confirmDeleteId === c.id ? (
                    <span style={{ display: "flex", gap: 6 }}>
                      <button className="srtf-btn-secondary" onClick={() => setConfirmDeleteId(null)}>No</button>
                      <button className="srtf-btn-primary" onClick={() => eliminarCompra(c)}>Sí, eliminar</button>
                    </span>
                  ) : (
                    <span style={{ display: "flex", gap: 6 }}>
                      <button className="srtf-icon-btn" title="Editar" onClick={() => abrirEdicion(c)}>✎</button>
                      <button className="srtf-icon-btn" title="Eliminar" onClick={() => setConfirmDeleteId(c.id)}>✕</button>
                    </span>
                  )}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {formTarget && (
        <div className="srtf-modal-backdrop">
          <div className="srtf-modal wide">
            <h3>{formTarget.id ? `Editar compra ${formTarget.numero}` : "Nueva factura de compra"}</h3>
            <div className="srtf-formgrid">
              <div>
                <label className="srtf-label">Proveedor</label>
                <select className="srtf-input" value={proveedorId} onChange={(e) => setProveedorId(e.target.value)}>
                  {proveedores.map((p) => <option key={p.id} value={p.id}>{p.nombre}</option>)}
                </select>
              </div>
              <div>
                <label className="srtf-label">No. factura del proveedor</label>
                <input className="srtf-input" value={numeroFactura} onChange={(e) => setNumeroFactura(e.target.value)} />
              </div>
              <div>
                <label className="srtf-label">Estado</label>
                <select className="srtf-input" value={estado} onChange={(e) => setEstado(e.target.value)}>
                  <option value="pendiente">Pendiente de pago</option>
                  <option value="pagada">Pagada</option>
                </select>
              </div>
            </div>

            <label className="srtf-label">Agregar producto</label>
            <input className="srtf-input" placeholder="Buscar producto…" value={search} onChange={(e) => setSearch(e.target.value)} />
            {matches.length > 0 && (
              <div className="srtf-suggest">
                {matches.map((p) => (
                  <button key={p.id} className="srtf-suggest-item" onClick={() => addItem(p)}>
                    <div className="srtf-row-title">{p.nombre}</div>
                    <div className="srtf-row-sub">{p.codigo}</div>
                  </button>
                ))}
              </div>
            )}

            <table className="srtf-table">
              <thead><tr><th>Producto</th><th>Cant.</th><th>Costo unit.</th><th>Subtotal</th><th></th></tr></thead>
              <tbody>
                {items.map((i) => (
                  <tr key={i.productoId}>
                    <td>{i.nombre}</td>
                    <td><input type="number" min="0.001" step="any" className="srtf-input-qty" value={i.cantidad} onChange={(e) => updateItem(i.productoId, "cantidad", e.target.value)} /></td>
                    <td><input type="number" min="0" className="srtf-input-qty" value={i.costo} onChange={(e) => updateItem(i.productoId, "costo", e.target.value)} /></td>
                    <td>{formatCOP(i.cantidad * i.costo)}</td>
                    <td><button className="srtf-icon-btn" onClick={() => removeItem(i.productoId)}>✕</button></td>
                  </tr>
                ))}
                {items.length === 0 && <tr><td colSpan={5} className="srtf-empty">Agrega productos a la compra.</td></tr>}
              </tbody>
            </table>

            <div className="srtf-summary-total"><span>Total compra</span><span>{formatCOP(total)}</span></div>
            {formTarget.id && (
              <p className="srtf-hint">Al guardar, el inventario se ajusta automáticamente según la diferencia entre las cantidades anteriores y las nuevas.</p>
            )}
            <div className="srtf-modal-actions">
              <button className="srtf-btn-secondary" onClick={() => { setFormTarget(null); setItems([]); }}>Cancelar</button>
              <button className="srtf-btn-primary" onClick={guardarCompra}>{formTarget.id ? "Guardar cambios" : "Registrar compra"}</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

/* =========================== EGRESOS =========================== */
const CATEGORIAS_EGRESO = ["Pago a proveedores", "Nómina", "Servicios públicos", "Arriendo", "Transporte", "Mantenimiento", "Otro"];

function Egresos({ egresos, persistEgresos, empresa, siguienteNumero, notify }) {
  const [beneficiario, setBeneficiario] = useState("");
  const [concepto, setConcepto] = useState("");
  const [categoria, setCategoria] = useState(CATEGORIAS_EGRESO[0]);
  const [valor, setValor] = useState("");
  const [metodo, setMetodo] = useState("efectivo");
  const [viewing, setViewing] = useState(null);
  const [editing, setEditing] = useState(null);
  const [confirmDeleteId, setConfirmDeleteId] = useState(null);

  function registrar() {
    if (!beneficiario.trim() || !valor || Number(valor) <= 0) { notify("Completa beneficiario y valor", "error"); return; }
    const egreso = {
      id: uid(),
      numero: siguienteNumero("egresos"),
      fecha: todayISO(),
      beneficiario,
      concepto,
      categoria,
      valor: Number(valor),
      metodo,
    };
    persistEgresos([...egresos, egreso]);
    notify(`Comprobante ${egreso.numero} registrado por ${formatCOP(valor)}`);
    setBeneficiario(""); setConcepto(""); setValor(""); setCategoria(CATEGORIAS_EGRESO[0]); setMetodo("efectivo");
  }

  function guardarEdicion(actualizado) {
    persistEgresos(egresos.map((e) => (e.id === actualizado.id ? actualizado : e)));
    notify(`Comprobante ${actualizado.numero} actualizado`);
    setEditing(null);
  }

  function eliminar(e) {
    persistEgresos(egresos.filter((x) => x.id !== e.id));
    notify(`Comprobante ${e.numero} eliminado`);
    setConfirmDeleteId(null);
  }

  const recientes = [...egresos].sort((a, b) => (a.fecha < b.fecha ? 1 : -1)).slice(0, 30);
  const totalMes = egresos.filter((e) => e.fecha.startsWith(todayISO().slice(0, 7))).reduce((s, e) => s + e.valor, 0);

  return (
    <div>
      <PageHeader title="Comprobantes de egreso" subtitle={`Total del mes: ${formatCOP(totalMes)}`} />
      <div className="srtf-card">
        <div className="srtf-formgrid">
          <div>
            <label className="srtf-label">Beneficiario</label>
            <input className="srtf-input" value={beneficiario} onChange={(e) => setBeneficiario(e.target.value)} placeholder="Nombre de proveedor o persona" />
          </div>
          <div>
            <label className="srtf-label">Categoría</label>
            <select className="srtf-input" value={categoria} onChange={(e) => setCategoria(e.target.value)}>
              {CATEGORIAS_EGRESO.map((c) => <option key={c}>{c}</option>)}
            </select>
          </div>
          <div>
            <label className="srtf-label">Valor</label>
            <input className="srtf-input" type="number" min="0" value={valor} onChange={(e) => setValor(e.target.value)} />
          </div>
          <div>
            <label className="srtf-label">Método de pago</label>
            <select className="srtf-input" value={metodo} onChange={(e) => setMetodo(e.target.value)}>
              <option value="efectivo">Efectivo</option>
              <option value="transferencia">Transferencia</option>
              <option value="cheque">Cheque</option>
            </select>
          </div>
        </div>
        <label className="srtf-label">Concepto</label>
        <input className="srtf-input" value={concepto} onChange={(e) => setConcepto(e.target.value)} placeholder="Detalle del pago" />
        <button className="srtf-btn-primary" style={{ marginTop: 12 }} onClick={registrar}>Registrar egreso</button>
      </div>

      <div className="srtf-card">
        <h3>Egresos recientes</h3>
        {recientes.length === 0 && <p className="srtf-empty">No se han registrado egresos.</p>}
        {recientes.map((e) => (
          <div key={e.id} className="srtf-row">
            <div>
              <div className="srtf-row-title">{e.numero} · {e.beneficiario}</div>
              <div className="srtf-row-sub">{fmtDate(e.fecha)} · {e.categoria} · {e.concepto}</div>
            </div>
            <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
              <div className="srtf-row-value">{formatCOP(e.valor)}</div>
              {confirmDeleteId === e.id ? (
                <span style={{ display: "flex", gap: 6 }}>
                  <button className="srtf-btn-secondary" onClick={() => setConfirmDeleteId(null)}>No</button>
                  <button className="srtf-btn-primary" onClick={() => eliminar(e)}>Sí, eliminar</button>
                </span>
              ) : (
                <span style={{ display: "flex", gap: 6 }}>
                  <button className="srtf-icon-btn" title="Ver / imprimir" onClick={() => setViewing(e)}>👁</button>
                  <button className="srtf-icon-btn" title="Editar" onClick={() => setEditing(e)}>✎</button>
                  <button className="srtf-icon-btn" title="Eliminar" onClick={() => setConfirmDeleteId(e.id)}>✕</button>
                </span>
              )}
            </div>
          </div>
        ))}
      </div>

      {viewing && <ComprobanteEgresoVista egreso={viewing} empresa={empresa} notify={notify} onClose={() => setViewing(null)} />}
      {editing && <EgresoEditForm egreso={editing} onCancel={() => setEditing(null)} onSave={guardarEdicion} notify={notify} />}
    </div>
  );
}

function EgresoEditForm({ egreso, onCancel, onSave, notify }) {
  const [f, setF] = useState({ ...egreso });

  function submit() {
    if (!f.beneficiario.trim() || !f.valor || Number(f.valor) <= 0) { notify("Completa beneficiario y valor", "error"); return; }
    onSave({ ...f, valor: Number(f.valor) });
  }

  return (
    <div className="srtf-modal-backdrop">
      <div className="srtf-modal">
        <h3>Editar comprobante {f.numero}</h3>
        <label className="srtf-label">Fecha</label>
        <input className="srtf-input" type="date" value={f.fecha} onChange={(e) => setF({ ...f, fecha: e.target.value })} />
        <label className="srtf-label">Beneficiario</label>
        <input className="srtf-input" value={f.beneficiario} onChange={(e) => setF({ ...f, beneficiario: e.target.value })} />
        <div className="srtf-formgrid">
          <div>
            <label className="srtf-label">Categoría</label>
            <select className="srtf-input" value={f.categoria} onChange={(e) => setF({ ...f, categoria: e.target.value })}>
              {CATEGORIAS_EGRESO.map((c) => <option key={c}>{c}</option>)}
            </select>
          </div>
          <div>
            <label className="srtf-label">Valor</label>
            <input className="srtf-input" type="number" min="0" value={f.valor} onChange={(e) => setF({ ...f, valor: e.target.value })} />
          </div>
          <div>
            <label className="srtf-label">Método de pago</label>
            <select className="srtf-input" value={f.metodo} onChange={(e) => setF({ ...f, metodo: e.target.value })}>
              <option value="efectivo">Efectivo</option>
              <option value="transferencia">Transferencia</option>
              <option value="cheque">Cheque</option>
            </select>
          </div>
        </div>
        <label className="srtf-label">Concepto</label>
        <input className="srtf-input" value={f.concepto} onChange={(e) => setF({ ...f, concepto: e.target.value })} />
        <div className="srtf-modal-actions">
          <button className="srtf-btn-secondary" onClick={onCancel}>Cancelar</button>
          <button className="srtf-btn-primary" onClick={submit}>Guardar cambios</button>
        </div>
      </div>
    </div>
  );
}

function ComprobanteEgresoVista({ egreso, empresa, notify, onClose }) {
  return (
    <div className="srtf-modal-backdrop">
      <div className="srtf-modal">
        <div id="srtf-print-area">
          <TirillaEgreso egreso={egreso} empresa={empresa} />
        </div>
        <p className="srtf-hint srtf-noprint">
          Si "Imprimir aquí" no abre nada, usa <strong>"Descargar comprobante"</strong>: se guarda un archivo que abres en tu navegador y ahí sí se abre el cuadro de impresión — desde ese cuadro puedes imprimir o elegir <strong>Guardar como PDF</strong>.
        </p>
        <div className="srtf-modal-actions srtf-noprint">
          <button className="srtf-btn-secondary" onClick={onClose}>Cerrar</button>
          <button className="srtf-btn-secondary" onClick={() => window.print()}>🖨 Imprimir aquí</button>
          <button className="srtf-btn-primary" onClick={() => descargarEgresoHtml(egreso, empresa, notify)}>⬇ Descargar comprobante</button>
        </div>
      </div>
    </div>
  );
}

function TirillaEgreso({ egreso, empresa }) {
  const emp = empresa || EMPRESA_DEFAULT;
  return (
    <div className="srtf-tirilla">
      <div className="srtf-tirilla-empresa">{emp.nombre || "Mi empresa"}</div>
      {emp.direccion && <div className="srtf-tirilla-sub">{emp.direccion}</div>}
      {emp.nit && <div className="srtf-tirilla-sub">NIT {emp.nit}</div>}

      <div className="srtf-tirilla-divider" />
      <div className="srtf-tirilla-titulo">COMPROBANTE DE EGRESO</div>
      <div className="srtf-tirilla-row"><span>No.</span><span>{egreso.numero}</span></div>
      <div className="srtf-tirilla-row"><span>Fecha</span><span>{fmtDate(egreso.fecha)}</span></div>
      <div className="srtf-tirilla-row"><span>Beneficiario</span><span>{egreso.beneficiario}</span></div>
      <div className="srtf-tirilla-row"><span>Categoría</span><span>{egreso.categoria}</span></div>
      <div className="srtf-tirilla-row"><span>Método</span><span>{egreso.metodo === "efectivo" ? "Efectivo" : egreso.metodo === "transferencia" ? "Transferencia" : "Cheque"}</span></div>

      <div className="srtf-tirilla-divider" />
      {egreso.concepto && <div className="srtf-tirilla-item-nombre">{egreso.concepto}</div>}
      <div className="srtf-tirilla-row srtf-tirilla-total"><span>VALOR</span><span>{formatCOP(egreso.valor)}</span></div>

      <div className="srtf-tirilla-divider" />
      <div className="srtf-tirilla-legal">Documento generado por el sistema · Soporte interno de contabilidad.</div>
    </div>
  );
}

function buildEgresoHtml(egreso, empresa) {
  const emp = empresa || EMPRESA_DEFAULT;
  return `<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8" />
<title>Comprobante de egreso ${escapeHtml(egreso.numero)}</title>
<style>
  @page { size: 80mm auto; margin: 4mm; }
  body { font-family: ui-monospace, "SFMono-Regular", Consolas, "Liberation Mono", Menlo, monospace; font-size:12px; color:#182228; width:302px; max-width:100%; margin:0 auto; padding:14px 12px; }
  .empresa { text-align:center; font-size:15px; font-weight:800; text-transform:uppercase; letter-spacing:.5px; }
  .sub { text-align:center; font-size:11px; color:#55636B; }
  .divider { border-top:1px dashed #A9B3B9; margin:8px 0; }
  .titulo { text-align:center; font-weight:700; font-size:12px; letter-spacing:1px; margin-bottom:4px; }
  .row { display:flex; justify-content:space-between; gap:8px; }
  .nombre { font-weight:600; }
  .total { font-weight:800; font-size:14px; margin-top:2px; }
  .legal { text-align:center; font-size:9.5px; color:#8894A0; margin-top:8px; }
</style>
</head>
<body>
  <div class="empresa">${escapeHtml(emp.nombre || "Mi empresa")}</div>
  ${emp.direccion ? `<div class="sub">${escapeHtml(emp.direccion)}</div>` : ""}
  ${emp.nit ? `<div class="sub">NIT ${escapeHtml(emp.nit)}</div>` : ""}
  <div class="divider"></div>
  <div class="titulo">COMPROBANTE DE EGRESO</div>
  <div class="row"><span>No.</span><span>${escapeHtml(egreso.numero)}</span></div>
  <div class="row"><span>Fecha</span><span>${escapeHtml(fmtDate(egreso.fecha))}</span></div>
  <div class="row"><span>Beneficiario</span><span>${escapeHtml(egreso.beneficiario)}</span></div>
  <div class="row"><span>Categoría</span><span>${escapeHtml(egreso.categoria)}</span></div>
  <div class="row"><span>Método</span><span>${escapeHtml(egreso.metodo === "efectivo" ? "Efectivo" : egreso.metodo === "transferencia" ? "Transferencia" : "Cheque")}</span></div>
  <div class="divider"></div>
  ${egreso.concepto ? `<div class="nombre">${escapeHtml(egreso.concepto)}</div>` : ""}
  <div class="row total"><span>VALOR</span><span>${formatCOP(egreso.valor)}</span></div>
  <div class="divider"></div>
  <div class="legal">Documento generado por el sistema · Soporte interno de contabilidad.</div>
  <script>window.onload = function(){ setTimeout(function(){ window.print(); }, 350); };</script>
</body>
</html>`;
}

function descargarEgresoHtml(egreso, empresa, notify) {
  try {
    const html = buildEgresoHtml(egreso, empresa);
    const blob = new Blob([html], { type: "text/html;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `egreso-${egreso.numero}.html`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  } catch (e) {
    if (notify) notify("No se pudo generar el archivo del comprobante", "error");
  }
}

/* =========================== RECIBOS DE CAJA =========================== */
function Recibos({ clientes, recibos, persistRecibos, carteraPorCliente, siguienteNumero, notify }) {
  const [clienteId, setClienteId] = useState(clientes[0]?.id || "");
  const [valor, setValor] = useState("");
  const [concepto, setConcepto] = useState("");
  const [metodo, setMetodo] = useState("efectivo");

  const saldoCliente = carteraPorCliente.find((c) => c.cliente.id === clienteId)?.saldo || 0;

  function registrar() {
    if (!clienteId || !valor || Number(valor) <= 0) { notify("Selecciona cliente e indica el valor", "error"); return; }
    const cliente = clientes.find((c) => c.id === clienteId);
    const recibo = {
      id: uid(),
      numero: siguienteNumero("recibos"),
      fecha: todayISO(),
      clienteId,
      clienteNombre: cliente.nombre,
      valor: Number(valor),
      concepto,
      metodo,
    };
    persistRecibos([...recibos, recibo]);
    notify(`Recibo ${recibo.numero} aplicado a ${cliente.nombre}`);
    setValor(""); setConcepto(""); setMetodo("efectivo");
  }

  const recientes = [...recibos].sort((a, b) => (a.fecha < b.fecha ? 1 : -1)).slice(0, 15);

  return (
    <div>
      <PageHeader title="Recibos de caja" subtitle="Registra abonos y pagos recibidos de clientes a crédito" />
      <div className="srtf-card">
        <div className="srtf-formgrid">
          <div>
            <label className="srtf-label">Cliente</label>
            <select className="srtf-input" value={clienteId} onChange={(e) => setClienteId(e.target.value)}>
              {clientes.map((c) => <option key={c.id} value={c.id}>{c.nombre}</option>)}
            </select>
          </div>
          <div>
            <label className="srtf-label">Saldo actual del cliente</label>
            <input className="srtf-input" disabled value={formatCOP(saldoCliente)} />
          </div>
          <div>
            <label className="srtf-label">Valor recibido</label>
            <input className="srtf-input" type="number" min="0" value={valor} onChange={(e) => setValor(e.target.value)} />
          </div>
          <div>
            <label className="srtf-label">Método</label>
            <select className="srtf-input" value={metodo} onChange={(e) => setMetodo(e.target.value)}>
              <option value="efectivo">Efectivo</option>
              <option value="transferencia">Transferencia</option>
              <option value="cheque">Cheque</option>
            </select>
          </div>
        </div>
        <label className="srtf-label">Concepto</label>
        <input className="srtf-input" value={concepto} onChange={(e) => setConcepto(e.target.value)} placeholder="Ej: Abono factura FV-000012" />
        <p className="srtf-hint">El pago se aplica al saldo general del cliente, no a una factura específica.</p>
        <button className="srtf-btn-primary" onClick={registrar}>Registrar recibo</button>
      </div>

      <div className="srtf-card">
        <h3>Recibos recientes</h3>
        {recientes.length === 0 && <p className="srtf-empty">No se han registrado recibos de caja.</p>}
        {recientes.map((r) => (
          <div key={r.id} className="srtf-row">
            <div>
              <div className="srtf-row-title">{r.numero} · {r.clienteNombre}</div>
              <div className="srtf-row-sub">{fmtDate(r.fecha)} · {r.concepto || "Sin concepto"}</div>
            </div>
            <div className="srtf-row-value ok">{formatCOP(r.valor)}</div>
          </div>
        ))}
      </div>
    </div>
  );
}

/* =========================== CARTERA =========================== */
function Cartera({ carteraPorCliente }) {
  const conSaldo = carteraPorCliente.filter((c) => c.facturado > 0).sort((a, b) => b.saldo - a.saldo);
  const total = carteraPorCliente.reduce((s, c) => s + Math.max(0, c.saldo), 0);

  return (
    <div>
      <PageHeader title="Cartera" subtitle={`Total pendiente por cobrar: ${formatCOP(total)}`} />
      <div className="srtf-card">
        {conSaldo.length === 0 && <p className="srtf-empty">Ningún cliente tiene ventas a crédito registradas.</p>}
        <table className="srtf-table">
          <thead><tr><th>Cliente</th><th>Facturado a crédito</th><th>Devuelto</th><th>Recibido</th><th>Saldo</th></tr></thead>
          <tbody>
            {conSaldo.map((c) => (
              <tr key={c.cliente.id} className={c.saldo > 0 ? "srtf-row-warn" : ""}>
                <td>{c.cliente.nombre}</td>
                <td>{formatCOP(c.facturado)}</td>
                <td>{formatCOP(c.devuelto)}</td>
                <td>{formatCOP(c.recibido)}</td>
                <td className={c.saldo > 0 ? "srtf-cell-warn" : "srtf-cell-ok"}>{formatCOP(c.saldo)}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

/* =========================== CLIENTES =========================== */
function Clientes({ clientes, persistClientes, ventas, cotizaciones, devoluciones, recibos, config, notify }) {
  const vacio = { nombre: "", nit: "", telefono: "", direccion: "", correo: "", formaPago: "contado", plazoDias: 30, listaPreciosId: "", vigente: true };
  const [form, setForm] = useState(null);          // null | { id|null, ...campos }
  const [f, setF] = useState(vacio);
  const [filtroEstado, setFiltroEstado] = useState("vigentes");
  const [busca, setBusca] = useState("");
  const [aviso, setAviso] = useState(null);         // cliente que no se puede eliminar
  const [porEliminar, setPorEliminar] = useState(null);
  const listas = listasDePrecios(config);

  const movimientos = (id) =>
    (ventas || []).filter((v) => v.clienteId === id).length +
    (cotizaciones || []).filter((v) => v.clienteId === id).length +
    (devoluciones || []).filter((v) => v.clienteId === id).length +
    (recibos || []).filter((v) => v.clienteId === id).length;

  const visibles = clientes
    .filter((c) => c.id !== "cli-generico")
    .filter((c) => (filtroEstado === "todos" ? true : filtroEstado === "vigentes" ? clienteVigente(c) : !clienteVigente(c)))
    .filter((c) => { const s = busca.trim().toLowerCase(); return !s || (c.nombre || "").toLowerCase().includes(s) || (c.nit || "").toLowerCase().includes(s); });
  const nVigentes = clientes.filter((c) => c.id !== "cli-generico" && clienteVigente(c)).length;
  const nNo = clientes.filter((c) => c.id !== "cli-generico" && !clienteVigente(c)).length;

  function abrir(c) {
    setF(c ? { ...vacio, ...c, plazoDias: c.plazoDias || 30, vigente: clienteVigente(c) } : vacio);
    setForm(c ? c.id : "nuevo");
  }
  function guardar() {
    if (!f.nombre.trim()) { notify("Indica el nombre del cliente", "error"); return; }
    const dup = f.nit.trim() && clientes.find((c) => c.id !== form && (c.nit || "").trim() === f.nit.trim());
    if (dup) { notify(`Ya existe un cliente con ese NIT: ${dup.nombre}`, "error"); return; }
    if (f.formaPago === "credito" && !(Number(f.plazoDias) > 0)) { notify("Indica el plazo de crédito en días", "error"); return; }
    const dato = {
      nombre: f.nombre.trim(), nit: f.nit.trim(), telefono: f.telefono.trim(), direccion: f.direccion.trim(), correo: (f.correo || "").trim(),
      formaPago: f.formaPago, plazoDias: f.formaPago === "credito" ? Number(f.plazoDias) : null, listaPreciosId: f.listaPreciosId || "", vigente: f.vigente !== false,
    };
    if (form === "nuevo") { persistClientes([...clientes, { id: uid(), ...dato }]); notify("Cliente creado"); }
    else { persistClientes(clientes.map((c) => (c.id === form ? { ...c, ...dato } : c))); notify("Cliente actualizado"); }
    setForm(null);
  }
  function pedirEliminar(c) {
    if (movimientos(c.id) > 0) setAviso(c); else setPorEliminar(c);
  }
  function eliminar() {
    persistClientes(clientes.filter((c) => c.id !== porEliminar.id));
    notify(`Cliente "${porEliminar.nombre}" eliminado`);
    setPorEliminar(null);
  }
  function cambiarVigencia(c, vigente) {
    persistClientes(clientes.map((x) => (x.id === c.id ? { ...x, vigente } : x)));
    notify(vigente ? `"${c.nombre}" quedó vigente` : `"${c.nombre}" quedó no vigente: ya no aparece al facturar ni para los vendedores`);
    setAviso(null);
  }

  return (
    <div>
      <PageHeader title="Clientes" subtitle={`${nVigentes} vigentes${nNo ? ` · ${nNo} no vigentes` : ""}`}
        action={<button className="srtf-btn-primary" onClick={() => abrir(null)}>+ Nuevo cliente</button>} />
      <div className="srtf-card">
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 12, alignItems: "center" }}>
          <input className="srtf-input" style={{ flex: 1, minWidth: 180, marginBottom: 0 }} placeholder="Buscar por nombre o NIT…" value={busca} onChange={(e) => setBusca(e.target.value)} />
          {[["vigentes", "Vigentes"], ["no", "No vigentes"], ["todos", "Todos"]].map(([k, l]) => (
            <button key={k} className={filtroEstado === k ? "srtf-btn-primary" : "srtf-btn-secondary"} onClick={() => setFiltroEstado(k)}>{l}</button>
          ))}
        </div>
        <div style={{ overflowX: "auto" }}>
          <table className="srtf-table">
            <thead><tr><th>Nombre</th><th>NIT / CC</th><th>Teléfono</th><th>Forma de pago</th><th>Lista de precios</th><th>Estado</th><th></th></tr></thead>
            <tbody>
              {visibles.map((c) => {
                const l = listas.find((x) => x.id === c.listaPreciosId);
                return (
                  <tr key={c.id} style={{ opacity: clienteVigente(c) ? 1 : 0.6 }}>
                    <td>{c.nombre}<div className="srtf-row-sub">{c.direccion}</div></td>
                    <td>{c.nit}</td><td>{c.telefono}</td>
                    <td>{c.formaPago === "credito" ? `Crédito ${c.plazoDias || 30} d` : "Contado"}</td>
                    <td>{l ? l.nombre : <span className="srtf-row-sub">Precio base</span>}</td>
                    <td><span className={"srtf-badge " + (clienteVigente(c) ? "ok" : "off")}>{clienteVigente(c) ? "Vigente" : "No vigente"}</span></td>
                    <td style={{ whiteSpace: "nowrap", textAlign: "right" }}>
                      <button className="srtf-btn-secondary" onClick={() => abrir(c)}>Editar</button>{" "}
                      <button className="srtf-icon-btn" title="Eliminar" onClick={() => pedirEliminar(c)}>✕</button>
                    </td>
                  </tr>
                );
              })}
              {visibles.length === 0 && <tr><td colSpan={7} className="srtf-row-sub">No hay clientes en esta lista.</td></tr>}
            </tbody>
          </table>
        </div>
      </div>

      {form && (
        <div className="srtf-modal-backdrop">
          <div className="srtf-modal">
            <h3>{form === "nuevo" ? "Nuevo cliente" : "Editar cliente"}</h3>
            <label className="srtf-label">Nombre / Razón social</label>
            <input className="srtf-input" value={f.nombre} onChange={(e) => setF({ ...f, nombre: e.target.value })} />
            <div className="srtf-formgrid">
              <div><label className="srtf-label">NIT / Cédula</label><input className="srtf-input" value={f.nit} onChange={(e) => setF({ ...f, nit: e.target.value })} /></div>
              <div><label className="srtf-label">Teléfono</label><input className="srtf-input" value={f.telefono} onChange={(e) => setF({ ...f, telefono: e.target.value })} /></div>
              <div><label className="srtf-label">Correo</label><input className="srtf-input" value={f.correo || ""} onChange={(e) => setF({ ...f, correo: e.target.value })} /></div>
              <div><label className="srtf-label">Dirección</label><input className="srtf-input" value={f.direccion} onChange={(e) => setF({ ...f, direccion: e.target.value })} /></div>
            </div>
            <div style={{ borderTop: "1px solid #E3E8EB", margin: "6px 0 10px", paddingTop: 10 }}>
              <strong style={{ fontSize: 13 }}>Condiciones comerciales</strong>
              <div className="srtf-formgrid" style={{ marginTop: 6 }}>
                <div>
                  <label className="srtf-label">Forma de pago</label>
                  <select className="srtf-input" value={f.formaPago} onChange={(e) => setF({ ...f, formaPago: e.target.value })}>
                    <option value="contado">Contado</option>
                    <option value="credito">Crédito</option>
                  </select>
                </div>
                {f.formaPago === "credito" && (
                  <div>
                    <label className="srtf-label">Plazo (días)</label>
                    <select className="srtf-input" value={PLAZOS_CREDITO.includes(Number(f.plazoDias)) ? f.plazoDias : "otro"} onChange={(e) => e.target.value !== "otro" && setF({ ...f, plazoDias: Number(e.target.value) })}>
                      {PLAZOS_CREDITO.map((d) => <option key={d} value={d}>{d} días</option>)}
                      <option value="otro">Otro…</option>
                    </select>
                    {!PLAZOS_CREDITO.includes(Number(f.plazoDias)) && <input className="srtf-input" type="number" min="1" style={{ marginTop: 6 }} value={f.plazoDias} onChange={(e) => setF({ ...f, plazoDias: e.target.value })} />}
                  </div>
                )}
                <div style={{ gridColumn: "1 / -1" }}>
                  <label className="srtf-label">Lista de precios</label>
                  <select className="srtf-input" value={f.listaPreciosId || ""} onChange={(e) => setF({ ...f, listaPreciosId: e.target.value })}>
                    <option value="">Precio base (sin lista)</option>
                    {listas.map((l) => <option key={l.id} value={l.id}>{l.nombre}</option>)}
                  </select>
                  {listas.length === 0 && <div className="srtf-row-sub">Aún no hay listas. Créalas en Inventario → Lista de precios.</div>}
                </div>
              </div>
            </div>
            {form !== "nuevo" && (
              <label style={{ display: "flex", gap: 8, alignItems: "center", fontSize: 14 }}>
                <input type="checkbox" checked={f.vigente !== false} onChange={(e) => setF({ ...f, vigente: e.target.checked })} />
                Cliente vigente <span className="srtf-row-sub">(desmárcalo si ya no compra o cerró su negocio)</span>
              </label>
            )}
            <div className="srtf-modal-actions">
              <button className="srtf-btn-secondary" onClick={() => setForm(null)}>Cancelar</button>
              <button className="srtf-btn-primary" onClick={guardar}>Guardar</button>
            </div>
          </div>
        </div>
      )}

      {aviso && (
        <div className="srtf-modal-backdrop">
          <div className="srtf-modal">
            <h3>No se puede eliminar</h3>
            <p style={{ fontSize: 14 }}><strong>{aviso.nombre}</strong> ya tiene movimientos registrados (facturas, recibos u otros), y borrarlo dañaría esa historia. Lo que sí puedes hacer es dejarlo como <strong>No vigente</strong>: conserva su historial, pero ya no aparece al facturar ni para los vendedores.</p>
            <div className="srtf-modal-actions">
              <button className="srtf-btn-secondary" onClick={() => setAviso(null)}>Cancelar</button>
              {clienteVigente(aviso)
                ? <button className="srtf-btn-primary" onClick={() => cambiarVigencia(aviso, false)}>Marcar como No vigente</button>
                : <button className="srtf-btn-primary" onClick={() => cambiarVigencia(aviso, true)}>Volver a Vigente</button>}
            </div>
          </div>
        </div>
      )}
      {porEliminar && (
        <div className="srtf-modal-backdrop">
          <div className="srtf-modal">
            <h3>Eliminar cliente</h3>
            <p style={{ fontSize: 14 }}>¿Eliminar a <strong>{porEliminar.nombre}</strong>? No tiene movimientos, así que se puede borrar sin afectar nada. Esta acción no se puede deshacer.</p>
            <div className="srtf-modal-actions">
              <button className="srtf-btn-secondary" onClick={() => setPorEliminar(null)}>Cancelar</button>
              <button className="srtf-btn-primary" style={{ background: "#B3261E" }} onClick={eliminar}>Sí, eliminar</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

/* =========================== PROVEEDORES =========================== */
function Proveedores({ proveedores, persistProveedores, notify }) {
  const [showForm, setShowForm] = useState(false);
  const [f, setF] = useState({ nombre: "", nit: "", telefono: "" });

  function guardar() {
    if (!f.nombre.trim()) { notify("Indica el nombre del proveedor", "error"); return; }
    persistProveedores([...proveedores, { id: uid(), ...f }]);
    notify("Proveedor creado");
    setF({ nombre: "", nit: "", telefono: "" });
    setShowForm(false);
  }

  return (
    <div>
      <PageHeader title="Proveedores" subtitle={`${proveedores.length} proveedores registrados`}
        action={<button className="srtf-btn-primary" onClick={() => setShowForm(true)}>+ Nuevo proveedor</button>} />
      <div className="srtf-card">
        <table className="srtf-table">
          <thead><tr><th>Nombre</th><th>NIT</th><th>Teléfono</th></tr></thead>
          <tbody>
            {proveedores.map((p) => (
              <tr key={p.id}><td>{p.nombre}</td><td>{p.nit}</td><td>{p.telefono}</td></tr>
            ))}
          </tbody>
        </table>
      </div>
      {showForm && (
        <div className="srtf-modal-backdrop">
          <div className="srtf-modal">
            <h3>Nuevo proveedor</h3>
            <label className="srtf-label">Nombre</label>
            <input className="srtf-input" value={f.nombre} onChange={(e) => setF({ ...f, nombre: e.target.value })} />
            <label className="srtf-label">NIT</label>
            <input className="srtf-input" value={f.nit} onChange={(e) => setF({ ...f, nit: e.target.value })} />
            <label className="srtf-label">Teléfono</label>
            <input className="srtf-input" value={f.telefono} onChange={(e) => setF({ ...f, telefono: e.target.value })} />
            <div className="srtf-modal-actions">
              <button className="srtf-btn-secondary" onClick={() => setShowForm(false)}>Cancelar</button>
              <button className="srtf-btn-primary" onClick={guardar}>Guardar</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

/* =========================== PRICING SUGERIDO =========================== */
const DECISION_BADGE = {
  "Mantener": "ok",
  "Subir precio": "warn",
  "Aumentar rotación": "warn",
  "Reducir inventario": "warn",
  "Liquidar": "off",
  "Sin historial": "off",
};

function Pricing({ productos, ventas, pricingConfig, notify }) {
  const [search, setSearch] = useState("");
  const [page, setPage] = useState(1);
  const [detalle, setDetalle] = useState(null);
  const [soloAccionables, setSoloAccionables] = useState(false);
  const perPage = 50;

  const datos = useMemo(() => {
    const desde365 = fechaHaceDias(365);
    const desde90 = fechaHaceDias(90);
    const unidades90 = new Map();
    const facturasPorProducto = new Map();

    for (const v of ventas) {
      if (v.fecha < desde365) continue;
      for (const i of v.items) {
        if (!facturasPorProducto.has(i.productoId)) facturasPorProducto.set(i.productoId, new Set());
        facturasPorProducto.get(i.productoId).add(v.id);
        if (v.fecha >= desde90) {
          unidades90.set(i.productoId, (unidades90.get(i.productoId) || 0) + Number(i.cantidad));
        }
      }
    }

    return productos.map((p) => {
      const promedioDiario = (unidades90.get(p.id) || 0) / 90;
      const unidadesAnuales = Math.round(promedioDiario * 365);
      const vecesVendidoAnual = facturasPorProducto.get(p.id)?.size || 0;
      const calc = calcularPricingSKU(p, unidadesAnuales, vecesVendidoAnual, pricingConfig);
      return { ...p, vecesVendidoAnual, ...calc };
    });
  }, [productos, ventas, pricingConfig]);

  const filtrados = useMemo(() => {
    const s = search.toLowerCase();
    return datos
      .filter((d) => !s || d.nombre.toLowerCase().includes(s) || d.codigo.toLowerCase().includes(s))
      .filter((d) => !soloAccionables || (d.decision !== "Mantener" && d.decision !== "Sin historial"));
  }, [datos, search, soloAccionables]);

  const totalPages = Math.max(1, Math.ceil(filtrados.length / perPage));
  const pageItems = filtrados.slice((page - 1) * perPage, page * perPage);

  const resumen = useMemo(() => {
    const r = {};
    for (const d of datos) r[d.decision] = (r[d.decision] || 0) + 1;
    return r;
  }, [datos]);

  return (
    <div>
      <PageHeader title="Pricing sugerido" subtitle="Precio recomendado por SKU según costo, rotación, capital invertido y ROI objetivo" />

      <div className="srtf-grid-cards">
        <MetricCard label="Subir precio" value={String(resumen["Subir precio"] || 0)} tone={resumen["Subir precio"] ? "warn" : "ok"} />
        <MetricCard label="Aumentar rotación" value={String(resumen["Aumentar rotación"] || 0)} tone={resumen["Aumentar rotación"] ? "warn" : "ok"} />
        <MetricCard label="Reducir inventario" value={String(resumen["Reducir inventario"] || 0)} tone={resumen["Reducir inventario"] ? "warn" : "ok"} />
        <MetricCard label="Liquidar" value={String(resumen["Liquidar"] || 0)} tone={resumen["Liquidar"] ? "warn" : "ok"} />
        <MetricCard label="Mantener" value={String(resumen["Mantener"] || 0)} />
      </div>

      <div className="srtf-card">
        <p className="srtf-hint">
          Se basa en el historial de ventas de tu propio negocio (últimos 90 y 365 días) — no en datos externos del mercado. <strong>Rotación</strong>: unidades vendidas al año ÷ existencia actual. <strong>Días de inventario</strong>: cuánto duraría el stock al ritmo actual. <strong>Veces que se vendió en el año</strong>: número de facturas distintas que incluyeron el producto en los últimos 365 días. <strong>GMROI</strong>: retorno real actual sobre el capital invertido en ese SKU. El precio recomendado combina tu precio actual (mercado) y el precio que exige tu ROI objetivo, dando más peso al mercado cuando el producto rota rápido, y más peso al objetivo financiero cuando rota lento.
        </p>
        <div className="srtf-inline-form">
          <input className="srtf-input" placeholder="Buscar producto…" value={search} onChange={(e) => { setSearch(e.target.value); setPage(1); }} />
          <label className="srtf-permitem" style={{ whiteSpace: "nowrap" }}>
            <input type="checkbox" checked={soloAccionables} onChange={(e) => { setSoloAccionables(e.target.checked); setPage(1); }} />
            Solo mostrar los que necesitan acción
          </label>
        </div>

        {pageItems.length === 0 && <p className="srtf-empty">No hay productos para mostrar con este filtro.</p>}
        {pageItems.length > 0 && (
          <>
            <table className="srtf-table">
              <thead><tr><th>Producto</th><th>Costo</th><th>Precio actual</th><th>Rotación anual</th><th>Margen actual</th><th>GMROI</th><th>Precio recomendado</th><th>Decisión</th><th></th></tr></thead>
              <tbody>
                {pageItems.map((d) => (
                  <tr key={d.id}>
                    <td>{d.nombre}<div className="srtf-row-sub">{d.codigo}</div></td>
                    <td>{formatCOP(d.costo)}</td>
                    <td>{formatCOP(d.precio)}</td>
                    <td>{d.rotacionAnual === Infinity ? "—" : d.rotacionAnual.toFixed(1)}x</td>
                    <td>{d.margenActual.toFixed(1)}%</td>
                    <td>{d.gmroi == null ? "—" : `${d.gmroi.toFixed(0)}%`}</td>
                    <td>{d.precioRecomendado == null ? "—" : formatCOP(d.precioRecomendado)}</td>
                    <td><span className={"srtf-badge " + (DECISION_BADGE[d.decision] || "off")}>{d.decision}</span></td>
                    <td><button className="srtf-btn-secondary" onClick={() => setDetalle(d)}>Ver tarjeta</button></td>
                  </tr>
                ))}
              </tbody>
            </table>
            <div className="srtf-pagination">
              <button className="srtf-btn-secondary" disabled={page <= 1} onClick={() => setPage((p) => p - 1)}>Anterior</button>
              <span>Página {page} de {totalPages}</span>
              <button className="srtf-btn-secondary" disabled={page >= totalPages} onClick={() => setPage((p) => p + 1)}>Siguiente</button>
            </div>
          </>
        )}
      </div>

      {detalle && <TarjetaPricing sku={detalle} pricingConfig={pricingConfig} onClose={() => setDetalle(null)} />}
    </div>
  );
}

function TarjetaPricing({ sku, pricingConfig, onClose }) {
  const d = sku;
  return (
    <div className="srtf-modal-backdrop">
      <div className="srtf-modal wide">
        <h3>{d.nombre}</h3>
        <p className="srtf-row-sub" style={{ marginTop: -8, marginBottom: 14 }}>{d.codigo} · {d.categoria}</p>

        <div className="srtf-pricingcard-grid">
          <div className="srtf-pricingcard-item"><span>Costo puesto</span><strong>{formatCOP(d.costo)}</strong></div>
          <div className="srtf-pricingcard-item"><span>Precio actual</span><strong>{formatCOP(d.precio)}</strong></div>
          <div className="srtf-pricingcard-item"><span>Rango de mercado</span><strong>{formatCOP(d.mercadoMin)} – {formatCOP(d.mercadoMax)}</strong></div>
          <div className="srtf-pricingcard-item"><span>Rotación anual estimada</span><strong>{d.rotacionAnual === Infinity ? "—" : `${d.rotacionAnual.toFixed(2)}x`}</strong></div>
          <div className="srtf-pricingcard-item"><span>Días de inventario</span><strong>{d.diasInventario == null ? "—" : `${Math.round(d.diasInventario)} días`}</strong></div>
          <div className="srtf-pricingcard-item"><span>Veces que se vendió en el año</span><strong>{d.vecesVendidoAnual}</strong></div>
          <div className="srtf-pricingcard-item"><span>Capital invertido</span><strong>{formatCOP(d.capitalInvertido)}</strong></div>
          <div className="srtf-pricingcard-item"><span>Margen actual</span><strong>{d.margenActual.toFixed(1)}%</strong></div>
          <div className="srtf-pricingcard-item"><span>GMROI (actual)</span><strong>{d.gmroi == null ? "—" : `${d.gmroi.toFixed(0)}%`}</strong></div>
          <div className="srtf-pricingcard-item"><span>ROI objetivo</span><strong>{pricingConfig.roiObjetivoAnual}%</strong></div>
          <div className="srtf-pricingcard-item"><span>Precio mínimo</span><strong>{d.precioMinimo == null ? "—" : formatCOP(d.precioMinimo)}</strong></div>
          <div className="srtf-pricingcard-item"><span>Precio objetivo</span><strong>{d.precioObjetivo == null ? "—" : formatCOP(d.precioObjetivo)}</strong></div>
          <div className="srtf-pricingcard-item destacado"><span>Precio recomendado</span><strong>{d.precioRecomendado == null ? "—" : formatCOP(d.precioRecomendado)}</strong></div>
          <div className="srtf-pricingcard-item"><span>Precio máximo</span><strong>{formatCOP(d.mercadoMax)}</strong></div>
          <div className="srtf-pricingcard-item"><span>Venta anual necesaria</span><strong>{d.ventaAnualNecesaria == null ? "—" : `${d.ventaAnualNecesaria} un.`}</strong></div>
          <div className="srtf-pricingcard-item"><span>Capital máximo recomendado</span><strong>{d.capitalMaximoRecomendado == null ? "—" : formatCOP(d.capitalMaximoRecomendado)}</strong></div>
        </div>

        <div className="srtf-pricingcard-decision">
          <span>Decisión sugerida</span>
          <span className={"srtf-badge " + (DECISION_BADGE[d.decision] || "off")} style={{ fontSize: 13 }}>{d.decision}</span>
        </div>

        <p className="srtf-hint">
          Esta sugerencia se calcula con tu historial de ventas y las variables definidas en Configuración → Pricing. No reemplaza tu criterio comercial — revísala antes de aplicar un cambio de precio.
        </p>

        <div className="srtf-modal-actions">
          <button className="srtf-btn-secondary" onClick={onClose}>Cerrar</button>
        </div>
      </div>
    </div>
  );
}

/* =========================== CONFIGURACIÓN =========================== */
const RESPONSABILIDADES_TRIBUTARIAS = [
  "",
  "Responsable de IVA",
  "No responsable de IVA",
  "Régimen Simple de Tributación (RST)",
  "Gran contribuyente",
  "Autorretenedor",
  "No aplica / persona natural",
];

function Configuracion({ empresa, persistEmpresa, numeracion, persistNumeracion, plantilla, persistPlantilla, usuarios, persistUsuarios, usuarioActual, pricingConfig, persistPricingConfig, ventas, persistVentas, clientes, persistClientes, productos, persistProductos, importaciones, persistImportaciones, exportarDatos, notify }) {
  const [submodulo, setSubmodulo] = useState("empresa");
  const [f, setF] = useState(empresa);
  const [dirty, setDirty] = useState(false);

  function actualizar(campo, valor) {
    setF((prev) => ({ ...prev, [campo]: valor }));
    setDirty(true);
  }

  function guardar() {
    if (!f.nombre.trim()) { notify("El nombre de la empresa es obligatorio", "error"); return; }
    persistEmpresa(f);
    setDirty(false);
    notify("Datos de la empresa actualizados");
  }

  return (
    <div>
      <PageHeader title="Configuración" subtitle="Ajustes generales del sistema" />

      <div className="srtf-card">
        <div className="srtf-reportmodules">
          <button className={"srtf-reportmodule" + (submodulo === "empresa" ? " active" : "")} onClick={() => setSubmodulo("empresa")}>Empresa</button>
          <button className={"srtf-reportmodule" + (submodulo === "facturas" ? " active" : "")} onClick={() => setSubmodulo("facturas")}>Facturas</button>
          <button className={"srtf-reportmodule" + (submodulo === "usuarios" ? " active" : "")} onClick={() => setSubmodulo("usuarios")}>Usuarios</button>
          <button className={"srtf-reportmodule" + (submodulo === "pricing" ? " active" : "")} onClick={() => setSubmodulo("pricing")}>Pricing</button>
          <button className={"srtf-reportmodule" + (submodulo === "importar" ? " active" : "")} onClick={() => setSubmodulo("importar")}>Importar historial</button>
        </div>
      </div>

      {submodulo === "empresa" && (
        <div className="srtf-card">
          <h3>Datos de la empresa</h3>
          <p className="srtf-hint">Esta información aparece en las facturas de venta que se generan desde Caja.</p>

          <label className="srtf-label">Nombre / Razón social</label>
          <input className="srtf-input" value={f.nombre} onChange={(e) => actualizar("nombre", e.target.value)} />

          <div className="srtf-formgrid">
            <div>
              <label className="srtf-label">NIT</label>
              <input className="srtf-input" value={f.nit} onChange={(e) => actualizar("nit", e.target.value)} placeholder="900.123.456-7" />
            </div>
            <div>
              <label className="srtf-label">Correo</label>
              <input className="srtf-input" type="email" value={f.correo} onChange={(e) => actualizar("correo", e.target.value)} placeholder="contacto@empresa.com" />
            </div>
            <div>
              <label className="srtf-label">Responsabilidad tributaria</label>
              <select className="srtf-input" value={f.responsabilidadTributaria} onChange={(e) => actualizar("responsabilidadTributaria", e.target.value)}>
                {RESPONSABILIDADES_TRIBUTARIAS.map((r) => <option key={r} value={r}>{r || "Sin definir"}</option>)}
              </select>
            </div>
          </div>

          <label className="srtf-label">Dirección</label>
          <input className="srtf-input" value={f.direccion} onChange={(e) => actualizar("direccion", e.target.value)} placeholder="Dirección de la empresa" />

          <button className="srtf-btn-primary" onClick={guardar} disabled={!dirty}>Guardar cambios</button>
        </div>
      )}

      {submodulo === "facturas" && (
        <ConfiguracionFacturas
          empresa={empresa}
          numeracion={numeracion}
          persistNumeracion={persistNumeracion}
          plantilla={plantilla}
          persistPlantilla={persistPlantilla}
          notify={notify}
        />
      )}

      {submodulo === "usuarios" && (
        <ConfiguracionUsuarios
          usuarios={usuarios}
          persistUsuarios={persistUsuarios}
          usuarioActual={usuarioActual}
          notify={notify}
        />
      )}

      {submodulo === "pricing" && (
        <ConfiguracionPricing pricingConfig={pricingConfig} persistPricingConfig={persistPricingConfig} notify={notify} />
      )}

      {submodulo === "importar" && (
        <ImportarHistorial ventas={ventas} clientes={clientes} productos={productos} importaciones={importaciones} persistVentas={persistVentas} persistClientes={persistClientes} persistProductos={persistProductos} persistImportaciones={persistImportaciones} exportarDatos={exportarDatos} notify={notify} />
      )}
    </div>
  );
}

function ConfiguracionFacturas({ empresa, numeracion, persistNumeracion, plantilla, persistPlantilla, notify }) {
  const [seccion, setSeccion] = useState("numeracion");

  return (
    <div>
      <div className="srtf-card">
        <div className="srtf-reporttabs">
          <button className={"srtf-reporttab" + (seccion === "numeracion" ? " active" : "")} onClick={() => setSeccion("numeracion")}>Numeración de facturación</button>
          <button className={"srtf-reporttab" + (seccion === "plantillas" ? " active" : "")} onClick={() => setSeccion("plantillas")}>Plantillas</button>
        </div>
      </div>

      {seccion === "numeracion" && <ConfigNumeracion numeracion={numeracion} persistNumeracion={persistNumeracion} notify={notify} />}
      {seccion === "plantillas" && <ConfigPlantillas empresa={empresa} plantilla={plantilla} persistPlantilla={persistPlantilla} notify={notify} />}
    </div>
  );
}

function ConfiguracionUsuarios({ usuarios, persistUsuarios, usuarioActual, notify }) {
  const [formTarget, setFormTarget] = useState(null); // null=cerrado, {}=nuevo, objeto=editando
  const [confirmDeleteId, setConfirmDeleteId] = useState(null);

  function guardarUsuario(u) {
    if (u.id && usuarios.some((x) => x.id === u.id)) {
      persistUsuarios(usuarios.map((x) => (x.id === u.id ? u : x)));
      notify(`Usuario "${u.nombre}" actualizado`);
    } else {
      persistUsuarios([...usuarios, { ...u, id: uid() }]);
      notify(`Usuario "${u.nombre}" creado`);
    }
    setFormTarget(null);
  }

  function eliminarUsuario(u) {
    persistUsuarios(usuarios.filter((x) => x.id !== u.id));
    notify(`Usuario "${u.nombre}" eliminado`);
    setConfirmDeleteId(null);
  }

  return (
    <div>
      <div className="srtf-card">
        <h3>Usuarios y permisos</h3>
        <p className="srtf-hint">
          El usuario <strong>Administrador</strong> siempre tiene acceso a todo el sistema y no se puede eliminar. Para cada usuario adicional que crees, tú decides a cuáles módulos puede entrar (Ventas, Compras, Cartera, etc.).
        </p>
        <p className="srtf-hint" style={{ color: "#C0432F" }}>
          Importante: este control de acceso organiza el trabajo del equipo (evita que cada persona vea módulos que no le corresponden), pero <strong>no es un sistema de seguridad robusto</strong> — no lo uses para proteger información legalmente sensible, ya que no reemplaza una autenticación real con servidor.
        </p>
        <button className="srtf-btn-primary" onClick={() => setFormTarget({})}>+ Nuevo usuario</button>
      </div>

      <div className="srtf-card">
        <table className="srtf-table">
          <thead><tr><th>Nombre</th><th>Rol</th><th>Módulos permitidos</th><th></th></tr></thead>
          <tbody>
            {usuarios.map((u) => (
              <tr key={u.id}>
                <td>{u.nombre}{usuarioActual && usuarioActual.id === u.id ? " (tú)" : ""}</td>
                <td><span className={"srtf-badge " + (u.rol === "Administrador" ? "ok" : "off")}>{u.rol}</span></td>
                <td className="srtf-row-sub">
                  {u.rol === "Administrador" ? "Todos" : (TABS.filter((t) => u.permisos && u.permisos[t.id]).map((t) => t.label).join(", ") || "Ninguno")}
                </td>
                <td>
                  {confirmDeleteId === u.id ? (
                    <span style={{ display: "flex", gap: 6 }}>
                      <button className="srtf-btn-secondary" onClick={() => setConfirmDeleteId(null)}>No</button>
                      <button className="srtf-btn-primary" onClick={() => eliminarUsuario(u)}>Sí, eliminar</button>
                    </span>
                  ) : (
                    <span style={{ display: "flex", gap: 6 }}>
                      <button className="srtf-icon-btn" title="Editar" onClick={() => setFormTarget(u)}>✎</button>
                      {u.rol !== "Administrador" && (
                        <button className="srtf-icon-btn" title="Eliminar" onClick={() => setConfirmDeleteId(u.id)}>✕</button>
                      )}
                    </span>
                  )}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {formTarget && (
        <UsuarioForm
          usuario={formTarget}
          onCancel={() => setFormTarget(null)}
          onSave={guardarUsuario}
          notify={notify}
        />
      )}
    </div>
  );
}

function UsuarioForm({ usuario, onCancel, onSave, notify }) {
  const esAdmin = usuario.rol === "Administrador";
  const [nombre, setNombre] = useState(usuario.nombre || "");
  const [pin, setPin] = useState(usuario.pin || "");
  const [permisos, setPermisos] = useState(usuario.permisos || {});

  function togglePermiso(tabId) {
    setPermisos((prev) => ({ ...prev, [tabId]: !prev[tabId] }));
  }

  function submit() {
    if (!nombre.trim()) { notify("El nombre es obligatorio", "error"); return; }
    if (!/^\d{4,6}$/.test(pin)) { notify("El PIN debe tener entre 4 y 6 dígitos", "error"); return; }
    onSave({ ...usuario, nombre, pin, rol: usuario.rol || "Personalizado", permisos });
  }

  return (
    <div className="srtf-modal-backdrop">
      <div className="srtf-modal">
        <h3>{usuario.id ? `Editar usuario` : "Nuevo usuario"}</h3>

        <label className="srtf-label">Nombre</label>
        <input className="srtf-input" value={nombre} onChange={(e) => setNombre(e.target.value)} />

        <label className="srtf-label">PIN (4 a 6 dígitos)</label>
        <input className="srtf-input" inputMode="numeric" value={pin} onChange={(e) => setPin(e.target.value.replace(/\D/g, ""))} placeholder="Ej: 1234" />

        {esAdmin ? (
          <p className="srtf-hint">El Administrador siempre tiene acceso a todos los módulos.</p>
        ) : (
          <>
            <label className="srtf-label">Módulos permitidos</label>
            <div className="srtf-permgrid">
              {TABS.map((t) => (
                <label key={t.id} className="srtf-permitem">
                  <input type="checkbox" checked={!!permisos[t.id]} onChange={() => togglePermiso(t.id)} />
                  {t.label}
                </label>
              ))}
            </div>
          </>
        )}

        <div className="srtf-modal-actions">
          <button className="srtf-btn-secondary" onClick={onCancel}>Cancelar</button>
          <button className="srtf-btn-primary" onClick={submit}>Guardar</button>
        </div>
      </div>
    </div>
  );
}

function ConfiguracionPricing({ pricingConfig, persistPricingConfig, notify }) {
  const [f, setF] = useState(pricingConfig);
  const [dirty, setDirty] = useState(false);

  function actualizar(campo, valor) {
    setF((prev) => ({ ...prev, [campo]: Number(valor) }));
    setDirty(true);
  }

  function guardar() {
    persistPricingConfig(f);
    setDirty(false);
    notify("Configuración de pricing actualizada");
  }

  const pctEstructura = f.ventaObjetivoMensual > 0 ? (f.estructuraMensual / f.ventaObjetivoMensual) * 100 : 0;

  return (
    <div className="srtf-card">
      <h3>Motor de pricing</h3>
      <p className="srtf-hint">
        Estas variables alimentan el módulo <strong>"Pricing sugerido"</strong>, que calcula por cada SKU el precio mínimo, objetivo, recomendado y máximo según su costo, rotación, capital invertido y el ROI que le exiges al negocio.
      </p>

      <div className="srtf-formgrid">
        <div>
          <label className="srtf-label">Costos variables (% del precio)</label>
          <input className="srtf-input" type="number" min="0" step="0.1" value={f.costosVariablesPct} onChange={(e) => actualizar("costosVariablesPct", e.target.value)} />
        </div>
        <div>
          <label className="srtf-label">Estructura mensual ($)</label>
          <input className="srtf-input" type="number" min="0" value={f.estructuraMensual} onChange={(e) => actualizar("estructuraMensual", e.target.value)} />
        </div>
        <div>
          <label className="srtf-label">Venta objetivo mensual ($)</label>
          <input className="srtf-input" type="number" min="0" value={f.ventaObjetivoMensual} onChange={(e) => actualizar("ventaObjetivoMensual", e.target.value)} />
        </div>
        <div>
          <label className="srtf-label">ROI objetivo anual (%)</label>
          <input className="srtf-input" type="number" min="0" value={f.roiObjetivoAnual} onChange={(e) => actualizar("roiObjetivoAnual", e.target.value)} />
        </div>
        <div>
          <label className="srtf-label">Margen de seguridad (%)</label>
          <input className="srtf-input" type="number" min="0" value={f.margenSeguridadPct} onChange={(e) => actualizar("margenSeguridadPct", e.target.value)} />
        </div>
        <div>
          <label className="srtf-label">Banda de mercado (%)</label>
          <input className="srtf-input" type="number" min="0" value={f.bandaMercadoPct} onChange={(e) => actualizar("bandaMercadoPct", e.target.value)} />
        </div>
      </div>

      <div className="srtf-summary-line"><span>% de estructura sobre ventas (calculado)</span><span>{pctEstructura.toFixed(2)}%</span></div>

      <p className="srtf-hint" style={{ marginTop: 10 }}>
        <strong>Banda de mercado:</strong> el sistema no tiene acceso a precios de la competencia ni a datos externos del sector — el "rango de mercado" que verás por SKU es una franja alrededor de tu <strong>precio actual</strong> (± este porcentaje), no inteligencia de mercado real.
      </p>

      <button className="srtf-btn-primary" onClick={guardar} disabled={!dirty}>Guardar cambios</button>
    </div>
  );
}

function ConfigNumeracion({ numeracion, persistNumeracion, notify }) {
  const [f, setF] = useState(numeracion);
  const [dirty, setDirty] = useState(false);

  function actualizar(tipo, campo, valor) {
    setF((prev) => ({ ...prev, [tipo]: { ...prev[tipo], [campo]: campo === "prefijo" ? valor : Number(valor) } }));
    setDirty(true);
  }

  function guardar() {
    for (const tipo of Object.keys(f)) {
      if (!f[tipo].prefijo.trim()) { notify(`Falta el prefijo de "${f[tipo].label}"`, "error"); return; }
      if (f[tipo].siguiente < 1) { notify(`El siguiente consecutivo de "${f[tipo].label}" debe ser mayor a 0`, "error"); return; }
      if (f[tipo].digitos < 1 || f[tipo].digitos > 10) { notify(`Los dígitos de "${f[tipo].label}" deben estar entre 1 y 10`, "error"); return; }
    }
    persistNumeracion(f);
    setDirty(false);
    notify("Numeración de facturación actualizada");
  }

  return (
    <div className="srtf-card">
      <h3>Numeración de facturación</h3>
      <p className="srtf-hint">Personaliza el prefijo, el siguiente consecutivo y la cantidad de dígitos para cada tipo de documento. El consecutivo avanza solo cada vez que se crea un documento nuevo.</p>

      <table className="srtf-table">
        <thead><tr><th>Documento</th><th>Prefijo</th><th>Siguiente consecutivo</th><th>Dígitos</th><th>Ejemplo</th></tr></thead>
        <tbody>
          {Object.entries(f).map(([tipo, cfg]) => (
            <tr key={tipo}>
              <td>{cfg.label}</td>
              <td><input className="srtf-input-qty" style={{ width: 80 }} value={cfg.prefijo} onChange={(e) => actualizar(tipo, "prefijo", e.target.value)} /></td>
              <td><input type="number" min="1" className="srtf-input-qty" value={cfg.siguiente} onChange={(e) => actualizar(tipo, "siguiente", e.target.value)} /></td>
              <td><input type="number" min="1" max="10" className="srtf-input-qty" value={cfg.digitos} onChange={(e) => actualizar(tipo, "digitos", e.target.value)} /></td>
              <td className="srtf-row-sub">{formatNumeroDoc(cfg)}</td>
            </tr>
          ))}
        </tbody>
      </table>

      <button className="srtf-btn-primary" onClick={guardar} disabled={!dirty}>Guardar cambios</button>
    </div>
  );
}

function ConfigPlantillas({ empresa, plantilla, persistPlantilla, notify }) {
  const [f, setF] = useState(plantilla);
  const [dirty, setDirty] = useState(false);

  function actualizar(campo, valor) {
    setF((prev) => ({ ...prev, [campo]: valor }));
    setDirty(true);
  }

  function guardar() {
    persistPlantilla(f);
    setDirty(false);
    notify("Plantilla de impresión actualizada");
  }

  const ventaEjemplo = {
    numero: "FV-000123",
    fecha: todayISO(),
    hora: "14:32",
    clienteNombre: "Cliente Mostrador",
    metodoPago: "efectivo",
    items: [
      { codigo: "SL-00001", nombre: "Producto de ejemplo", cantidad: 2, precio: 32000 },
      { codigo: "SL-00010", nombre: "Tubo PVC presión 1/2 x 6m", cantidad: 3, precio: 14500 },
    ],
    subtotal: 107500,
    descuento: 0,
    total: 107500,
  };

  return (
    <div className="srtf-twocol">
      <div className="srtf-card">
        <h3>Plantilla de impresión (tirilla)</h3>
        <p className="srtf-hint">Tamaño fijo: 80mm (impresora térmica de tirilla). Estilo: moderno y estructurado.</p>

        <label className="srtf-label">Mensaje de pie de página</label>
        <input className="srtf-input" value={f.piePersonalizado} onChange={(e) => actualizar("piePersonalizado", e.target.value)} placeholder="¡Gracias por su compra!" />

        <div className="srtf-togglerow" style={{ marginBottom: 10 }}>
          <div className="srtf-row-title">Mostrar NIT</div>
          <label className="srtf-switch">
            <input type="checkbox" checked={f.mostrarNit} onChange={(e) => actualizar("mostrarNit", e.target.checked)} />
            <span className="srtf-switch-track"><span className="srtf-switch-thumb"></span></span>
          </label>
        </div>
        <div className="srtf-togglerow" style={{ marginBottom: 10 }}>
          <div className="srtf-row-title">Mostrar responsabilidad tributaria</div>
          <label className="srtf-switch">
            <input type="checkbox" checked={f.mostrarResponsabilidad} onChange={(e) => actualizar("mostrarResponsabilidad", e.target.checked)} />
            <span className="srtf-switch-track"><span className="srtf-switch-thumb"></span></span>
          </label>
        </div>
        <div className="srtf-togglerow" style={{ marginBottom: 10 }}>
          <div className="srtf-row-title">Mostrar correo</div>
          <label className="srtf-switch">
            <input type="checkbox" checked={f.mostrarCorreo} onChange={(e) => actualizar("mostrarCorreo", e.target.checked)} />
            <span className="srtf-switch-track"><span className="srtf-switch-thumb"></span></span>
          </label>
        </div>
        <div className="srtf-togglerow" style={{ marginBottom: 10 }}>
          <div className="srtf-row-title">Mostrar dirección</div>
          <label className="srtf-switch">
            <input type="checkbox" checked={f.mostrarDireccion} onChange={(e) => actualizar("mostrarDireccion", e.target.checked)} />
            <span className="srtf-switch-track"><span className="srtf-switch-thumb"></span></span>
          </label>
        </div>

        <button className="srtf-btn-primary" onClick={guardar} disabled={!dirty}>Guardar cambios</button>
      </div>

      <div className="srtf-card">
        <h3>Vista previa</h3>
        <TirillaRecibo venta={ventaEjemplo} empresa={empresa} plantilla={f} />
      </div>
    </div>
  );
}

/* =========================== FINANZAS =========================== */
const ESTADOS_FINANCIEROS = [
  { id: "resultados", label: "Estado de Resultados" },
  { id: "balance", label: "Balance General" },
  { id: "flujo", label: "Flujo de Caja" },
];

function Finanzas({ ventas, devoluciones, compras, egresos, productos, carteraTotal }) {
  const [submodulo, setSubmodulo] = useState("estados");
  const [estado, setEstado] = useState("resultados");
  const [desde, setDesde] = useState(primerDiaMes());
  const [hasta, setHasta] = useState(todayISO());

  return (
    <div>
      <PageHeader title="Finanzas" subtitle="Módulo de finanzas · Submódulo: Estados financieros" />

      <div className="srtf-card">
        <div className="srtf-reportmodules">
          <button className={"srtf-reportmodule" + (submodulo === "estados" ? " active" : "")} onClick={() => setSubmodulo("estados")}>Estados financieros</button>
        </div>

        {submodulo === "estados" && (
          <>
            {estado !== "balance" && (
              <div className="srtf-inline-form">
                <div>
                  <label className="srtf-label">Desde</label>
                  <input type="date" className="srtf-input" value={desde} onChange={(e) => setDesde(e.target.value)} />
                </div>
                <div>
                  <label className="srtf-label">Hasta</label>
                  <input type="date" className="srtf-input" value={hasta} onChange={(e) => setHasta(e.target.value)} />
                </div>
              </div>
            )}
            <div className="srtf-reporttabs">
              {ESTADOS_FINANCIEROS.map((e) => (
                <button key={e.id} className={"srtf-reporttab" + (estado === e.id ? " active" : "")} onClick={() => setEstado(e.id)}>
                  {e.label}
                </button>
              ))}
            </div>
          </>
        )}
      </div>

      {submodulo === "estados" && estado === "resultados" && (
        <EstadoResultados ventas={ventas} devoluciones={devoluciones} egresos={egresos} productos={productos} desde={desde} hasta={hasta} />
      )}
      {submodulo === "estados" && estado === "balance" && (
        <BalanceGeneral productos={productos} compras={compras} carteraTotal={carteraTotal} />
      )}
      {submodulo === "estados" && estado === "flujo" && (
        <FlujoDeCaja ventas={ventas} compras={compras} egresos={egresos} desde={desde} hasta={hasta} />
      )}
    </div>
  );
}

function EstadoResultados({ ventas, devoluciones, egresos, productos, desde, hasta }) {
  const ventasPeriodo = ventas.filter((v) => v.fecha >= desde && v.fecha <= hasta);
  const devolucionesPeriodo = devoluciones.filter((d) => d.fecha >= desde && d.fecha <= hasta);
  const egresosPeriodo = egresos.filter((e) => e.fecha >= desde && e.fecha <= hasta);

  const ventasBrutas = ventasPeriodo.reduce((s, v) => s + v.subtotal, 0);
  const descuentos = ventasPeriodo.reduce((s, v) => s + v.descuento, 0);
  const devolucionesTotal = devolucionesPeriodo.reduce((s, d) => s + d.total, 0);
  const ventasNetas = ventasBrutas - descuentos - devolucionesTotal;

  const costoVentas = ventasPeriodo.reduce((s, v) => {
    return s + v.items.reduce((s2, i) => {
      const prod = productos.find((p) => p.id === i.productoId);
      return s2 + Number(i.cantidad) * (prod ? prod.costo : 0);
    }, 0);
  }, 0);

  const utilidadBruta = ventasNetas - costoVentas;
  const margenBruto = ventasNetas ? (utilidadBruta / ventasNetas) * 100 : 0;

  const gastosPorCategoria = {};
  for (const e of egresosPeriodo) {
    gastosPorCategoria[e.categoria] = (gastosPorCategoria[e.categoria] || 0) + e.valor;
  }
  const gastosOperacionales = egresosPeriodo.reduce((s, e) => s + e.valor, 0);

  const utilidadOperacional = utilidadBruta - gastosOperacionales;
  const margenNeto = ventasNetas ? (utilidadOperacional / ventasNetas) * 100 : 0;

  return (
    <div className="srtf-card">
      <h3>Estado de Resultados</h3>
      <p className="srtf-hint">Del {fmtDate(desde)} al {fmtDate(hasta)}. El costo de ventas usa el costo <strong>actual</strong> de cada producto en Inventario, no el costo histórico exacto de cada venta.</p>

      <div className="srtf-estado-linea"><span>Ventas brutas</span><span>{formatCOP(ventasBrutas)}</span></div>
      <div className="srtf-estado-linea sub"><span>(-) Descuentos</span><span>-{formatCOP(descuentos)}</span></div>
      <div className="srtf-estado-linea sub"><span>(-) Devoluciones</span><span>-{formatCOP(devolucionesTotal)}</span></div>
      <div className="srtf-estado-linea total"><span>Ventas netas</span><span>{formatCOP(ventasNetas)}</span></div>

      <div className="srtf-estado-linea sub"><span>(-) Costo de ventas</span><span>-{formatCOP(costoVentas)}</span></div>
      <div className="srtf-estado-linea total"><span>Utilidad bruta</span><span>{formatCOP(utilidadBruta)}</span></div>
      <div className="srtf-estado-linea sub"><span>Margen bruto</span><span>{margenBruto.toFixed(1)}%</span></div>

      <div className="srtf-tirilla-divider" />
      <div className="srtf-estado-linea"><strong>Gastos operacionales</strong><span></span></div>
      {Object.entries(gastosPorCategoria).map(([cat, valor]) => (
        <div key={cat} className="srtf-estado-linea sub"><span>{cat}</span><span>-{formatCOP(valor)}</span></div>
      ))}
      <div className="srtf-estado-linea total"><span>Total gastos operacionales</span><span>-{formatCOP(gastosOperacionales)}</span></div>

      <div className="srtf-tirilla-divider" />
      <div className="srtf-estado-linea final"><span>Utilidad operacional (neta)</span><span>{formatCOP(utilidadOperacional)}</span></div>
      <div className="srtf-estado-linea sub"><span>Margen neto</span><span>{margenNeto.toFixed(1)}%</span></div>
    </div>
  );
}

function BalanceGeneral({ productos, compras, carteraTotal }) {
  const inventarioValor = productos.reduce((s, p) => s + p.stock * p.costo, 0);
  const cuentasPorCobrar = carteraTotal;
  const totalActivos = inventarioValor + cuentasPorCobrar;

  const cuentasPorPagar = compras.filter((c) => c.estado === "pendiente").reduce((s, c) => s + c.total, 0);
  const totalPasivos = cuentasPorPagar;

  const patrimonio = totalActivos - totalPasivos;

  return (
    <div className="srtf-card">
      <h3>Balance General</h3>
      <p className="srtf-hint">Corte a hoy, {fmtDate(todayISO())}.</p>
      <p className="srtf-hint" style={{ color: "#C0432F" }}>
        Este balance es <strong>simplificado</strong>: el sistema no lleva registro de saldos de caja/bancos, activos fijos (ej. vehículos, estanterías) ni aportes de capital de los socios, así que no aparecen aquí. Solo incluye lo que Salue sí registra: inventario y cartera por el lado de activos, y cuentas por pagar a proveedores por el lado de pasivos.
      </p>

      <div className="srtf-estado-linea"><strong>ACTIVOS</strong><span></span></div>
      <div className="srtf-estado-linea sub"><span>Cuentas por cobrar (cartera)</span><span>{formatCOP(cuentasPorCobrar)}</span></div>
      <div className="srtf-estado-linea sub"><span>Inventario (a costo)</span><span>{formatCOP(inventarioValor)}</span></div>
      <div className="srtf-estado-linea total"><span>Total activos registrados</span><span>{formatCOP(totalActivos)}</span></div>

      <div className="srtf-tirilla-divider" />
      <div className="srtf-estado-linea"><strong>PASIVOS</strong><span></span></div>
      <div className="srtf-estado-linea sub"><span>Cuentas por pagar a proveedores</span><span>{formatCOP(cuentasPorPagar)}</span></div>
      <div className="srtf-estado-linea total"><span>Total pasivos registrados</span><span>{formatCOP(totalPasivos)}</span></div>

      <div className="srtf-tirilla-divider" />
      <div className="srtf-estado-linea final"><span>Patrimonio (residual)</span><span>{formatCOP(patrimonio)}</span></div>
    </div>
  );
}

function FlujoDeCaja({ ventas, compras, egresos, desde, hasta }) {
  const ventasPeriodo = ventas.filter((v) => v.fecha >= desde && v.fecha <= hasta);
  const comprasPeriodo = compras.filter((c) => c.fecha >= desde && c.fecha <= hasta && c.estado === "pagada");
  const egresosPeriodo = egresos.filter((e) => e.fecha >= desde && e.fecha <= hasta);

  const ventasEfectivo = ventasPeriodo.filter((v) => v.metodoPago === "efectivo").reduce((s, v) => s + v.total, 0);
  const ventasTransferencia = ventasPeriodo.filter((v) => v.metodoPago === "transferencia").reduce((s, v) => s + v.total, 0);
  const totalEntradas = ventasEfectivo + ventasTransferencia;

  const comprasPagadas = comprasPeriodo.reduce((s, c) => s + c.total, 0);
  const totalEgresos = egresosPeriodo.reduce((s, e) => s + e.valor, 0);
  const totalSalidas = comprasPagadas + totalEgresos;

  const flujoNeto = totalEntradas - totalSalidas;

  return (
    <div className="srtf-card">
      <h3>Flujo de Caja</h3>
      <p className="srtf-hint">
        Del {fmtDate(desde)} al {fmtDate(hasta)}. Simplificado: toma ventas en efectivo/transferencia como entradas de caja (las ventas a crédito entran cuando se cobran, ver Recibos de caja/Cartera) y compras pagadas + egresos como salidas.
      </p>

      <div className="srtf-estado-linea"><strong>ENTRADAS</strong><span></span></div>
      <div className="srtf-estado-linea sub"><span>Ventas en efectivo</span><span>{formatCOP(ventasEfectivo)}</span></div>
      <div className="srtf-estado-linea sub"><span>Ventas por transferencia</span><span>{formatCOP(ventasTransferencia)}</span></div>
      <div className="srtf-estado-linea total"><span>Total entradas</span><span>{formatCOP(totalEntradas)}</span></div>

      <div className="srtf-tirilla-divider" />
      <div className="srtf-estado-linea"><strong>SALIDAS</strong><span></span></div>
      <div className="srtf-estado-linea sub"><span>Compras pagadas</span><span>-{formatCOP(comprasPagadas)}</span></div>
      <div className="srtf-estado-linea sub"><span>Egresos</span><span>-{formatCOP(totalEgresos)}</span></div>
      <div className="srtf-estado-linea total"><span>Total salidas</span><span>-{formatCOP(totalSalidas)}</span></div>

      <div className="srtf-tirilla-divider" />
      <div className="srtf-estado-linea final"><span>Flujo neto del periodo</span><span className={flujoNeto < 0 ? "srtf-cell-warn" : "srtf-cell-ok"}>{formatCOP(flujoNeto)}</span></div>
    </div>
  );
}

/* =================== INTELIGENCIA OPERATIVA: MOTOR =================== */

const OPERATIVA_DEFAULT = {
  diasEntrega: 7,            // días que tarda en llegar un pedido (global)
  cicloCompraDias: 15,       // cada cuántos días se hace un pedido (cobertura que se quiere cubrir)
  diasMaxCobertura: 90,      // más inventario que esto (en días de venta) se considera exceso
  nivelServicioA: 98,        // % de probabilidad de no quedarse sin stock, productos clase A
  nivelServicioB: 95,
  nivelServicioC: 90,
  diasEntregaProveedor: {},  // { proveedorId: días } — reemplaza el global para ese proveedor
};

// Valor Z de la curva normal para cada nivel de servicio.
const Z_NIVEL_SERVICIO = { 85: 1.04, 90: 1.28, 95: 1.65, 97: 1.88, 98: 2.05, 99: 2.33 };
function zDeNivel(n) { return Z_NIVEL_SERVICIO[n] != null ? Z_NIVEL_SERVICIO[n] : 1.65; }

function sumarDiasISO(iso, n) {
  const d = new Date(iso + "T12:00:00");
  d.setDate(d.getDate() + n);
  return d.toISOString().slice(0, 10);
}

function diasEntreISO(a, b) {
  return Math.round((new Date(b + "T12:00:00") - new Date(a + "T12:00:00")) / 86400000);
}

/*
  Calcula, para cada producto, cuánto, cuándo y a quién comprarle, y clasifica
  el capital de inventario (muerto / exceso / necesario).

  Método (el estándar de reposición con stock de seguridad):
    demanda diaria d     = ventas de los últimos 30 días con tendencia limitada a ±30%
                           (si no vendió en 30 días, promedio de la ventana).
    stock de seguridad   = Z × σ_diaria × √L      (σ_diaria sale de la variación semanal)
    punto de reorden     = d × L + stock de seguridad
    nivel objetivo       = d × (L + ciclo) + stock de seguridad
    comprar si stock <= punto de reorden;  cantidad = nivel objetivo − stock
  donde L = días de entrega del proveedor y ciclo = cada cuántos días se pide.
*/
function calcularOperativa({ productos, ventas, compras, proveedores, cfg, hoy }) {
  hoy = hoy || todayISO();
  const raw = { ...OPERATIVA_DEFAULT, ...(cfg || {}) };
  const num = (v, d) => (v === "" || v == null || isNaN(Number(v)) ? d : Number(v));
  const c = {
    ...raw,
    diasEntrega: Math.max(0, num(raw.diasEntrega, OPERATIVA_DEFAULT.diasEntrega)),
    cicloCompraDias: Math.max(0, num(raw.cicloCompraDias, OPERATIVA_DEFAULT.cicloCompraDias)),
    diasMaxCobertura: Math.max(1, num(raw.diasMaxCobertura, OPERATIVA_DEFAULT.diasMaxCobertura)),
    nivelServicioA: num(raw.nivelServicioA, 98), nivelServicioB: num(raw.nivelServicioB, 95), nivelServicioC: num(raw.nivelServicioC, 90),
    diasEntregaProveedor: raw.diasEntregaProveedor || {},
  };

  // --- ventana de historial efectiva: si el sistema tiene menos de 90 días de ventas, no se divide entre 90.
  let primera = null;
  for (const v of ventas) if (!primera || v.fecha < primera) primera = v.fecha;
  const diasHistorial = primera ? diasEntreISO(primera, hoy) + 1 : 0;
  const ventana = Math.max(7, Math.min(90, diasHistorial));
  const desdeVentana = sumarDiasISO(hoy, -(ventana - 1));
  const desde30 = sumarDiasISO(hoy, -29);
  const desde60 = sumarDiasISO(hoy, -59);
  const ventana30 = Math.min(30, ventana);
  const semanas = Math.floor(ventana / 7);

  // --- acumular ventas por producto
  const info = new Map(); // id -> { total, ult30, prev30, semanal[], dias:Set, ingreso, ultVenta }
  for (const v of ventas) {
    if (v.fecha < desdeVentana || v.fecha > hoy) continue;
    const diasAtras = diasEntreISO(v.fecha, hoy);
    const semIdx = Math.min(semanas - 1, Math.floor(diasAtras / 7));
    const dentroSemanas = diasAtras < semanas * 7;
    const factorDesc = v.subtotal > 0 ? v.total / v.subtotal : 1;
    for (const i of v.items) {
      let r = info.get(i.productoId);
      if (!r) { r = { total: 0, ult30: 0, prev30: 0, semanal: new Array(Math.max(1, semanas)).fill(0), dias: new Set(), ingreso: 0, ultVenta: "" }; info.set(i.productoId, r); }
      const q = Number(i.cantidad) || 0;
      r.total += q;
      r.ingreso += q * (Number(i.precio) || 0) * factorDesc;
      if (v.fecha >= desde30) r.ult30 += q; else if (v.fecha >= desde60) r.prev30 += q;
      if (dentroSemanas) r.semanal[semIdx] += q;
      r.dias.add(v.fecha);
      if (v.fecha > r.ultVenta) r.ultVenta = v.fecha;
    }
  }

  // --- clasificación ABC por ingreso (Pareto 80 / 15 / 5)
  const conIngreso = [...info.entries()].filter(([, r]) => r.ingreso > 0).sort((a, b) => b[1].ingreso - a[1].ingreso);
  const totalIngreso = conIngreso.reduce((s, [, r]) => s + r.ingreso, 0);
  const clase = new Map();
  let acum = 0;
  for (const [id, r] of conIngreso) {
    const antes = totalIngreso ? acum / totalIngreso : 0;
    clase.set(id, antes < 0.8 ? "A" : antes < 0.95 ? "B" : "C");
    acum += r.ingreso;
  }

  // --- último proveedor y último costo por producto, según compras registradas
  const ultCompra = new Map(); // productoId -> { fecha, proveedorId, proveedorNombre }
  for (const co of compras) {
    for (const it of co.items || []) {
      const prev = ultCompra.get(it.productoId);
      if (!prev || co.fecha >= prev.fecha) ultCompra.set(it.productoId, { fecha: co.fecha, proveedorId: co.proveedorId, proveedorNombre: co.proveedorNombre });
    }
  }
  const nombreProv = new Map(proveedores.map((p) => [p.id, p.nombre]));

  // --- cálculo por producto
  const filas = productos.map((p) => {
    const r = info.get(p.id);
    const stock = Number(p.stock) || 0;
    const costo = Number(p.costo) || 0;
    const uc = ultCompra.get(p.id);
    const provId = uc ? uc.proveedorId : "";
    const provNombre = uc ? (nombreProv.get(uc.proveedorId) || uc.proveedorNombre || "") : "";
    const ov = c.diasEntregaProveedor[provId];
    const L = ov !== undefined && ov !== null && ov !== "" && !isNaN(Number(ov)) && Number(ov) >= 0 ? Number(ov) : Number(c.diasEntrega);
    const base = { id: p.id, codigo: p.codigo, nombre: p.nombre, categoria: p.categoria || "Sin categoría", unidad: p.unidad, stock, costo, stockMin: Number(p.stockMin) || 0, proveedorId: provId, proveedor: provNombre, diasEntrega: L };

    if (!r || r.total <= 0) {
      // Sin ventas en la ventana: no hay demanda que estimar.
      const bajoMin = stock <= base.stockMin && base.stockMin > 0;
      const objetivoMin = base.stockMin * 2;
      const cant = bajoMin ? Math.max(0, Math.ceil(objetivoMin - stock)) : 0;
      return {
        ...base, clase: "-", demandaDia: 0, tendenciaPct: 0, sigmaDia: 0, stockSeguridad: 0, puntoReorden: base.stockMin, nivelObjetivo: objetivoMin,
        cobertura: null, accion: bajoMin ? "min" : "ninguna", urgencia: bajoMin ? 2 : 9, cantidad: cant, inversion: cant * costo, fechaPedido: bajoMin ? hoy : "",
        confianza: "Sin historial", ultVenta: "", capitalMuerto: stock > 0 && !bajoMin ? stock * costo : 0, capitalExceso: 0, capitalNecesario: 0, unidadesExceso: 0,
      };
    }

    const promedio = r.total / ventana;
    const tendenciaPct = r.prev30 > 0 ? ((r.ult30 - r.prev30) / r.prev30) * 100 : r.ult30 > 0 ? 100 : 0;
    const factor = Math.max(-0.3, Math.min(0.3, tendenciaPct / 100));
    const demandaDia = r.ult30 > 0 ? (r.ult30 / ventana30) * (1 + factor) : promedio;

    // variabilidad: desviación estándar de las ventas semanales; con menos de 4 semanas se supone CV = 50%.
    let sigmaDia;
    if (semanas >= 4) {
      const n = r.semanal.length;
      const media = r.semanal.reduce((s, x) => s + x, 0) / n;
      const varianza = r.semanal.reduce((s, x) => s + (x - media) * (x - media), 0) / (n - 1);
      sigmaDia = Math.sqrt(varianza) / Math.sqrt(7);
    } else {
      sigmaDia = 0.5 * demandaDia;
    }

    const cl = clase.get(p.id) || "C";
    const z = zDeNivel(cl === "A" ? c.nivelServicioA : cl === "B" ? c.nivelServicioB : c.nivelServicioC);
    const stockSeguridad = z * sigmaDia * Math.sqrt(Math.max(L, 1));
    const puntoReorden = demandaDia * L + stockSeguridad;
    const nivelObjetivo = demandaDia * (L + c.cicloCompraDias) + stockSeguridad;
    const cobertura = demandaDia > 0 ? stock / demandaDia : null;

    let accion = "ok", cantidad = 0, fechaPedido = "";
    if (stock <= puntoReorden) {
      accion = "comprar";
      cantidad = Math.max(0, Math.ceil(nivelObjetivo - stock));
      fechaPedido = hoy;
    } else if (demandaDia > 0) {
      const diasParaReorden = (stock - puntoReorden) / demandaDia;
      fechaPedido = sumarDiasISO(hoy, Math.floor(diasParaReorden));
      if (diasParaReorden <= 15) accion = "pronto";
    }

    // urgencia: 0 = el stock se acaba antes de que llegue un pedido hecho hoy; 1 = bajo punto de reorden; 2 = pronto; 3 = ok
    let urgencia = accion === "comprar" ? 1 : accion === "pronto" ? 2 : 3;
    if (accion === "comprar" && cobertura != null && cobertura < L) urgencia = 0;

    // capital: necesario (hasta el nivel objetivo), exceso (sobre el máximo de cobertura), muerto (sin ventas en la ventana — ver arriba)
    const maxUnidades = demandaDia * c.diasMaxCobertura;
    const unidadesExceso = stock > maxUnidades ? stock - maxUnidades : 0;
    const capitalExceso = unidadesExceso * costo;
    const capitalNecesario = Math.min(stock, nivelObjetivo) * costo;

    const diasConVenta = r.dias.size;
    const confianza = ventana < 28 ? "Baja (poco historial)" : diasConVenta >= 20 ? "Alta" : diasConVenta >= 8 ? "Media" : "Baja (pocas ventas)";

    return {
      ...base, clase: cl, demandaDia, tendenciaPct, sigmaDia, stockSeguridad, puntoReorden, nivelObjetivo, cobertura,
      accion, urgencia, cantidad, inversion: cantidad * costo, fechaPedido, confianza, ultVenta: r.ultVenta,
      capitalMuerto: 0, capitalExceso, capitalNecesario, unidadesExceso,
    };
  });

  return { filas, ventana, diasHistorial, hoy, cfg: c };
}

/* Ciclo de conversión de efectivo y resumen de capital de trabajo. */
function resumenCapitalTrabajo({ filas, ventas, compras, productos, carteraTotal, ventana, hoy }) {
  const desde = sumarDiasISO(hoy, -(ventana - 1));
  const prodMap = new Map(productos.map((p) => [p.id, p]));
  let ventasPeriodo = 0, cogsPeriodo = 0, comprasPeriodo = 0;
  for (const v of ventas) {
    if (v.fecha < desde || v.fecha > hoy) continue;
    ventasPeriodo += v.total;
    for (const i of v.items) { const p = prodMap.get(i.productoId); cogsPeriodo += (Number(i.cantidad) || 0) * (p ? Number(p.costo) || 0 : 0); }
  }
  for (const co of compras) if (co.fecha >= desde && co.fecha <= hoy) comprasPeriodo += co.total;
  const porPagar = compras.filter((c) => c.estado === "pendiente").reduce((s, c) => s + c.total, 0);
  const inventario = filas.reduce((s, f) => s + f.stock * f.costo, 0);
  const muerto = filas.reduce((s, f) => s + f.capitalMuerto, 0);
  const exceso = filas.reduce((s, f) => s + f.capitalExceso, 0);
  const necesario = filas.reduce((s, f) => s + f.capitalNecesario, 0);
  const dio = cogsPeriodo > 0 ? inventario / (cogsPeriodo / ventana) : null;
  const dso = ventasPeriodo > 0 ? carteraTotal / (ventasPeriodo / ventana) : null;
  const dpo = comprasPeriodo > 0 ? porPagar / (comprasPeriodo / ventana) : null;
  const ciclo = dio != null && dso != null ? dio + dso - (dpo || 0) : null;
  return { inventario, muerto, exceso, necesario, dio, dso, dpo, ciclo, capitalTrabajo: inventario + carteraTotal - porPagar, porPagar, ventasPeriodo, cogsPeriodo };
}

/* =================== INTELIGENCIA OPERATIVA: PANTALLAS =================== */

const OPERATIVA_SUBMODULOS = [
  { id: "comprar", label: "Qué comprar" },
  { id: "proveedores", label: "Pedidos por proveedor" },
  { id: "capital", label: "Capital de trabajo" },
  { id: "parametros", label: "Parámetros" },
];

const CLASE_ORDEN = { A: 0, B: 1, C: 2, "-": 3 };

function descargarCSV(nombreArchivo, filas) {
  const esc = (v) => {
    const s = String(v == null ? "" : v);
    return /[",\n;]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  };
  const csv = "﻿" + filas.map((r) => r.map(esc).join(",")).join("\n");
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = nombreArchivo;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

function textoCuando(f, hoy) {
  if (f.accion === "min") return "Hoy (bajo el mínimo)";
  if (f.urgencia === 0) return "Ya: se agota antes de que llegue";
  if (f.accion === "comprar") return "Hoy";
  if (!f.fechaPedido) return "—";
  const d = diasEntreISO(hoy, f.fechaPedido);
  return d <= 0 ? "Hoy" : `En ${d} día${d === 1 ? "" : "s"} (${fmtDate(f.fechaPedido)})`;
}

function InteligenciaOperativa({ productos, ventas, compras, proveedores, carteraTotal, operativaConfig, persistOperativaConfig, notify }) {
  const [submodulo, setSubmodulo] = useState("comprar");

  const calculo = useMemo(
    () => calcularOperativa({ productos, ventas, compras, proveedores, cfg: operativaConfig }),
    [productos, ventas, compras, proveedores, operativaConfig]
  );
  const capital = useMemo(
    () => resumenCapitalTrabajo({ filas: calculo.filas, ventas, compras, productos, carteraTotal, ventana: calculo.ventana, hoy: calculo.hoy }),
    [calculo, ventas, compras, productos, carteraTotal]
  );

  return (
    <div>
      <PageHeader title="Inteligencia operativa" subtitle="Qué comprar, cuándo, cuánto, y qué inventario está atando tu capital de trabajo" />

      <div className="srtf-card">
        <div className="srtf-reportmodules">
          {OPERATIVA_SUBMODULOS.map((m) => (
            <button key={m.id} className={"srtf-reportmodule" + (submodulo === m.id ? " active" : "")} onClick={() => setSubmodulo(m.id)}>{m.label}</button>
          ))}
        </div>
        {calculo.diasHistorial === 0 && (
          <p className="srtf-hint">Todavía no hay ventas registradas. Sin historial el sistema no puede estimar demanda: solo marcará los productos que estén por debajo de su stock mínimo.</p>
        )}
        {calculo.diasHistorial > 0 && calculo.diasHistorial < 28 && (
          <p className="srtf-hint">El historial de ventas es corto ({calculo.diasHistorial} día{calculo.diasHistorial === 1 ? "" : "s"}). Las sugerencias son orientativas y mejoran cuando hay 4 semanas o más de ventas.</p>
        )}
      </div>

      {submodulo === "comprar" && <OperativaComprar calculo={calculo} />}
      {submodulo === "proveedores" && <OperativaProveedores calculo={calculo} />}
      {submodulo === "capital" && <OperativaCapital calculo={calculo} capital={capital} />}
      {submodulo === "parametros" && <OperativaParametros cfg={{ ...OPERATIVA_DEFAULT, ...(operativaConfig || {}) }} proveedores={proveedores} persist={persistOperativaConfig} notify={notify} />}
    </div>
  );
}

/* ---------- Qué comprar ---------- */
function OperativaComprar({ calculo }) {
  const { filas, hoy } = calculo;
  const [filtro, setFiltro] = useState("ahora");
  const [claseSel, setClaseSel] = useState("todas");
  const [provSel, setProvSel] = useState("todos");
  const [search, setSearch] = useState("");
  const [presupuesto, setPresupuesto] = useState("");
  const [page, setPage] = useState(1);
  const perPage = 50;

  const resumen = useMemo(() => {
    const comprar = filas.filter((f) => f.accion === "comprar" || f.accion === "min");
    const quiebre = filas.filter((f) => f.urgencia === 0);
    const pronto = filas.filter((f) => f.accion === "pronto");
    return {
      nComprar: comprar.length,
      nQuiebre: quiebre.length,
      nPronto: pronto.length,
      inversion: comprar.reduce((s, f) => s + f.inversion, 0),
      inversionUrgente: comprar.filter((f) => f.urgencia === 0 || (f.clase === "A" && f.accion === "comprar")).reduce((s, f) => s + f.inversion, 0),
    };
  }, [filas]);

  const proveedoresLista = useMemo(() => [...new Set(filas.filter((f) => f.proveedor).map((f) => f.proveedor))].sort(), [filas]);

  const lista = useMemo(() => {
    const s = search.toLowerCase();
    let l = filas.filter((f) => {
      if (filtro === "ahora") return f.accion === "comprar" || f.accion === "min";
      if (filtro === "pronto") return f.accion === "pronto";
      return f.demandaDia > 0 || f.accion === "min";
    });
    if (claseSel !== "todas") l = l.filter((f) => f.clase === claseSel);
    if (provSel === "__sin__") l = l.filter((f) => !f.proveedor);
    else if (provSel !== "todos") l = l.filter((f) => f.proveedor === provSel);
    if (s) l = l.filter((f) => f.nombre.toLowerCase().includes(s) || String(f.codigo).toLowerCase().includes(s));
    l = [...l].sort((a, b) => {
      if (a.urgencia !== b.urgencia) return a.urgencia - b.urgencia;
      if (CLASE_ORDEN[a.clase] !== CLASE_ORDEN[b.clase]) return CLASE_ORDEN[a.clase] - CLASE_ORDEN[b.clase];
      const ca = a.cobertura == null ? Infinity : a.cobertura;
      const cb = b.cobertura == null ? Infinity : b.cobertura;
      return ca - cb;
    });
    const tope = Number(presupuesto);
    let acum = 0;
    return l.map((f) => {
      if (f.cantidad > 0) acum += f.inversion;
      return { ...f, acumulado: acum, dentro: !(tope > 0) || (f.cantidad > 0 && acum <= tope) };
    });
  }, [filas, filtro, claseSel, provSel, search, presupuesto]);

  const totalPages = Math.max(1, Math.ceil(lista.length / perPage));
  const pageItems = lista.slice((page - 1) * perPage, page * perPage);
  const hayPresupuesto = Number(presupuesto) > 0;
  const dentroPresupuesto = hayPresupuesto ? lista.filter((f) => f.cantidad > 0 && f.dentro) : [];
  const invDentro = dentroPresupuesto.reduce((s, f) => s + f.inversion, 0);

  function exportar() {
    const rows = [["Código", "Producto", "Clase", "Proveedor", "Stock", "Demanda/día", "Cobertura (días)", "Cuándo", "Cantidad a comprar", "Unidad", "Costo unitario", "Inversión"]];
    for (const f of lista) {
      if (!(f.cantidad > 0)) continue;
      rows.push([f.codigo, f.nombre, f.clase, f.proveedor, f.stock, f.demandaDia.toFixed(2), f.cobertura == null ? "" : f.cobertura.toFixed(1), textoCuando(f, hoy), f.cantidad, f.unidad, f.costo, Math.round(f.inversion)]);
    }
    descargarCSV("sugerido-de-compra-" + hoy + ".csv", rows);
  }

  return (
    <div>
      <div className="srtf-grid-cards">
        <MetricCard label="Comprar ahora" value={String(resumen.nComprar)} hint="Productos en o bajo su punto de reorden" tone={resumen.nComprar > 0 ? "warn" : "ok"} />
        <MetricCard label="Quiebre antes de reponer" value={String(resumen.nQuiebre)} hint="El stock no alcanza hasta que llegue un pedido hecho hoy" tone={resumen.nQuiebre > 0 ? "warn" : "ok"} />
        <MetricCard label="Comprar en ≤ 15 días" value={String(resumen.nPronto)} hint="Todavía hay stock, pero se acerca el punto de reorden" />
        <MetricCard label="Inversión sugerida ahora" value={formatCOP(resumen.inversion)} hint={`Urgente (quiebre o clase A): ${formatCOP(resumen.inversionUrgente)}`} />
      </div>

      <div className="srtf-card">
        <h3>Sugerido de compra</h3>
        <p className="srtf-hint">
          Para cada producto se estima la demanda diaria con sus ventas recientes, se calcula un <strong>punto de reorden</strong> (lo que se vende mientras llega el pedido, más un stock de seguridad según qué tan irregular es la venta) y se sugiere comprar hasta un <strong>nivel objetivo</strong> que cubre el tiempo de entrega más el ciclo de compra. Los productos clase A (los que más venden) tienen un colchón mayor. Ajusta los plazos en la pestaña Parámetros.
        </p>
        <div className="srtf-inline-form">
          <div>
            <label className="srtf-label">Mostrar</label>
            <select className="srtf-input" value={filtro} onChange={(e) => { setFiltro(e.target.value); setPage(1); }}>
              <option value="ahora">Comprar ahora</option>
              <option value="pronto">Comprar pronto (≤ 15 días)</option>
              <option value="todos">Todos los que tienen demanda</option>
            </select>
          </div>
          <div>
            <label className="srtf-label">Clase</label>
            <select className="srtf-input" value={claseSel} onChange={(e) => { setClaseSel(e.target.value); setPage(1); }}>
              <option value="todas">Todas</option>
              <option value="A">A (alto impacto)</option>
              <option value="B">B</option>
              <option value="C">C</option>
            </select>
          </div>
          <div>
            <label className="srtf-label">Proveedor</label>
            <select className="srtf-input" value={provSel} onChange={(e) => { setProvSel(e.target.value); setPage(1); }}>
              <option value="todos">Todos</option>
              <option value="__sin__">Sin proveedor asignado</option>
              {proveedoresLista.map((p) => <option key={p} value={p}>{p}</option>)}
            </select>
          </div>
          <div>
            <label className="srtf-label">Presupuesto de compra ($)</label>
            <input className="srtf-input" inputMode="numeric" placeholder="Opcional" value={presupuesto} onChange={(e) => { setPresupuesto(e.target.value.replace(/[^\d]/g, "")); }} />
          </div>
        </div>
        <input className="srtf-input" placeholder="Buscar producto o código…" value={search} onChange={(e) => { setSearch(e.target.value); setPage(1); }} />

        {hayPresupuesto && (
          <p className="srtf-hint">
            Con {formatCOP(presupuesto)} alcanzas a cubrir <strong>{dentroPresupuesto.length}</strong> producto(s) de esta lista ({formatCOP(invDentro)}), en orden de urgencia y luego por clase. Las filas marcadas "Fuera de presupuesto" quedan para el siguiente pedido.
          </p>
        )}

        {lista.length === 0 && <p className="srtf-empty">{filtro === "ahora" ? "Ningún producto está en su punto de reorden. Revisa \"Comprar pronto\" para anticiparte." : "No hay productos que coincidan con el filtro."}</p>}

        {lista.length > 0 && (
          <>
            <div style={{ overflowX: "auto" }}>
              <table className="srtf-table">
                <thead>
                  <tr><th>Producto</th><th>Clase</th><th>Stock</th><th>Demanda/día</th><th>Alcanza para</th><th>Cuándo comprar</th><th>Cantidad a comprar</th><th>Inversión</th><th>Confianza</th></tr>
                </thead>
                <tbody>
                  {pageItems.map((f) => (
                    <tr key={f.id} className={f.urgencia === 0 ? "srtf-row-warn" : ""} style={hayPresupuesto && !f.dentro && f.cantidad > 0 ? { opacity: 0.55 } : undefined}>
                      <td>
                        {f.nombre}
                        <div className="srtf-row-sub">{f.codigo}{f.proveedor ? ` · ${f.proveedor}` : " · sin proveedor asignado"}</div>
                      </td>
                      <td>{f.clase === "-" ? "—" : f.clase}</td>
                      <td>{f.stock} {f.unidad}</td>
                      <td>{f.demandaDia > 0 ? `${f.demandaDia.toFixed(2)} ${f.unidad}` : "—"}</td>
                      <td title={`Punto de reorden: ${f.puntoReorden.toFixed(1)} · Stock de seguridad: ${f.stockSeguridad.toFixed(1)} · Entrega: ${f.diasEntrega} días`}>
                        {f.cobertura == null ? "—" : `${Math.round(f.cobertura)} días`}
                      </td>
                      <td>{f.accion === "ninguna" ? "—" : textoCuando(f, hoy)}</td>
                      <td title={`Nivel objetivo: ${f.nivelObjetivo.toFixed(1)} ${f.unidad}`}>
                        {f.cantidad > 0 ? <strong>{f.cantidad} {f.unidad}</strong> : "—"}
                        {hayPresupuesto && f.cantidad > 0 && <div className="srtf-row-sub">{f.dentro ? "Dentro del presupuesto" : "Fuera de presupuesto"}</div>}
                      </td>
                      <td>{f.cantidad > 0 ? formatCOP(f.inversion) : "—"}</td>
                      <td>{f.confianza}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="srtf-pagination">
              <button className="srtf-btn-secondary" disabled={page <= 1} onClick={() => setPage((p) => p - 1)}>Anterior</button>
              <span>Página {page} de {totalPages} · {lista.length} producto(s)</span>
              <button className="srtf-btn-secondary" disabled={page >= totalPages} onClick={() => setPage((p) => p + 1)}>Siguiente</button>
            </div>
            <div style={{ marginTop: 12 }}>
              <button className="srtf-btn-secondary" onClick={exportar}>Descargar esta lista (CSV)</button>
            </div>
          </>
        )}
      </div>
    </div>
  );
}

/* ---------- Pedidos por proveedor ---------- */
function OperativaProveedores({ calculo }) {
  const { filas, hoy } = calculo;
  const grupos = useMemo(() => {
    const m = new Map();
    for (const f of filas) {
      if (!(f.cantidad > 0)) continue;
      const key = f.proveedor || "Sin proveedor asignado";
      if (!m.has(key)) m.set(key, { nombre: key, diasEntrega: f.diasEntrega, items: [], total: 0 });
      const g = m.get(key);
      g.items.push(f);
      g.total += f.inversion;
    }
    const arr = [...m.values()];
    for (const g of arr) g.items.sort((a, b) => a.urgencia - b.urgencia || CLASE_ORDEN[a.clase] - CLASE_ORDEN[b.clase]);
    return arr.sort((a, b) => (a.nombre === "Sin proveedor asignado") - (b.nombre === "Sin proveedor asignado") || b.total - a.total);
  }, [filas]);

  const totalGeneral = grupos.reduce((s, g) => s + g.total, 0);

  function exportarGrupo(g) {
    const rows = [["Código", "Producto", "Cantidad", "Unidad", "Costo unitario", "Inversión"]];
    for (const f of g.items) rows.push([f.codigo, f.nombre, f.cantidad, f.unidad, f.costo, Math.round(f.inversion)]);
    rows.push(["", "TOTAL", "", "", "", Math.round(g.total)]);
    descargarCSV(`pedido-${g.nombre.replace(/[^\w]+/g, "-")}-${hoy}.csv`, rows);
  }

  return (
    <div>
      <div className="srtf-card">
        <h3>Pedidos sugeridos por proveedor</h3>
        <p className="srtf-hint">
          Agrupa lo que hay que comprar ahora según el último proveedor al que le compraste cada producto. Los productos que nunca has comprado en el sistema aparecen en "Sin proveedor asignado". Total sugerido: <strong>{formatCOP(totalGeneral)}</strong>.
        </p>
        {grupos.length === 0 && <p className="srtf-empty">No hay compras sugeridas por ahora.</p>}
      </div>
      {grupos.map((g) => (
        <div key={g.nombre} className="srtf-card">
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 12, flexWrap: "wrap" }}>
            <div>
              <h3 style={{ margin: 0 }}>{g.nombre}</h3>
              <div className="srtf-row-sub">{g.items.length} producto(s) · entrega estimada en {g.diasEntrega} día(s)</div>
            </div>
            <div style={{ textAlign: "right" }}>
              <div style={{ fontWeight: 700, fontSize: 18 }}>{formatCOP(g.total)}</div>
              <button className="srtf-btn-secondary" onClick={() => exportarGrupo(g)}>Descargar pedido (CSV)</button>
            </div>
          </div>
          <div style={{ overflowX: "auto" }}>
            <table className="srtf-table">
              <thead><tr><th>Producto</th><th>Clase</th><th>Stock</th><th>Comprar</th><th>Costo unit.</th><th>Inversión</th></tr></thead>
              <tbody>
                {g.items.map((f) => (
                  <tr key={f.id} className={f.urgencia === 0 ? "srtf-row-warn" : ""}>
                    <td>{f.nombre}<div className="srtf-row-sub">{f.codigo}</div></td>
                    <td>{f.clase === "-" ? "—" : f.clase}</td>
                    <td>{f.stock} {f.unidad}</td>
                    <td><strong>{f.cantidad} {f.unidad}</strong></td>
                    <td>{formatCOP(f.costo)}</td>
                    <td>{formatCOP(f.inversion)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      ))}
    </div>
  );
}

/* ---------- Capital de trabajo ---------- */
function OperativaCapital({ calculo, capital }) {
  const { filas, ventana, cfg } = calculo;
  const inmovilizado = capital.muerto + capital.exceso;
  const pctInmov = capital.inventario > 0 ? (inmovilizado / capital.inventario) * 100 : 0;
  const necesidadCompra = filas.filter((f) => f.accion === "comprar" || f.accion === "min").reduce((s, f) => s + f.inversion, 0);

  const muertos = useMemo(() => filas.filter((f) => f.capitalMuerto > 0).sort((a, b) => b.capitalMuerto - a.capitalMuerto), [filas]);
  const excesos = useMemo(() => filas.filter((f) => f.capitalExceso > 0).sort((a, b) => b.capitalExceso - a.capitalExceso), [filas]);

  const porCategoria = useMemo(() => {
    const m = new Map();
    for (const f of filas) {
      if (!m.has(f.categoria)) m.set(f.categoria, { cat: f.categoria, inv: 0, inmov: 0 });
      const r = m.get(f.categoria);
      r.inv += f.stock * f.costo;
      r.inmov += f.capitalMuerto + f.capitalExceso;
    }
    return [...m.values()].filter((r) => r.inv > 0).sort((a, b) => b.inmov - a.inmov);
  }, [filas]);

  const dias = (v) => (v == null ? "—" : `${Math.round(v)} días`);

  return (
    <div>
      {ventana < 60 && (
        <div className="srtf-card">
          <p className="srtf-hint" style={{ margin: 0 }}>
            Hay solo {ventana} días de historial. "Sin movimiento" significa sin ventas en esos {ventana} días, así que un producto puede aparecer aquí solo porque aún no hay suficiente historia. Revisa la lista antes de decidir liquidar nada.
          </p>
        </div>
      )}

      <div className="srtf-grid-cards">
        <MetricCard label="Inventario a costo" value={formatCOP(capital.inventario)} hint={`${filas.filter((f) => f.stock > 0).length} productos con existencia`} />
        <MetricCard label="Capital necesario" value={formatCOP(capital.necesario)} hint="Lo que realmente respalda la venta (hasta el nivel objetivo)" tone="ok" />
        <MetricCard label={`Exceso (> ${cfg.diasMaxCobertura} días de venta)`} value={formatCOP(capital.exceso)} hint="Existencia por encima de lo que se vende en ese plazo" tone={capital.exceso > 0 ? "warn" : "ok"} />
        <MetricCard label={`Sin ventas en ${ventana} días`} value={formatCOP(capital.muerto)} hint={`${muertos.length} producto(s) sin movimiento`} tone={capital.muerto > 0 ? "warn" : "ok"} />
      </div>

      <div className="srtf-card">
        <h3>Lectura rápida</h3>
        <p style={{ margin: "6px 0", lineHeight: 1.55 }}>
          De {formatCOP(capital.inventario)} en inventario, <strong>{formatCOP(inmovilizado)}</strong> ({pctInmov.toFixed(0)}%) está inmovilizado: es exceso o no se ha vendido en {ventana} días.
          {necesidadCompra > 0
            ? ` Reponer lo que hoy está en punto de reorden requiere ${formatCOP(necesidadCompra)}; ${inmovilizado >= necesidadCompra ? "liquidar el inmovilizado alcanzaría para financiarlo" : `el inmovilizado cubriría ${((inmovilizado / necesidadCompra) * 100).toFixed(0)}% de esa necesidad`}.`
            : " Hoy no hay compras urgentes que financiar."}
        </p>
      </div>

      <div className="srtf-card">
        <h3>Ciclo de conversión de efectivo</h3>
        <p className="srtf-hint">
          Cuántos días tarda el dinero en volver a caja: días que dura el inventario, más días que tardan en pagarte, menos días que tardas en pagar a proveedores. Se calcula con los últimos {ventana} días. Entre menos días, menos capital de trabajo necesitas.
        </p>
        <div className="srtf-grid-cards">
          <MetricCard label="Días de inventario" value={dias(capital.dio)} hint="Cuánto dura lo que tienes al ritmo de venta actual" />
          <MetricCard label="Días de cartera" value={dias(capital.dso)} hint="Cartera pendiente ÷ venta diaria" />
          <MetricCard label="Días de pago a proveedores" value={dias(capital.dpo)} hint="Compras pendientes de pago ÷ compra diaria" />
          <MetricCard label="Ciclo de efectivo" value={dias(capital.ciclo)} hint="Inventario + cartera − proveedores" tone={capital.ciclo != null && capital.ciclo > 60 ? "warn" : "ok"} />
        </div>
        <p className="srtf-hint">
          Capital de trabajo operativo (inventario + cartera − compras por pagar): <strong>{formatCOP(capital.capitalTrabajo)}</strong>.
        </p>
      </div>

      <div className="srtf-twocol">
        <div className="srtf-card">
          <h3>Mayor exceso de inventario</h3>
          {excesos.length === 0 && <p className="srtf-empty">No hay productos con exceso.</p>}
          {excesos.slice(0, 15).map((f) => (
            <div key={f.id} className="srtf-row">
              <div>
                <div className="srtf-row-title">{f.nombre}</div>
                <div className="srtf-row-sub">{f.stock} {f.unidad} en stock · alcanza para {Math.round(f.cobertura)} días · sobran ~{Math.round(f.unidadesExceso)} {f.unidad}</div>
              </div>
              <div className="srtf-row-value warn">{formatCOP(f.capitalExceso)}</div>
            </div>
          ))}
          {excesos.length > 15 && <p className="srtf-empty">+{excesos.length - 15} producto(s) más</p>}
        </div>
        <div className="srtf-card">
          <h3>Sin ventas en {ventana} días</h3>
          {muertos.length === 0 && <p className="srtf-empty">Todos los productos con existencia tuvieron ventas.</p>}
          {muertos.slice(0, 15).map((f) => (
            <div key={f.id} className="srtf-row">
              <div>
                <div className="srtf-row-title">{f.nombre}</div>
                <div className="srtf-row-sub">{f.stock} {f.unidad} · costo {formatCOP(f.costo)}</div>
              </div>
              <div className="srtf-row-value warn">{formatCOP(f.capitalMuerto)}</div>
            </div>
          ))}
          {muertos.length > 15 && <p className="srtf-empty">+{muertos.length - 15} producto(s) más</p>}
        </div>
      </div>

      <div className="srtf-card">
        <h3>Capital inmovilizado por categoría</h3>
        {porCategoria.length === 0 && <p className="srtf-empty">No hay inventario con existencia.</p>}
        {porCategoria.length > 0 && (
          <table className="srtf-table">
            <thead><tr><th>Categoría</th><th>Inventario a costo</th><th>Inmovilizado</th><th>% de la categoría</th></tr></thead>
            <tbody>
              {porCategoria.map((r) => (
                <tr key={r.cat}>
                  <td>{r.cat}</td>
                  <td>{formatCOP(r.inv)}</td>
                  <td>{formatCOP(r.inmov)}</td>
                  <td className={r.inmov / r.inv > 0.4 ? "srtf-cell-warn" : ""}>{((r.inmov / r.inv) * 100).toFixed(0)}%</td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>
    </div>
  );
}

/* ---------- Parámetros ---------- */
function OperativaParametros({ cfg, proveedores, persist, notify }) {
  function set(campo, valor) { persist({ ...cfg, [campo]: valor }); }
  function setProv(id, valor) { persist({ ...cfg, diasEntregaProveedor: { ...(cfg.diasEntregaProveedor || {}), [id]: valor } }); }
  const soloDigitos = (v) => v.replace(/[^\d]/g, "");
  const niveles = [85, 90, 95, 97, 98, 99];

  return (
    <div>
      <div className="srtf-card">
        <h3>Plazos de reposición</h3>
        <p className="srtf-hint">Estos valores controlan cuánto y cuándo se sugiere comprar. Se guardan al cambiarlos.</p>
        <div className="srtf-inline-form">
          <div>
            <label className="srtf-label">Días de entrega (general)</label>
            <input className="srtf-input" inputMode="numeric" value={cfg.diasEntrega} onChange={(e) => set("diasEntrega", soloDigitos(e.target.value))} />
            <div className="srtf-row-sub">Desde que haces el pedido hasta que llega</div>
          </div>
          <div>
            <label className="srtf-label">Ciclo de compra (días)</label>
            <input className="srtf-input" inputMode="numeric" value={cfg.cicloCompraDias} onChange={(e) => set("cicloCompraDias", soloDigitos(e.target.value))} />
            <div className="srtf-row-sub">Cada cuántos días haces pedidos</div>
          </div>
          <div>
            <label className="srtf-label">Máximo de cobertura (días)</label>
            <input className="srtf-input" inputMode="numeric" value={cfg.diasMaxCobertura} onChange={(e) => set("diasMaxCobertura", soloDigitos(e.target.value))} />
            <div className="srtf-row-sub">Más que esto se considera exceso</div>
          </div>
        </div>
      </div>

      <div className="srtf-card">
        <h3>Nivel de servicio por clase</h3>
        <p className="srtf-hint">Probabilidad objetivo de no quedarte sin stock durante el tiempo de entrega. Más alto significa más stock de seguridad (y más capital invertido). La clase A son los productos que generan el 80% de las ventas; B el siguiente 15%; C el resto.</p>
        <div className="srtf-inline-form">
          {[["A", "nivelServicioA"], ["B", "nivelServicioB"], ["C", "nivelServicioC"]].map(([cl, campo]) => (
            <div key={cl}>
              <label className="srtf-label">Clase {cl}</label>
              <select className="srtf-input" value={cfg[campo]} onChange={(e) => set(campo, Number(e.target.value))}>
                {niveles.map((n) => <option key={n} value={n}>{n}%</option>)}
              </select>
            </div>
          ))}
        </div>
      </div>

      <div className="srtf-card">
        <h3>Días de entrega por proveedor</h3>
        <p className="srtf-hint">Si un proveedor tarda distinto al general, escríbelo aquí. Déjalo vacío para usar el plazo general ({cfg.diasEntrega} días).</p>
        {proveedores.length === 0 && <p className="srtf-empty">Aún no hay proveedores registrados.</p>}
        {proveedores.map((p) => (
          <div key={p.id} className="srtf-row">
            <div className="srtf-row-title">{p.nombre}</div>
            <input
              className="srtf-input"
              style={{ width: 90 }}
              inputMode="numeric"
              placeholder={String(cfg.diasEntrega)}
              value={(cfg.diasEntregaProveedor || {})[p.id] ?? ""}
              onChange={(e) => setProv(p.id, soloDigitos(e.target.value))}
            />
          </div>
        ))}
        <div style={{ marginTop: 12 }}>
          <button className="srtf-btn-secondary" onClick={() => { persist({ ...OPERATIVA_DEFAULT }); notify("Parámetros restablecidos"); }}>Restablecer valores por defecto</button>
        </div>
      </div>

      <div className="srtf-card">
        <h3>Cómo se calcula</h3>
        <p className="srtf-hint" style={{ lineHeight: 1.6 }}>
          <strong>Demanda diaria:</strong> ventas de los últimos 30 días ajustadas por la tendencia (máximo ±30%); si no vendió en 30 días, el promedio de la ventana de hasta 90 días. <strong>Stock de seguridad:</strong> Z × variación diaria × √días de entrega. <strong>Punto de reorden:</strong> demanda × días de entrega + stock de seguridad. <strong>Nivel objetivo:</strong> demanda × (entrega + ciclo) + stock de seguridad. Se sugiere comprar cuando el stock llega al punto de reorden, por la diferencia hasta el nivel objetivo.
        </p>
        <p className="srtf-hint" style={{ lineHeight: 1.6 }}>
          <strong>Límites:</strong> usa solo tu historial de ventas (no conoce temporadas, obras grandes ni promociones futuras). Con menos de 4 semanas de historial supone una variación de ventas del 50%. No sabe si ya hiciste un pedido que aún no ha llegado: las compras se registran al recibir la mercancía.
        </p>
      </div>
    </div>
  );
}

/* =========================== IMPORTAR HISTORIAL (Configuración) =========================== */

/* Lee un archivo de facturas de venta (Excel o CSV, por ejemplo la exportación de Alegra) y lo convierte en
   ventas históricas para analítica. Nunca toca el stock. Cada registro creado lleva el id de su lote, y el lote
   completo se puede deshacer desde la misma pantalla. */

const normImp = (s) => String(s == null ? "" : s).toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/[^a-z0-9]/g, "");

const CAMPOS_IMPORT = [
  { id: "numero", label: "Número de factura", req: true, sin: ["numero", "nofactura", "nrofactura", "factura", "numerofactura", "numerodefactura", "nodocumento", "documento", "consecutivo", "facturano", "numerodocumento"] },
  { id: "fecha", label: "Fecha", req: true, sin: ["fecha", "fechaemision", "fechadeemision", "fechadefactura", "fechafactura", "emision", "fechacreacion"] },
  { id: "referencia", label: "Referencia / código del producto", sin: ["referencia", "codigo", "codigoitem", "referenciaitem", "sku", "referenciadelitem", "codigodelitem", "codigoproducto", "ref"] },
  { id: "producto", label: "Nombre del producto", sin: ["producto", "item", "nombreitem", "nombreproducto", "descripcion", "articulo", "nombredelitem", "productoservicio", "nombredelproducto"] },
  { id: "cantidad", label: "Cantidad", req: true, sin: ["cantidad", "cant", "unidades", "cantidaddelitem", "cantidaditem"] },
  { id: "precio", label: "Precio unitario (antes de IVA)", req: true, sin: ["precio", "preciounitario", "valorunitario", "precioitem", "preciodelitem", "valorunidad", "preciobase", "preciounitarioantesdeiva"] },
  { id: "descuento", label: "Descuento % (opcional)", sin: ["descuento", "descuentoitem", "descuentoporcentaje", "porcentajedescuento", "dto", "descuentodelitem"] },
  { id: "cliente", label: "Cliente (opcional)", sin: ["cliente", "nombrecliente", "nombredelcliente", "tercero", "nombretercero", "razonsocial"] },
  { id: "identificacion", label: "NIT / cédula del cliente (opcional)", sin: ["identificacion", "nit", "nitcliente", "cedula", "identificaciondelcliente", "nitocedula", "documentocliente"] },
  { id: "estado", label: "Estado de la factura (opcional)", sin: ["estado", "estadofactura", "estadodedocumento", "estadodeldocumento"] },
];

function detectarEncabezado(matriz) {
  const todas = new Set(CAMPOS_IMPORT.flatMap((c) => c.sin));
  let mejor = { fila: 0, score: -1 };
  for (let r = 0; r < Math.min(25, matriz.length); r++) {
    const score = (matriz[r] || []).filter((c) => todas.has(normImp(c))).length;
    if (score > mejor.score) mejor = { fila: r, score };
  }
  return mejor.fila;
}

function sugerirMapa(encabezados) {
  const mapa = {};
  const usadas = new Set();
  const normH = encabezados.map(normImp);
  for (const c of CAMPOS_IMPORT) {
    const i = normH.findIndex((h, idx) => !usadas.has(idx) && c.sin.includes(h));
    mapa[c.id] = i >= 0 ? i : "";
    if (i >= 0) usadas.add(i);
  }
  for (const c of CAMPOS_IMPORT) {
    if (mapa[c.id] !== "") continue;
    const i = normH.findIndex((h, idx) => !usadas.has(idx) && h && c.sin.some((s) => s.length >= 5 && h.includes(s)));
    mapa[c.id] = i >= 0 ? i : "";
    if (i >= 0) usadas.add(i);
  }
  return mapa;
}

function aNumero(v) {
  if (typeof v === "number") return isFinite(v) ? v : 0;
  let s = String(v == null ? "" : v).replace(/[^\d.,-]/g, "");
  if (!s) return 0;
  const tc = s.includes(","), tp = s.includes(".");
  if (tc && tp) s = s.lastIndexOf(",") > s.lastIndexOf(".") ? s.replace(/\./g, "").replace(",", ".") : s.replace(/,/g, "");
  else if (tc) s = /,\d{1,2}$/.test(s) && s.indexOf(",") === s.lastIndexOf(",") ? s.replace(",", ".") : s.replace(/,/g, "");
  else if (tp) s = /\.\d{3}$/.test(s) && s.indexOf(".") === s.lastIndexOf(".") ? s.replace(".", "") : /\.\d{3}\./.test(s) || s.split(".").length > 2 ? s.replace(/\./g, "") : s;
  const n = Number(s);
  return isFinite(n) ? n : 0;
}

function aFechaISO(v) {
  if (v == null || v === "") return "";
  if (v instanceof Date && !isNaN(v)) return v.toISOString().slice(0, 10);
  if (typeof v === "number" && v > 20000 && v < 80000) {
    const d = XLSX.SSF.parse_date_code(v);
    if (d) return `${String(d.y).padStart(4, "0")}-${String(d.m).padStart(2, "0")}-${String(d.d).padStart(2, "0")}`;
  }
  const s = String(v).trim();
  let m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (m) return `${m[1]}-${m[2].padStart(2, "0")}-${m[3].padStart(2, "0")}`;
  m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
  if (m) return `${m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}`;
  return "";
}

function construirImportacion({ filas, mapa, productos, clientes, ventasExistentes, opciones }) {
  const cel = (fila, campo) => (mapa[campo] === "" || mapa[campo] == null ? "" : fila[mapa[campo]]);
  const porCodigo = new Map(), porNombre = new Map();
  for (const p of productos) {
    if (p.codigo) porCodigo.set(normImp(p.codigo), p);
    if (p.nombre) porNombre.set(normImp(p.nombre), p);
  }
  const digitos = (s) => String(s || "").replace(/\D/g, "");
  const cliPorNit = new Map(), cliPorNombre = new Map();
  for (const c of clientes) {
    if (digitos(c.nit).length >= 5) cliPorNit.set(digitos(c.nit), c);
    cliPorNombre.set(normImp(c.nombre), c);
  }
  const yaImportadas = new Set(ventasExistentes.filter((v) => v.numeroExterno).map((v) => String(v.numeroExterno)));

  const res = { ventas: [], clientesNuevos: [], productosNuevos: [], sinMatch: new Map(), omitidas: { anuladas: 0, duplicadas: 0, despuesCorte: 0, fechaInvalida: 0 }, lineas: 0, lineasSinProducto: 0, facturasLeidas: 0 };
  const facturas = new Map();
  let ctx = { numero: "", fecha: "", cliente: "", ident: "", estado: "" };

  for (const fila of filas) {
    let numero = String(cel(fila, "numero") ?? "").trim();
    if (numero) {
      ctx = { numero, fecha: cel(fila, "fecha") || (ctx.numero === numero ? ctx.fecha : ""), cliente: String(cel(fila, "cliente") || (ctx.numero === numero ? ctx.cliente : "")).trim(), ident: String(cel(fila, "identificacion") || (ctx.numero === numero ? ctx.ident : "")).trim(), estado: String(cel(fila, "estado") || (ctx.numero === numero ? ctx.estado : "")).trim() };
    } else if (ctx.numero) {
      numero = ctx.numero;
    } else continue;

    const ref = String(cel(fila, "referencia") ?? "").trim();
    const nom = String(cel(fila, "producto") ?? "").trim();
    const cant = aNumero(cel(fila, "cantidad"));
    if ((!ref && !nom) || !(cant > 0)) continue;
    const precioBruto = aNumero(cel(fila, "precio"));
    const desc = Math.min(100, Math.max(0, aNumero(cel(fila, "descuento"))));
    const precio = precioBruto * (1 - desc / 100);

    let f = facturas.get(numero);
    if (!f) { f = { numero, fecha: ctx.fecha, cliente: ctx.cliente, ident: ctx.ident, estado: ctx.estado, lineas: [] }; facturas.set(numero, f); }
    f.lineas.push({ ref, nom, cant, precio });
  }

  const nuevosProd = new Map(); // clave -> producto creado
  const nuevosCli = new Map();
  for (const f of facturas.values()) {
    res.facturasLeidas++;
    const est = normImp(f.estado);
    if (opciones.omitirAnuladas && (est.includes("void") || est.includes("anulad") || est.includes("cancel"))) { res.omitidas.anuladas++; continue; }
    const fecha = aFechaISO(f.fecha);
    if (!fecha) { res.omitidas.fechaInvalida++; continue; }
    if (opciones.corte && fecha >= opciones.corte) { res.omitidas.despuesCorte++; continue; }
    if (yaImportadas.has(String(f.numero))) { res.omitidas.duplicadas++; continue; }

    const items = [];
    for (const l of f.lineas) {
      let p = (l.ref && porCodigo.get(normImp(l.ref))) || (l.nom && porNombre.get(normImp(l.nom))) || null;
      if (!p) {
        const clave = normImp(l.ref || l.nom);
        if (opciones.crearProductos) {
          p = nuevosProd.get(clave);
          if (!p) {
            p = { id: uid(), codigo: l.ref || "IMP-" + (nuevosProd.size + 1), nombre: l.nom || l.ref, categoria: "Sin categoría", unidad: "und", precio: l.precio, costo: 0, stock: 0, stockMin: 0, imagenUrl: "", codigoBarras: "", importado: true };
            nuevosProd.set(clave, p);
          }
        } else {
          const k = clave || "?";
          const prev = res.sinMatch.get(k) || { ref: l.ref, nombre: l.nom, veces: 0, unidades: 0 };
          prev.veces++; prev.unidades += l.cant;
          res.sinMatch.set(k, prev);
          res.lineasSinProducto++;
          continue;
        }
      }
      items.push({ productoId: p.id, nombre: p.nombre, codigo: p.codigo, cantidad: l.cant, precio: l.precio, costo: Number(p.costo) || 0 });
    }
    if (!items.length) continue;

    let clienteId = "cli-generico", clienteNombre = "Cliente Mostrador";
    if (f.cliente || f.ident) {
      let c = (digitos(f.ident).length >= 5 && cliPorNit.get(digitos(f.ident))) || (f.cliente && cliPorNombre.get(normImp(f.cliente))) || null;
      if (!c) {
        const k = digitos(f.ident) || normImp(f.cliente);
        c = nuevosCli.get(k);
        if (!c) { c = { id: uid(), nombre: f.cliente || f.ident, nit: f.ident, telefono: "", direccion: "", importado: true }; nuevosCli.set(k, c); }
      }
      clienteId = c.id; clienteNombre = c.nombre;
    }
    const subtotal = items.reduce((s, i) => s + i.cantidad * i.precio, 0);
    res.lineas += items.length;
    res.ventas.push({
      id: uid(), numero: "AL-" + f.numero, numeroExterno: String(f.numero), fecha, hora: "12:00", clienteId, clienteNombre, items,
      subtotal, descuento: 0, total: subtotal, metodoPago: "efectivo", valorRecibido: null, cambio: null, cotizacionId: null,
      vendedorId: null, vendedorNombre: "", cajeroId: null, cajeroNombre: "", importado: true,
    });
  }
  res.productosNuevos = [...nuevosProd.values()];
  res.clientesNuevos = [...nuevosCli.values()];
  res.sinMatch = [...res.sinMatch.values()].sort((a, b) => b.unidades - a.unidades);
  return res;
}

function ImportarHistorial({ ventas, clientes, productos, importaciones, persistVentas, persistClientes, persistProductos, persistImportaciones, exportarDatos, notify }) {
  const [archivo, setArchivo] = useState("");
  const [matriz, setMatriz] = useState(null); // filas del Excel
  const [filaEnc, setFilaEnc] = useState(0);
  const [mapa, setMapa] = useState({});
  const [crearProductos, setCrearProductos] = useState(false);
  const [omitirAnuladas, setOmitirAnuladas] = useState(true);
  const primeraManual = useMemo(() => ventas.filter((v) => !v.importado).reduce((m, v) => (!m || v.fecha < m ? v.fecha : m), ""), [ventas]);
  const [corte, setCorte] = useState("");
  const [confirmando, setConfirmando] = useState(false);
  const [deshacerId, setDeshacerId] = useState(null);

  useEffect(() => { setCorte(primeraManual); }, [primeraManual]);

  function leerArchivo(file) {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(new Uint8Array(evt.target.result), { type: "array" });
        const hoja = wb.Sheets[wb.SheetNames[0]];
        const m = XLSX.utils.sheet_to_json(hoja, { header: 1, defval: "", raw: true });
        if (!m.length) { notify("El archivo está vacío", "error"); return; }
        const fe = detectarEncabezado(m);
        setArchivo(file.name); setMatriz(m); setFilaEnc(fe); setMapa(sugerirMapa((m[fe] || []).map(String))); setConfirmando(false);
      } catch (err) {
        notify("No se pudo leer el archivo. Usa .xlsx, .xls o .csv", "error");
      }
    };
    reader.readAsArrayBuffer(file);
  }

  const encabezados = matriz ? (matriz[filaEnc] || []).map((h, i) => String(h || "").trim() || `Columna ${i + 1}`) : [];
  const filasDatos = useMemo(() => (matriz ? matriz.slice(filaEnc + 1).filter((r) => r.some((c) => c !== "" && c != null)) : []), [matriz, filaEnc]);
  const faltantes = CAMPOS_IMPORT.filter((c) => c.req && (mapa[c.id] === "" || mapa[c.id] == null));
  const sinProductoCol = (mapa.referencia === "" || mapa.referencia == null) && (mapa.producto === "" || mapa.producto == null);
  const listo = matriz && faltantes.length === 0 && !sinProductoCol;

  const prev = useMemo(
    () => (listo ? construirImportacion({ filas: filasDatos, mapa, productos, clientes, ventasExistentes: ventas, opciones: { crearProductos, omitirAnuladas, corte } }) : null),
    [listo, filasDatos, mapa, productos, clientes, ventas, crearProductos, omitirAnuladas, corte]
  );

  const fechas = prev ? prev.ventas.map((v) => v.fecha).sort() : [];
  const totalImp = prev ? prev.ventas.reduce((s, v) => s + v.total, 0) : 0;

  function confirmar() {
    if (!prev || !prev.ventas.length) return;
    exportarDatos(false); // respaldo previo
    const loteId = uid();
    const marca = (x) => ({ ...x, loteId });
    persistVentas([...ventas, ...prev.ventas.map(marca)]);
    if (prev.clientesNuevos.length) persistClientes([...clientes, ...prev.clientesNuevos.map(marca)]);
    if (prev.productosNuevos.length) persistProductos([...productos, ...prev.productosNuevos.map(marca)]);
    persistImportaciones([...importaciones, {
      id: loteId, fecha: new Date().toISOString(), archivo, ventas: prev.ventas.length, lineas: prev.lineas, clientes: prev.clientesNuevos.length, productos: prev.productosNuevos.length,
      desde: fechas[0], hasta: fechas[fechas.length - 1], total: totalImp,
    }]);
    notify(`Importadas ${prev.ventas.length} facturas. Se descargó un respaldo de tus datos anteriores.`);
    setMatriz(null); setArchivo(""); setConfirmando(false);
  }

  function deshacer(lote) {
    const idsVentas = new Set(ventas.filter((v) => v.loteId === lote.id).map((v) => v.id));
    persistVentas(ventas.filter((v) => v.loteId !== lote.id));
    if (clientes.some((c) => c.loteId === lote.id)) persistClientes(clientes.filter((c) => c.loteId !== lote.id));
    let conservados = 0;
    if (productos.some((p) => p.loteId === lote.id)) {
      persistProductos(productos.filter((p) => { if (p.loteId !== lote.id) return true; if (Number(p.stock) !== 0) { conservados++; return true; } return false; }));
    }
    persistImportaciones(importaciones.filter((i) => i.id !== lote.id));
    setDeshacerId(null);
    notify(`Importación deshecha: ${idsVentas.size} facturas eliminadas` + (conservados ? `. ${conservados} productos se conservaron porque ya tienen existencias.` : "."));
  }

  function descargarSinMatch() {
    descargarCSV("productos-sin-coincidencia.csv", [["Referencia", "Nombre", "Veces vendido", "Unidades"], ...prev.sinMatch.map((x) => [x.ref, x.nombre, x.veces, x.unidades])]);
  }

  const filaPrev = matriz ? (matriz.slice(filaEnc + 1, filaEnc + 4)) : [];

  return (
    <div>
      <div className="srtf-card">
        <h3>Importar historial de ventas</h3>
        <p className="srtf-hint">
          Sube un Excel o CSV de facturas de venta con una fila por producto vendido (por ejemplo, la exportación de Alegra). Sirve para que los análisis tengan meses de historia.
          La importación <strong>no cambia el inventario</strong>, no crea cartera y no gasta numeración. Puedes deshacerla completa cuando quieras.
        </p>
        <input type="file" accept=".xlsx,.xls,.csv" onChange={(e) => { leerArchivo(e.target.files[0]); e.target.value = ""; }} />
      </div>

      {matriz && (
        <div className="srtf-card">
          <h3>1. Revisa las columnas <span style={{ fontWeight: 400, color: "#8894A0", fontSize: 12 }}>({archivo}, {filasDatos.length} filas)</span></h3>
          <div className="srtf-formgrid">
            <div>
              <label className="srtf-label">Fila de encabezados</label>
              <input className="srtf-input" type="number" min="1" value={filaEnc + 1} onChange={(e) => { const n = Math.max(0, Math.min(matriz.length - 1, (Number(e.target.value) || 1) - 1)); setFilaEnc(n); setMapa(sugerirMapa((matriz[n] || []).map(String))); }} />
            </div>
            {CAMPOS_IMPORT.map((c) => (
              <div key={c.id}>
                <label className="srtf-label">{c.label}{c.req ? " *" : ""}</label>
                <select className="srtf-input" value={mapa[c.id] === "" || mapa[c.id] == null ? "" : mapa[c.id]} onChange={(e) => setMapa({ ...mapa, [c.id]: e.target.value === "" ? "" : Number(e.target.value) })}>
                  <option value="">— No usar —</option>
                  {encabezados.map((h, i) => <option key={i} value={i}>{h}</option>)}
                </select>
              </div>
            ))}
          </div>
          {faltantes.length > 0 && <div className="srtf-banner-error" style={{ marginTop: 6 }}>Falta indicar: {faltantes.map((c) => c.label).join(", ")}.</div>}
          {faltantes.length === 0 && sinProductoCol && <div className="srtf-banner-error" style={{ marginTop: 6 }}>Indica la columna de referencia o de nombre del producto. Si tu archivo solo trae un total por factura, sin productos, no sirve para este análisis.</div>}
          <div style={{ overflowX: "auto", marginTop: 8 }}>
            <table className="srtf-table">
              <thead><tr>{encabezados.slice(0, 12).map((h, i) => <th key={i}>{h}</th>)}</tr></thead>
              <tbody>{filaPrev.map((r, i) => <tr key={i}>{encabezados.slice(0, 12).map((_, j) => <td key={j}>{String(r[j] == null ? "" : r[j]).slice(0, 28)}</td>)}</tr>)}</tbody>
            </table>
          </div>
        </div>
      )}

      {prev && (
        <div className="srtf-card">
          <h3>2. Opciones y vista previa</h3>
          <label style={{ display: "flex", gap: 8, alignItems: "center", fontSize: 13, marginBottom: 8 }}>
            <input type="checkbox" checked={omitirAnuladas} onChange={(e) => setOmitirAnuladas(e.target.checked)} /> Omitir facturas anuladas
          </label>
          <label style={{ display: "flex", gap: 8, alignItems: "center", fontSize: 13, marginBottom: 8 }}>
            <input type="checkbox" checked={crearProductos} onChange={(e) => setCrearProductos(e.target.checked)} /> Crear los productos que no existan en mi inventario (con existencias 0 y costo 0)
          </label>
          <label className="srtf-label">Importar solo facturas anteriores a esta fecha (evita duplicar lo que ya facturaste aquí)</label>
          <input className="srtf-input" type="date" style={{ maxWidth: 220 }} value={corte} onChange={(e) => setCorte(e.target.value)} />
          {primeraManual && <div className="srtf-hint">Tu primera factura hecha en el sistema es del {fmtDate(primeraManual)}.</div>}

          <div className="srtf-grid-cards" style={{ marginTop: 10 }}>
            <MetricCard label="Facturas a importar" value={String(prev.ventas.length)} hint={`${prev.lineas} líneas de producto`} />
            <MetricCard label="Rango de fechas" value={fechas.length ? `${fmtDate(fechas[0])} → ${fmtDate(fechas[fechas.length - 1])}` : "—"} />
            <MetricCard label="Valor (antes de IVA)" value={formatCOP(totalImp)} />
            <MetricCard label="Clientes nuevos" value={String(prev.clientesNuevos.length)} />
            <MetricCard label="Productos nuevos" value={String(prev.productosNuevos.length)} />
            <MetricCard label="Líneas sin producto" value={String(prev.lineasSinProducto)} hint={prev.sinMatch.length ? `${prev.sinMatch.length} referencias no coinciden` : "Todas coinciden"} tone={prev.lineasSinProducto > 0 ? "warn" : "ok"} />
          </div>
          <div className="srtf-hint">
            Omitidas: {prev.omitidas.anuladas} anuladas · {prev.omitidas.duplicadas} ya importadas · {prev.omitidas.despuesCorte} desde la fecha de corte · {prev.omitidas.fechaInvalida} con fecha ilegible.
          </div>

          {prev.sinMatch.length > 0 && (
            <div style={{ marginTop: 10 }}>
              <div className="srtf-row-title">Productos del archivo que no están en tu inventario (se ignoran sus líneas)</div>
              <table className="srtf-table">
                <thead><tr><th>Referencia</th><th>Nombre</th><th style={{ textAlign: "right" }}>Unidades</th></tr></thead>
                <tbody>{prev.sinMatch.slice(0, 8).map((x, i) => <tr key={i}><td>{x.ref}</td><td>{x.nombre}</td><td style={{ textAlign: "right" }}>{x.unidades}</td></tr>)}</tbody>
              </table>
              <button className="srtf-linklike" onClick={descargarSinMatch}>Descargar la lista completa ({prev.sinMatch.length})</button>
            </div>
          )}

          <div style={{ marginTop: 14, display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
            {!confirmando ? (
              <button className="srtf-btn-primary" disabled={!prev.ventas.length} onClick={() => setConfirmando(true)}>Importar {prev.ventas.length} facturas</button>
            ) : (
              <>
                <span style={{ fontSize: 13 }}>Se descargará un respaldo de tus datos actuales y luego se importará. ¿Continuar?</span>
                <button className="srtf-btn-primary" onClick={confirmar}>Sí, importar</button>
                <button className="srtf-btn-secondary" onClick={() => setConfirmando(false)}>Cancelar</button>
              </>
            )}
          </div>
        </div>
      )}

      <div className="srtf-card">
        <h3>Importaciones realizadas</h3>
        {importaciones.length === 0 && <div className="srtf-empty">Aún no has importado historial.</div>}
        {importaciones.length > 0 && (
          <table className="srtf-table">
            <thead><tr><th>Fecha</th><th>Archivo</th><th>Facturas</th><th>Período</th><th style={{ textAlign: "right" }}>Valor</th><th></th></tr></thead>
            <tbody>
              {[...importaciones].reverse().map((l) => (
                <tr key={l.id}>
                  <td>{fmtDate(l.fecha.slice(0, 10))}</td>
                  <td>{l.archivo}</td>
                  <td>{l.ventas}{l.clientes ? ` (+${l.clientes} clientes)` : ""}{l.productos ? ` (+${l.productos} productos)` : ""}</td>
                  <td>{l.desde ? `${fmtDate(l.desde)} → ${fmtDate(l.hasta)}` : ""}</td>
                  <td style={{ textAlign: "right" }}>{formatCOP(l.total)}</td>
                  <td style={{ textAlign: "right", whiteSpace: "nowrap" }}>
                    {deshacerId === l.id ? (
                      <>
                        <button className="srtf-btn-primary" onClick={() => deshacer(l)}>Sí, deshacer</button>{" "}
                        <button className="srtf-btn-secondary" onClick={() => setDeshacerId(null)}>No</button>
                      </>
                    ) : (
                      <button className="srtf-linklike" onClick={() => setDeshacerId(l.id)}>Deshacer importación</button>
                    )}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
        <div className="srtf-hint" style={{ marginTop: 8 }}>Deshacer elimina solo lo que trajo ese archivo: sus facturas, los clientes nuevos y los productos nuevos que sigan sin existencias. Lo que registraste a mano no se toca.</div>
      </div>
    </div>
  );
}

/* =========================== CENTRO DE ANALÍTICA =========================== */

/* Motor de hallazgos: compara el período elegido con el período anterior de igual duración y devuelve
   una lista de hechos con su impacto estimado en pesos. No inventa nada: cada cifra sale de ventas,
   devoluciones, egresos, cartera e inventario registrados. */
function agregarPeriodo(ventas, prodMap, desde, hasta) {
  const r = { ventas: 0, costo: 0, subtotal: 0, facturas: 0, porProducto: new Map(), porCliente: new Map(), porDia: new Map(), porDiaSemana: [0, 0, 0, 0, 0, 0, 0] };
  for (const v of ventas) {
    if (v.fecha < desde || v.fecha > hasta) continue;
    r.ventas += v.total;
    r.subtotal += Number(v.subtotal) || v.total;
    r.facturas += 1;
    r.porDia.set(v.fecha, (r.porDia.get(v.fecha) || 0) + v.total);
    const dow = new Date(v.fecha + "T12:00:00").getDay();
    r.porDiaSemana[dow] += v.total;
    const f = v.subtotal > 0 ? v.total / v.subtotal : 1;
    let costoVenta = 0;
    for (const i of v.items || []) {
      const p = prodMap.get(i.productoId);
      const q = Number(i.cantidad) || 0;
      const ing = q * (Number(i.precio) || 0) * f;
      const cos = q * (p ? Number(p.costo) || 0 : 0);
      costoVenta += cos;
      let a = r.porProducto.get(i.productoId);
      if (!a) { a = { id: i.productoId, nombre: i.nombre || (p && p.nombre) || "Producto", cantidad: 0, ingreso: 0, costo: 0 }; r.porProducto.set(i.productoId, a); }
      a.cantidad += q; a.ingreso += ing; a.costo += cos;
    }
    r.costo += costoVenta;
    const ck = v.clienteId || "cli-generico";
    let c = r.porCliente.get(ck);
    if (!c) { c = { id: ck, nombre: v.clienteNombre || "Cliente", ingreso: 0, costo: 0, facturas: 0 }; r.porCliente.set(ck, c); }
    c.ingreso += v.total; c.costo += costoVenta; c.facturas += 1;
  }
  r.utilidad = r.ventas - r.costo;
  r.margen = r.ventas > 0 ? (r.utilidad / r.ventas) * 100 : 0;
  r.ticket = r.facturas > 0 ? r.ventas / r.facturas : 0;
  r.descuentos = Math.max(0, r.subtotal - r.ventas);
  return r;
}

const NOMBRES_DIA = ["domingo", "lunes", "martes", "miércoles", "jueves", "viernes", "sábado"];

function calcularCentro({ productos, ventas, devoluciones, egresos, carteraPorCliente, carteraTotal, operativa, capital, dias, hoy }) {
  hoy = hoy || todayISO();
  const prodMap = new Map(productos.map((p) => [p.id, p]));
  const desde = sumarDiasISO(hoy, -(dias - 1));
  const hastaPrev = sumarDiasISO(desde, -1);
  const desdePrev = sumarDiasISO(desde, -dias);
  const act = agregarPeriodo(ventas, prodMap, desde, hoy);
  const prev = agregarPeriodo(ventas, prodMap, desdePrev, hastaPrev);
  const gastos = egresos.filter((e) => e.fecha >= desde && e.fecha <= hoy).reduce((s, e) => s + (Number(e.valor) || 0), 0);
  const devs = (devoluciones || []).filter((d) => d.fecha >= desde && d.fecha <= hoy).reduce((s, d) => s + (Number(d.total) || 0), 0);
  const H = [];
  const add = (h) => H.push({ impacto: 0, ...h });
  const pct = (a, b) => (b > 0 ? ((a - b) / b) * 100 : null);

  // 1. Ventas vs período anterior
  const dv = pct(act.ventas, prev.ventas);
  if (dv != null && Math.abs(dv) >= 10) {
    const baja = dv < 0;
    add({ id: "ventas", tipo: baja ? "alerta" : "oportunidad", titulo: `Las ventas ${baja ? "bajaron" : "subieron"} ${Math.abs(dv).toFixed(0)}% frente a los ${dias} días anteriores`,
      detalle: `Vendiste ${formatCOP(act.ventas)} contra ${formatCOP(prev.ventas)} en el período anterior.`, impacto: Math.abs(act.ventas - prev.ventas), destino: "reportes", accion: "Ver ventas" });
  }

  // 2. Margen
  if (prev.ventas > 0 && act.ventas > 0 && Math.abs(act.margen - prev.margen) >= 2) {
    const baja = act.margen < prev.margen;
    add({ id: "margen", tipo: baja ? "alerta" : "oportunidad", titulo: `El margen bruto ${baja ? "cayó" : "mejoró"} de ${prev.margen.toFixed(1)}% a ${act.margen.toFixed(1)}%`,
      detalle: baja ? "Estás ganando menos por cada peso vendido. Revisa descuentos, costos nuevos y qué productos están pesando más." : "Estás ganando más por cada peso vendido.",
      impacto: Math.abs(act.margen - prev.margen) / 100 * act.ventas, destino: "pricing", accion: "Revisar precios" });
  }

  // 3. Productos vendidos por debajo del costo
  const bajoCosto = [...act.porProducto.values()].filter((a) => a.cantidad > 0 && a.ingreso < a.costo).sort((a, b) => (b.costo - b.ingreso) - (a.costo - a.ingreso));
  if (bajoCosto.length) {
    const perdida = bajoCosto.reduce((s, a) => s + (a.costo - a.ingreso), 0);
    add({ id: "bajocosto", tipo: "alerta", titulo: bajoCosto.length === 1 ? "1 producto se vendió por debajo del costo" : `${bajoCosto.length} productos se vendieron por debajo del costo`,
      detalle: `Pérdida en el período: ${formatCOP(perdida)}. Los más costosos: ${bajoCosto.slice(0, 3).map((a) => a.nombre).join(", ")}.`, impacto: perdida, destino: "pricing", accion: "Corregir precios" });
  }

  // 4. Descuentos
  if (act.subtotal > 0 && act.descuentos / act.subtotal >= 0.05) {
    add({ id: "descuentos", tipo: "alerta", titulo: `Los descuentos se llevaron ${((act.descuentos / act.subtotal) * 100).toFixed(1)}% de lo facturado`,
      detalle: `Regalaste ${formatCOP(act.descuentos)} en descuentos durante el período.`, impacto: act.descuentos, destino: "facturas", accion: "Ver facturas" });
  }

  // 5. Quiebre inminente (ventas que se pierden por no tener producto)
  const quiebre = operativa.filas.filter((f) => f.urgencia === 0 && f.demandaDia > 0);
  if (quiebre.length) {
    const perdido = quiebre.reduce((s, f) => {
      const p = prodMap.get(f.id);
      const dd = Math.max(0, f.diasEntrega - (f.cobertura || 0));
      return s + f.demandaDia * dd * (p ? Number(p.precio) || 0 : 0);
    }, 0);
    const top = [...quiebre].sort((a, b) => b.demandaDia * b.costo - a.demandaDia * a.costo).slice(0, 3).map((f) => f.nombre).join(", ");
    add({ id: "quiebre", tipo: "alerta", titulo: quiebre.length === 1 ? "1 producto se agotará antes de que llegue un pedido hecho hoy" : `${quiebre.length} productos se agotarán antes de que llegue un pedido hecho hoy`,
      detalle: `Ventas que podrías perder mientras llega la mercancía. Ejemplos: ${top}.`, impacto: perdido, destino: "inteligencia", accion: "Qué comprar" });
  }

  // 6. Capital muerto y exceso
  if (capital.muerto > 0) {
    const n = operativa.filas.filter((f) => f.capitalMuerto > 0).length;
    add({ id: "muerto", tipo: "alerta", titulo: `${formatCOP(capital.muerto)} están inmovilizados en ${n} producto${n === 1 ? "" : "s"} sin ventas`,
      detalle: `Son ${capital.inventario > 0 ? ((capital.muerto / capital.inventario) * 100).toFixed(0) : 0}% de tu inventario a costo. Liquidarlos libera caja para comprar lo que sí rota.`, impacto: capital.muerto, destino: "inteligencia", accion: "Ver capital de trabajo" });
  }
  if (capital.exceso > 0) {
    add({ id: "exceso", tipo: "oportunidad", titulo: `Compraste de más: ${formatCOP(capital.exceso)} sobre lo que necesitas`,
      detalle: `Es inventario por encima de ${operativa.cfg.diasMaxCobertura} días de cobertura. No compres estos productos hasta que se normalice.`, impacto: capital.exceso, destino: "inteligencia", accion: "Ver capital de trabajo" });
  }

  // 7. Cobro de cartera
  if (carteraTotal > 0 && capital.dso != null && capital.dso > 30) {
    add({ id: "cartera", tipo: "alerta", titulo: `Tardas ${Math.round(capital.dso)} días en cobrar lo que vendes a crédito`,
      detalle: `Tienes ${formatCOP(carteraTotal)} por cobrar. Cada día menos de cobro libera ${formatCOP(capital.ventasPeriodo / Math.max(1, operativa.ventana))} de caja.`, impacto: carteraTotal, destino: "cartera", accion: "Ver cartera" });
  }
  const topDeuda = [...(carteraPorCliente || [])].filter((c) => c.saldo > 0).sort((a, b) => b.saldo - a.saldo)[0];
  if (topDeuda && carteraTotal > 0 && topDeuda.saldo / carteraTotal >= 0.4) {
    add({ id: "deudor", tipo: "alerta", titulo: `${topDeuda.cliente.nombre} concentra ${((topDeuda.saldo / carteraTotal) * 100).toFixed(0)}% de tu cartera`,
      detalle: `Te debe ${formatCOP(topDeuda.saldo)}. Si no paga, afecta tu caja.`, impacto: topDeuda.saldo, destino: "cartera", accion: "Ver cartera" });
  }

  // 8. Concentración de clientes y productos
  const clientes = [...act.porCliente.values()].filter((c) => c.id !== "cli-generico").sort((a, b) => b.ingreso - a.ingreso);
  if (clientes.length && act.ventas > 0 && clientes[0].ingreso / act.ventas >= 0.3) {
    add({ id: "dependencia", tipo: "info", titulo: `${clientes[0].nombre} es ${((clientes[0].ingreso / act.ventas) * 100).toFixed(0)}% de tus ventas`,
      detalle: "Dependes mucho de un solo cliente: si se va, se nota. Conviene ampliar la base.", impacto: clientes[0].ingreso, destino: "clientes", accion: "Ver clientes" });
  }
  const prods = [...act.porProducto.values()].sort((a, b) => b.ingreso - a.ingreso);
  const top5 = prods.slice(0, 5).reduce((s, a) => s + a.ingreso, 0);
  if (prods.length >= 10 && act.ventas > 0 && top5 / act.ventas >= 0.5) {
    add({ id: "concentracion", tipo: "info", titulo: `5 productos generan ${((top5 / act.ventas) * 100).toFixed(0)}% de tus ventas`,
      detalle: `${prods.slice(0, 5).map((a) => a.nombre).join(", ")}. Que nunca te falten.`, impacto: top5, destino: "reportes", accion: "Ver rotación" });
  }

  // 9. Gastos vs utilidad
  if (gastos > 0 && act.ventas > 0 && gastos > act.utilidad) {
    add({ id: "gastos", tipo: "alerta", titulo: "Los gastos del período superaron la utilidad bruta",
      detalle: `Utilidad bruta ${formatCOP(act.utilidad)} contra egresos ${formatCOP(gastos)}: resultado ${formatCOP(act.utilidad - gastos)}.`, impacto: gastos - act.utilidad, destino: "finanzas", accion: "Ver estados financieros" });
  }

  // 10. Devoluciones
  if (act.ventas > 0 && devs / act.ventas >= 0.03) {
    add({ id: "devoluciones", tipo: "alerta", titulo: `Las devoluciones son ${((devs / act.ventas) * 100).toFixed(1)}% de las ventas`,
      detalle: `Devolviste ${formatCOP(devs)}. Revisa si hay un producto o proceso que las genera.`, impacto: devs, destino: "devoluciones", accion: "Ver devoluciones" });
  }

  // 11. Productos en alza
  const alza = operativa.filas.filter((f) => f.tendenciaPct >= 30 && f.demandaDia > 0 && (f.clase === "A" || f.clase === "B")).sort((a, b) => b.demandaDia * b.costo - a.demandaDia * a.costo);
  if (alza.length) {
    add({ id: "alza", tipo: "oportunidad", titulo: alza.length === 1 ? "1 producto importante está acelerando sus ventas" : `${alza.length} productos importantes están acelerando sus ventas`,
      detalle: `Suben 30% o más frente al mes anterior: ${alza.slice(0, 3).map((f) => f.nombre).join(", ")}. Asegura inventario y revisa si puedes subir precio.`, impacto: alza.slice(0, 10).reduce((s, f) => s + f.demandaDia * 30 * f.costo, 0), destino: "inteligencia", accion: "Qué comprar" });
  }

  // 12. Día más fuerte
  const totalSem = act.porDiaSemana.reduce((s, x) => s + x, 0);
  if (totalSem > 0 && act.facturas >= 10) {
    const mejor = act.porDiaSemana.indexOf(Math.max(...act.porDiaSemana));
    add({ id: "dia", tipo: "info", titulo: `Tu mejor día es el ${NOMBRES_DIA[mejor]}: ${((act.porDiaSemana[mejor] / totalSem) * 100).toFixed(0)}% de las ventas`,
      detalle: "Programa personal y surtido pensando en ese día.", impacto: 0, destino: "reportes", accion: "Ver ventas" });
  }

  H.sort((a, b) => b.impacto - a.impacto);

  // serie diaria para el gráfico
  const serie = [];
  for (let i = 0; i < dias; i++) {
    const f = sumarDiasISO(desde, i), fp = sumarDiasISO(desdePrev, i);
    serie.push({ fecha: f, valor: act.porDia.get(f) || 0, previo: prev.porDia.get(fp) || 0 });
  }
  const topProductos = [...act.porProducto.values()].sort((a, b) => b.ingreso - a.ingreso).slice(0, 8);
  const topClientes = [...act.porCliente.values()].sort((a, b) => b.ingreso - a.ingreso).slice(0, 8);
  return { act, prev, gastos, devs, hallazgos: H, serie, topProductos, topClientes, desde, hoy, dias };
}

function Variacion({ actual, previo, invertir, puntos }) {
  if (!previo || previo <= 0) return <span style={{ color: "#8894A0" }}>sin período previo</span>;
  const d = puntos ? actual - previo : ((actual - previo) / previo) * 100;
  const bueno = invertir ? d <= 0 : d >= 0;
  return <span style={{ color: Math.abs(d) < 0.5 ? "#8894A0" : bueno ? "#2F8F6B" : "#C0432F", fontWeight: 600 }}>{d >= 0 ? "▲" : "▼"} {Math.abs(d).toFixed(1)}{puntos ? " pts" : "%"}</span>;
}

function GraficoVentasDia({ serie }) {
  const W = 720, H = 150, pad = 4;
  const max = Math.max(1, ...serie.map((s) => Math.max(s.valor, s.previo)));
  const bw = (W - pad * 2) / serie.length;
  const y = (v) => H - 18 - (v / max) * (H - 28);
  const linea = serie.map((s, i) => `${i ? "L" : "M"}${(pad + bw * i + bw / 2).toFixed(1)},${y(s.previo).toFixed(1)}`).join(" ");
  const paso = Math.max(1, Math.ceil(serie.length / 8));
  return (
    <svg viewBox={`0 0 ${W} ${H}`} style={{ width: "100%", height: "auto" }} role="img" aria-label="Ventas por día comparadas con el período anterior">
      {serie.map((s, i) => (
        <g key={s.fecha}>
          <rect x={pad + bw * i + 1} y={y(s.valor)} width={Math.max(1, bw - 2)} height={Math.max(0, H - 18 - y(s.valor))} fill="#2563EB" rx="1.5"><title>{`${fmtDate(s.fecha)}: ${formatCOP(s.valor)} (antes: ${formatCOP(s.previo)})`}</title></rect>
          {i % paso === 0 && <text x={pad + bw * i + bw / 2} y={H - 4} fontSize="9.5" fill="#8894A0" textAnchor="middle">{s.fecha.slice(8)}/{s.fecha.slice(5, 7)}</text>}
        </g>
      ))}
      <path d={linea} fill="none" stroke="#0B1F3A" strokeWidth="1.5" strokeDasharray="4 3" />
    </svg>
  );
}

function CentroAnalitica({ productos, ventas, devoluciones, compras, egresos, proveedores, carteraPorCliente, carteraTotal, operativaConfig, irA }) {
  const [dias, setDias] = useState(30);
  const [filtro, setFiltro] = useState("todos");

  const operativa = useMemo(() => calcularOperativa({ productos, ventas, compras, proveedores, cfg: operativaConfig }), [productos, ventas, compras, proveedores, operativaConfig]);
  const capital = useMemo(
    () => resumenCapitalTrabajo({ filas: operativa.filas, ventas, compras, productos, carteraTotal, ventana: operativa.ventana, hoy: operativa.hoy }),
    [operativa, ventas, compras, productos, carteraTotal]
  );
  const centro = useMemo(
    () => calcularCentro({ productos, ventas, devoluciones, egresos, carteraPorCliente, carteraTotal, operativa, capital, dias }),
    [productos, ventas, devoluciones, egresos, carteraPorCliente, carteraTotal, operativa, capital, dias]
  );
  const { act, prev, hallazgos } = centro;
  const lista = hallazgos.filter((h) => filtro === "todos" || h.tipo === filtro);
  const nAlertas = hallazgos.filter((h) => h.tipo === "alerta").length;
  const nOport = hallazgos.filter((h) => h.tipo === "oportunidad").length;
  const enRiesgo = hallazgos.filter((h) => h.tipo === "alerta" && ["muerto", "quiebre", "bajocosto", "descuentos"].includes(h.id)).reduce((s, h) => s + h.impacto, 0);

  if (!ventas.length) {
    return (
      <div>
        <PageHeader title="Centro de analítica" subtitle="Lo que está pasando en tu negocio y qué hacer al respecto" />
        <div className="srtf-card"><div className="srtf-empty">Aún no hay ventas registradas. En cuanto factures, aquí aparecerán los hallazgos automáticos: qué sube, qué cae, dónde pierdes plata y qué comprar.</div></div>
      </div>
    );
  }

  return (
    <div>
      <PageHeader
        title="Centro de analítica"
        subtitle={`Del ${fmtDate(centro.desde)} al ${fmtDate(centro.hoy)}, comparado con los ${dias} días anteriores`}
        action={
          <select className="srtf-input" style={{ width: "auto", marginBottom: 0 }} value={dias} onChange={(e) => setDias(Number(e.target.value))} aria-label="Período">
            <option value={7}>Últimos 7 días</option>
            <option value={30}>Últimos 30 días</option>
            <option value={90}>Últimos 90 días</option>
          </select>
        }
      />

      <div className="srtf-grid-cards">
        <div className="srtf-metric"><div className="srtf-metric-label">Ventas</div><div className="srtf-metric-value">{formatCOP(act.ventas)}</div><div className="srtf-metric-hint"><Variacion actual={act.ventas} previo={prev.ventas} /> · {act.facturas} facturas</div></div>
        <div className="srtf-metric"><div className="srtf-metric-label">Utilidad bruta</div><div className="srtf-metric-value">{formatCOP(act.utilidad)}</div><div className="srtf-metric-hint"><Variacion actual={act.utilidad} previo={prev.utilidad} /></div></div>
        <div className="srtf-metric"><div className="srtf-metric-label">Margen bruto</div><div className="srtf-metric-value">{act.margen.toFixed(1)}%</div><div className="srtf-metric-hint"><Variacion actual={act.margen} previo={prev.margen} puntos /></div></div>
        <div className="srtf-metric"><div className="srtf-metric-label">Ticket promedio</div><div className="srtf-metric-value">{formatCOP(act.ticket)}</div><div className="srtf-metric-hint"><Variacion actual={act.ticket} previo={prev.ticket} /></div></div>
        <div className="srtf-metric"><div className="srtf-metric-label">Capital de trabajo</div><div className="srtf-metric-value">{formatCOP(capital.capitalTrabajo)}</div><div className="srtf-metric-hint">{capital.ciclo != null ? `Ciclo de caja: ${Math.round(capital.ciclo)} días` : "Inventario + cartera − deudas"}</div></div>
        <MetricCard label="Dinero en riesgo" value={formatCOP(enRiesgo)} hint="Inmovilizado, perdido o regalado" tone={enRiesgo > 0 ? "warn" : "ok"} />
      </div>

      <div className="srtf-card">
        <h3>Ventas por día <span style={{ fontWeight: 400, color: "#8894A0", fontSize: 12 }}>(barras: este período · línea punteada: período anterior)</span></h3>
        <GraficoVentasDia serie={centro.serie} />
      </div>

      <div className="srtf-card">
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 8, marginBottom: 6 }}>
          <h3 style={{ margin: 0 }}>Hallazgos, de mayor a menor impacto en pesos</h3>
          <div className="srtf-reporttabs" style={{ margin: 0 }}>
            {[["todos", `Todos (${hallazgos.length})`], ["alerta", `Alertas (${nAlertas})`], ["oportunidad", `Oportunidades (${nOport})`], ["info", "Para saber"]].map(([id, lab]) => (
              <button key={id} className={filtro === id ? "active" : ""} onClick={() => setFiltro(id)}>{lab}</button>
            ))}
          </div>
        </div>
        {lista.length === 0 && <div className="srtf-empty">{hallazgos.length === 0 ? "No se detectó nada fuera de lo normal en este período." : "Nada en esta categoría."}</div>}
        {lista.map((h) => (
          <div key={h.id} className={"srtf-hallazgo " + h.tipo}>
            <div style={{ flex: 1, minWidth: 0 }}>
              <div className="srtf-row-title" style={{ fontSize: 14 }}>{h.titulo}</div>
              <div className="srtf-row-sub" style={{ fontSize: 12.5, marginTop: 2 }}>{h.detalle}</div>
            </div>
            <div style={{ textAlign: "right", flexShrink: 0 }}>
              {h.impacto > 0 && <div style={{ fontWeight: 700, fontSize: 14 }}>{formatCOP(h.impacto)}</div>}
              {irA && <button className="srtf-linklike" onClick={() => irA(h.destino)}>{h.accion}</button>}
            </div>
          </div>
        ))}
      </div>

      <div className="srtf-grid-2">
        <div className="srtf-card">
          <h3>Productos que más aportan</h3>
          <table className="srtf-table">
            <thead><tr><th>Producto</th><th style={{ textAlign: "right" }}>Vendido</th><th style={{ textAlign: "right" }}>Margen</th></tr></thead>
            <tbody>
              {centro.topProductos.map((a) => (
                <tr key={a.id}><td>{a.nombre}</td><td style={{ textAlign: "right" }}>{formatCOP(a.ingreso)}</td>
                  <td style={{ textAlign: "right", color: a.ingreso < a.costo ? "#C0432F" : undefined }}>{a.ingreso > 0 ? (((a.ingreso - a.costo) / a.ingreso) * 100).toFixed(0) : 0}%</td></tr>
              ))}
            </tbody>
          </table>
        </div>
        <div className="srtf-card">
          <h3>Clientes que más compran</h3>
          <table className="srtf-table">
            <thead><tr><th>Cliente</th><th style={{ textAlign: "right" }}>Comprado</th><th style={{ textAlign: "right" }}>Margen</th></tr></thead>
            <tbody>
              {centro.topClientes.map((c) => (
                <tr key={c.id}><td>{c.nombre}</td><td style={{ textAlign: "right" }}>{formatCOP(c.ingreso)}</td>
                  <td style={{ textAlign: "right", color: c.ingreso < c.costo ? "#C0432F" : undefined }}>{c.ingreso > 0 ? (((c.ingreso - c.costo) / c.ingreso) * 100).toFixed(0) : 0}%</td></tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

/* =========================== REPORTES =========================== */
function primerDiaMes() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-01`;
}

function diasEntre(desde, hasta) {
  const ms = new Date(hasta + "T00:00:00") - new Date(desde + "T00:00:00");
  return Math.max(1, Math.round(ms / 86400000) + 1);
}

function fechaHaceDias(n) {
  const d = new Date();
  d.setDate(d.getDate() - n);
  return d.toISOString().slice(0, 10);
}

const REPORTES_VENTAS = [
  { id: "generales", label: "Ventas generales" },
  { id: "por-item", label: "Ventas por ítem" },
  { id: "rentabilidad", label: "Rentabilidad por ítem" },
  { id: "rotacion", label: "Rotación de inventario" },
];

const REPORTES_ANALITICA = [
  { id: "prediccion", label: "Predicción de demanda" },
  { id: "tendencias", label: "Tendencias de ventas" },
];

function Reportes({ ventas, productos }) {
  const [modulo, setModulo] = useState("ventas");
  const [reporte, setReporte] = useState("generales");
  const [reporteAnalitica, setReporteAnalitica] = useState("prediccion");
  const [desde, setDesde] = useState(primerDiaMes());
  const [hasta, setHasta] = useState(todayISO());

  const ventasFiltradas = useMemo(
    () => ventas.filter((v) => v.fecha >= desde && v.fecha <= hasta),
    [ventas, desde, hasta]
  );

  return (
    <div>
      <PageHeader title="Reportes" subtitle={`Módulo de reportes · Submódulo: ${modulo === "ventas" ? "Ventas" : "Analítica"}`} />

      <div className="srtf-card">
        <div className="srtf-reportmodules">
          <button className={"srtf-reportmodule" + (modulo === "ventas" ? " active" : "")} onClick={() => setModulo("ventas")}>Ventas</button>
          <button className={"srtf-reportmodule" + (modulo === "analitica" ? " active" : "")} onClick={() => setModulo("analitica")}>Analítica</button>
        </div>

        {modulo === "ventas" && (
          <>
            <div className="srtf-inline-form">
              <div>
                <label className="srtf-label">Desde</label>
                <input type="date" className="srtf-input" value={desde} onChange={(e) => setDesde(e.target.value)} />
              </div>
              <div>
                <label className="srtf-label">Hasta</label>
                <input type="date" className="srtf-input" value={hasta} onChange={(e) => setHasta(e.target.value)} />
              </div>
            </div>

            <div className="srtf-reporttabs">
              {REPORTES_VENTAS.map((r) => (
                <button key={r.id} className={"srtf-reporttab" + (reporte === r.id ? " active" : "")} onClick={() => setReporte(r.id)}>
                  {r.label}
                </button>
              ))}
            </div>
          </>
        )}

        {modulo === "analitica" && (
          <div className="srtf-reporttabs">
            {REPORTES_ANALITICA.map((r) => (
              <button key={r.id} className={"srtf-reporttab" + (reporteAnalitica === r.id ? " active" : "")} onClick={() => setReporteAnalitica(r.id)}>
                {r.label}
              </button>
            ))}
          </div>
        )}
      </div>

      {modulo === "ventas" && reporte === "generales" && <ReporteVentasGenerales ventas={ventasFiltradas} desde={desde} hasta={hasta} />}
      {modulo === "ventas" && reporte === "por-item" && <ReporteVentasPorItem ventas={ventasFiltradas} />}
      {modulo === "ventas" && reporte === "rentabilidad" && <ReporteRentabilidad ventas={ventasFiltradas} productos={productos} />}
      {modulo === "ventas" && reporte === "rotacion" && <ReporteRotacion ventas={ventasFiltradas} productos={productos} desde={desde} hasta={hasta} />}

      {modulo === "analitica" && reporteAnalitica === "prediccion" && <ReportePrediccionDemanda ventas={ventas} productos={productos} />}
      {modulo === "analitica" && reporteAnalitica === "tendencias" && <ReporteTendencias ventas={ventas} productos={productos} />}
    </div>
  );
}

function ReporteVentasGenerales({ ventas, desde, hasta }) {
  const total = ventas.reduce((s, v) => s + v.total, 0);
  const numFacturas = ventas.length;
  const ticketPromedio = numFacturas ? total / numFacturas : 0;

  const porMetodo = { efectivo: { n: 0, total: 0 }, transferencia: { n: 0, total: 0 }, credito: { n: 0, total: 0 } };
  for (const v of ventas) {
    if (porMetodo[v.metodoPago]) { porMetodo[v.metodoPago].n += 1; porMetodo[v.metodoPago].total += v.total; }
  }

  const porDiaMap = new Map();
  for (const v of ventas) {
    const acc = porDiaMap.get(v.fecha) || { n: 0, total: 0 };
    acc.n += 1; acc.total += v.total;
    porDiaMap.set(v.fecha, acc);
  }
  const porDia = [...porDiaMap.entries()].sort((a, b) => (a[0] < b[0] ? 1 : -1));

  return (
    <div>
      <div className="srtf-grid-cards">
        <MetricCard label="Total vendido" value={formatCOP(total)} hint={`${fmtDate(desde)} – ${fmtDate(hasta)}`} />
        <MetricCard label="Facturas emitidas" value={String(numFacturas)} />
        <MetricCard label="Ticket promedio" value={formatCOP(ticketPromedio)} />
      </div>

      <div className="srtf-card">
        <h3>Por método de pago</h3>
        {numFacturas === 0 && <p className="srtf-empty">No hay ventas en este rango de fechas.</p>}
        {numFacturas > 0 && (
          <table className="srtf-table">
            <thead><tr><th>Método</th><th>Facturas</th><th>Total</th><th>% del total</th></tr></thead>
            <tbody>
              {Object.entries(porMetodo).map(([m, d]) => (
                <tr key={m}>
                  <td>{labelPago(m)}</td>
                  <td>{d.n}</td>
                  <td>{formatCOP(d.total)}</td>
                  <td>{total ? ((d.total / total) * 100).toFixed(1) : "0.0"}%</td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>

      <div className="srtf-card">
        <h3>Por día</h3>
        {porDia.length === 0 && <p className="srtf-empty">No hay ventas en este rango de fechas.</p>}
        {porDia.length > 0 && (
          <table className="srtf-table">
            <thead><tr><th>Fecha</th><th>Facturas</th><th>Total</th></tr></thead>
            <tbody>
              {porDia.map(([fecha, d]) => (
                <tr key={fecha}><td>{fmtDate(fecha)}</td><td>{d.n}</td><td>{formatCOP(d.total)}</td></tr>
              ))}
            </tbody>
          </table>
        )}
      </div>
    </div>
  );
}

function ReporteVentasPorItem({ ventas }) {
  const [search, setSearch] = useState("");
  const [page, setPage] = useState(1);
  const perPage = 50;

  const filas = useMemo(() => {
    const map = new Map();
    for (const v of ventas) {
      const factor = v.subtotal ? v.total / v.subtotal : 1; // reparte el descuento de la factura entre sus ítems
      for (const i of v.items) {
        const acc = map.get(i.productoId) || { nombre: i.nombre, codigo: i.codigo, cantidad: 0, ingresos: 0 };
        acc.cantidad += Number(i.cantidad);
        acc.ingresos += Number(i.cantidad) * Number(i.precio) * factor;
        map.set(i.productoId, acc);
      }
    }
    return [...map.values()].sort((a, b) => b.ingresos - a.ingresos);
  }, [ventas]);

  const totalIngresos = filas.reduce((s, f) => s + f.ingresos, 0);
  const filtradas = useMemo(
    () => filas.filter((f) => !search || f.nombre.toLowerCase().includes(search.toLowerCase()) || f.codigo.toLowerCase().includes(search.toLowerCase())),
    [filas, search]
  );
  const totalPages = Math.max(1, Math.ceil(filtradas.length / perPage));
  const pageItems = filtradas.slice((page - 1) * perPage, page * perPage);

  return (
    <div className="srtf-card">
      <h3>Ventas por ítem</h3>
      <p className="srtf-hint">Los ingresos ya incluyen el descuento aplicado en cada factura, repartido proporcionalmente entre sus productos.</p>
      <input className="srtf-input" placeholder="Buscar producto…" value={search} onChange={(e) => { setSearch(e.target.value); setPage(1); }} />
      {filtradas.length === 0 && <p className="srtf-empty">No hay ventas en este rango de fechas.</p>}
      {filtradas.length > 0 && (
        <>
          <table className="srtf-table">
            <thead><tr><th>Código</th><th>Producto</th><th>Cantidad vendida</th><th>Ingresos</th><th>% del total</th></tr></thead>
            <tbody>
              {pageItems.map((f) => (
                <tr key={f.codigo + f.nombre}>
                  <td>{f.codigo}</td>
                  <td>{f.nombre}</td>
                  <td>{f.cantidad}</td>
                  <td>{formatCOP(f.ingresos)}</td>
                  <td>{totalIngresos ? ((f.ingresos / totalIngresos) * 100).toFixed(1) : "0.0"}%</td>
                </tr>
              ))}
            </tbody>
          </table>
          <div className="srtf-pagination">
            <button className="srtf-btn-secondary" disabled={page <= 1} onClick={() => setPage((p) => p - 1)}>Anterior</button>
            <span>Página {page} de {totalPages}</span>
            <button className="srtf-btn-secondary" disabled={page >= totalPages} onClick={() => setPage((p) => p + 1)}>Siguiente</button>
          </div>
        </>
      )}
    </div>
  );
}

function ReporteRentabilidad({ ventas, productos }) {
  const [search, setSearch] = useState("");
  const [page, setPage] = useState(1);
  const perPage = 50;

  const filas = useMemo(() => {
    const map = new Map();
    for (const v of ventas) {
      const factor = v.subtotal ? v.total / v.subtotal : 1; // reparte el descuento de la factura entre sus ítems
      for (const i of v.items) {
        const prod = productos.find((p) => p.id === i.productoId);
        const costoUnit = prod ? prod.costo : 0;
        const acc = map.get(i.productoId) || { nombre: i.nombre, codigo: i.codigo, cantidad: 0, ingresos: 0, costo: 0 };
        acc.cantidad += Number(i.cantidad);
        acc.ingresos += Number(i.cantidad) * Number(i.precio) * factor;
        acc.costo += Number(i.cantidad) * costoUnit;
        map.set(i.productoId, acc);
      }
    }
    return [...map.values()]
      .map((f) => ({ ...f, utilidad: f.ingresos - f.costo, margen: f.ingresos ? ((f.ingresos - f.costo) / f.ingresos) * 100 : 0 }))
      .sort((a, b) => b.utilidad - a.utilidad);
  }, [ventas, productos]);

  const filtradas = useMemo(
    () => filas.filter((f) => !search || f.nombre.toLowerCase().includes(search.toLowerCase()) || f.codigo.toLowerCase().includes(search.toLowerCase())),
    [filas, search]
  );
  const totalUtilidad = filas.reduce((s, f) => s + f.utilidad, 0);
  const totalPages = Math.max(1, Math.ceil(filtradas.length / perPage));
  const pageItems = filtradas.slice((page - 1) * perPage, page * perPage);

  return (
    <div className="srtf-card">
      <h3>Rentabilidad por ítem</h3>
      <p className="srtf-hint">
        Los ingresos ya incluyen el descuento aplicado en cada factura, repartido proporcionalmente entre sus productos. La utilidad se calcula con el costo <strong>actual</strong> registrado en Inventario para cada producto, no con el costo histórico exacto al momento de cada venta.
      </p>
      <input className="srtf-input" placeholder="Buscar producto…" value={search} onChange={(e) => { setSearch(e.target.value); setPage(1); }} />
      {filtradas.length === 0 && <p className="srtf-empty">No hay ventas en este rango de fechas.</p>}
      {filtradas.length > 0 && (
        <>
          <div className="srtf-summary-total"><span>Utilidad total del periodo</span><span>{formatCOP(totalUtilidad)}</span></div>
          <table className="srtf-table">
            <thead><tr><th>Código</th><th>Producto</th><th>Cant.</th><th>Ingresos</th><th>Costo est.</th><th>Utilidad</th><th>Margen</th></tr></thead>
            <tbody>
              {pageItems.map((f) => (
                <tr key={f.codigo + f.nombre} className={f.utilidad < 0 ? "srtf-row-warn" : ""}>
                  <td>{f.codigo}</td>
                  <td>{f.nombre}</td>
                  <td>{f.cantidad}</td>
                  <td>{formatCOP(f.ingresos)}</td>
                  <td>{formatCOP(f.costo)}</td>
                  <td className={f.utilidad < 0 ? "srtf-cell-warn" : "srtf-cell-ok"}>{formatCOP(f.utilidad)}</td>
                  <td>{f.margen.toFixed(1)}%</td>
                </tr>
              ))}
            </tbody>
          </table>
          <div className="srtf-pagination">
            <button className="srtf-btn-secondary" disabled={page <= 1} onClick={() => setPage((p) => p - 1)}>Anterior</button>
            <span>Página {page} de {totalPages}</span>
            <button className="srtf-btn-secondary" disabled={page >= totalPages} onClick={() => setPage((p) => p + 1)}>Siguiente</button>
          </div>
        </>
      )}
    </div>
  );
}

function ReporteRotacion({ ventas, productos, desde, hasta }) {
  const [search, setSearch] = useState("");
  const [page, setPage] = useState(1);
  const [orden, setOrden] = useState("clase"); // "clase" (impacto ABC) o "rotacion"
  const perPage = 50;
  const dias = diasEntre(desde, hasta);

  const filas = useMemo(() => {
    const vendidos = new Map();
    const ingresosPorProducto = new Map();
    for (const v of ventas) {
      const factor = v.subtotal ? v.total / v.subtotal : 1; // reparte el descuento de la factura entre sus ítems
      for (const i of v.items) {
        vendidos.set(i.productoId, (vendidos.get(i.productoId) || 0) + Number(i.cantidad));
        ingresosPorProducto.set(i.productoId, (ingresosPorProducto.get(i.productoId) || 0) + Number(i.cantidad) * Number(i.precio) * factor);
      }
    }
    const base = productos.map((p) => {
      const cantidadVendida = vendidos.get(p.id) || 0;
      const ingresos = ingresosPorProducto.get(p.id) || 0;
      const ventasPorDia = cantidadVendida / dias;
      const rotacion = p.stock > 0 ? cantidadVendida / p.stock : cantidadVendida > 0 ? -1 : 0; // -1 = "sin existencia, con ventas" (se muestra como —)
      const diasInventario = ventasPorDia > 0 ? p.stock / ventasPorDia : null;
      return { ...p, cantidadVendida, ingresos, rotacion, diasInventario };
    });

    // Clasificación ABC por impacto en ventas (método clásico de Pareto por ingresos):
    // se ordena de mayor a menor ingreso y se clasifica según el % acumulado de ventas que representa.
    const totalIngresos = base.reduce((s, f) => s + f.ingresos, 0);
    const ordenadoPorIngreso = [...base].sort((a, b) => b.ingresos - a.ingresos);
    let acumulado = 0;
    const clasificado = ordenadoPorIngreso.map((f) => {
      acumulado += f.ingresos;
      const pctAcumulado = totalIngresos ? (acumulado / totalIngresos) * 100 : 100;
      const clase = f.ingresos <= 0 ? "C" : pctAcumulado <= 80 ? "A" : pctAcumulado <= 95 ? "B" : "C";
      return { ...f, pctAcumulado, clase };
    });
    return clasificado;
  }, [ventas, productos, dias]);

  const resumenABC = useMemo(() => {
    const totalIngresos = filas.reduce((s, f) => s + f.ingresos, 0);
    const grupos = { A: { n: 0, ingresos: 0 }, B: { n: 0, ingresos: 0 }, C: { n: 0, ingresos: 0 } };
    for (const f of filas) { grupos[f.clase].n += 1; grupos[f.clase].ingresos += f.ingresos; }
    return { grupos, totalIngresos };
  }, [filas]);

  const filasOrdenadas = useMemo(() => {
    const arr = [...filas];
    if (orden === "rotacion") arr.sort((a, b) => b.rotacion - a.rotacion);
    else arr.sort((a, b) => b.ingresos - a.ingresos); // orden por impacto (clase A primero)
    return arr;
  }, [filas, orden]);

  const filtradas = useMemo(
    () => filasOrdenadas.filter((f) => !search || f.nombre.toLowerCase().includes(search.toLowerCase()) || f.codigo.toLowerCase().includes(search.toLowerCase())),
    [filasOrdenadas, search]
  );
  const sinMovimiento = useMemo(() => filas.filter((f) => f.cantidadVendida === 0), [filas]);
  const totalPages = Math.max(1, Math.ceil(filtradas.length / perPage));
  const pageItems = filtradas.slice((page - 1) * perPage, page * perPage);

  return (
    <div>
      <div className="srtf-grid-cards">
        <MetricCard label="Clase A" value={String(resumenABC.grupos.A.n)} hint={`${resumenABC.totalIngresos ? ((resumenABC.grupos.A.ingresos / resumenABC.totalIngresos) * 100).toFixed(1) : "0.0"}% de las ventas`} />
        <MetricCard label="Clase B" value={String(resumenABC.grupos.B.n)} hint={`${resumenABC.totalIngresos ? ((resumenABC.grupos.B.ingresos / resumenABC.totalIngresos) * 100).toFixed(1) : "0.0"}% de las ventas`} />
        <MetricCard label="Clase C" value={String(resumenABC.grupos.C.n)} hint={`${resumenABC.totalIngresos ? ((resumenABC.grupos.C.ingresos / resumenABC.totalIngresos) * 100).toFixed(1) : "0.0"}% de las ventas (o sin ventas)`} />
      </div>

      <div className="srtf-card">
        <h3>Rotación de inventario y clasificación ABC</h3>
        <p className="srtf-hint">
          Periodo de {dias} día(s). <strong>Clase A</strong>: productos que acumulan hasta el 80% de las ventas del periodo. <strong>Clase B</strong>: del 80% al 95%. <strong>Clase C</strong>: el 5% restante (o sin ventas) — método clásico de Pareto/ABC por impacto en ingresos.
          "Veces que rotó" = unidades vendidas ÷ existencia actual. "Días de inventario" = cuántos días duraría el stock actual al ritmo de venta de este periodo.
        </p>
        <div className="srtf-inline-form">
          <input className="srtf-input" placeholder="Buscar producto…" value={search} onChange={(e) => { setSearch(e.target.value); setPage(1); }} />
          <select className="srtf-input" value={orden} onChange={(e) => { setOrden(e.target.value); setPage(1); }} style={{ maxWidth: 220 }}>
            <option value="clase">Ordenar por impacto (A → C)</option>
            <option value="rotacion">Ordenar por veces que rotó</option>
          </select>
        </div>
        {filtradas.length === 0 && <p className="srtf-empty">No hay productos para mostrar.</p>}
        {filtradas.length > 0 && (
          <>
            <table className="srtf-table">
              <thead><tr><th>Clase</th><th>Código</th><th>Producto</th><th>Ingresos</th><th>Stock actual</th><th>Vendido en el periodo</th><th>Veces que rotó</th><th>Días de inventario</th></tr></thead>
              <tbody>
                {pageItems.map((f) => (
                  <tr key={f.id} className={f.cantidadVendida === 0 ? "srtf-row-warn" : ""}>
                    <td><span className={"srtf-badge " + (f.clase === "A" ? "ok" : f.clase === "B" ? "warn" : "off")}>{f.clase}</span></td>
                    <td>{f.codigo}</td>
                    <td>{f.nombre}</td>
                    <td>{formatCOP(f.ingresos)}</td>
                    <td>{f.stock} {f.unidad}</td>
                    <td>{f.cantidadVendida}</td>
                    <td>{f.rotacion < 0 ? "—" : f.rotacion.toFixed(2)}</td>
                    <td>{f.diasInventario == null ? <span className="srtf-badge off">Sin movimiento</span> : `${Math.round(f.diasInventario)} días`}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            <div className="srtf-pagination">
              <button className="srtf-btn-secondary" disabled={page <= 1} onClick={() => setPage((p) => p - 1)}>Anterior</button>
              <span>Página {page} de {totalPages}</span>
              <button className="srtf-btn-secondary" disabled={page >= totalPages} onClick={() => setPage((p) => p + 1)}>Siguiente</button>
            </div>
          </>
        )}
      </div>

      <div className="srtf-card">
        <h3>Productos sin movimiento en el periodo ({sinMovimiento.length})</h3>
        {sinMovimiento.length === 0 && <p className="srtf-empty">Todos los productos tuvieron ventas en este rango.</p>}
        {sinMovimiento.slice(0, 15).map((f) => (
          <div key={f.id} className="srtf-row">
            <div><div className="srtf-row-title">{f.nombre}</div><div className="srtf-row-sub">{f.codigo}</div></div>
            <div className="srtf-row-value">{f.stock} {f.unidad} en existencia</div>
          </div>
        ))}
        {sinMovimiento.length > 15 && <p className="srtf-empty">+{sinMovimiento.length - 15} productos más sin movimiento</p>}
      </div>
    </div>
  );
}

/* =========================== ANALÍTICA: PREDICCIÓN Y TENDENCIAS =========================== */
function ReportePrediccionDemanda({ ventas, productos }) {
  const [search, setSearch] = useState("");
  const [page, setPage] = useState(1);
  const perPage = 50;

  const datos = useMemo(() => {
    const desde90 = fechaHaceDias(90);
    const desde60 = fechaHaceDias(60);
    const desde30 = fechaHaceDias(30);

    const vendidos90 = new Map();
    const vendidosUlt30 = new Map();
    const vendidosPrev30 = new Map();

    for (const v of ventas) {
      if (v.fecha < desde90) continue;
      for (const i of v.items) {
        const cant = Number(i.cantidad);
        vendidos90.set(i.productoId, (vendidos90.get(i.productoId) || 0) + cant);
        if (v.fecha >= desde30) vendidosUlt30.set(i.productoId, (vendidosUlt30.get(i.productoId) || 0) + cant);
        else if (v.fecha >= desde60) vendidosPrev30.set(i.productoId, (vendidosPrev30.get(i.productoId) || 0) + cant);
      }
    }

    return productos.map((p) => {
      const total90 = vendidos90.get(p.id) || 0;
      const ult30 = vendidosUlt30.get(p.id) || 0;
      const prev30 = vendidosPrev30.get(p.id) || 0;
      const promedioDiario = total90 / 90;
      const tendenciaPct = prev30 > 0 ? ((ult30 - prev30) / prev30) * 100 : ult30 > 0 ? 100 : 0;
      const factor = Math.max(-0.3, Math.min(0.3, tendenciaPct / 100));
      const proyeccion30 = Math.round(ult30 > 0 ? ult30 * (1 + factor) : promedioDiario * 30);
      const diasHastaAgotar = promedioDiario > 0 ? p.stock / promedioDiario : null;
      const sugerido = Math.max(0, proyeccion30 - p.stock);
      return { ...p, total90, tendenciaPct, promedioDiario, proyeccion30, diasHastaAgotar, sugerido };
    });
  }, [ventas, productos]);

  const filtrados = useMemo(() => {
    const s = search.toLowerCase();
    return datos
      .filter((d) => d.total90 > 0)
      .filter((d) => !s || d.nombre.toLowerCase().includes(s) || d.codigo.toLowerCase().includes(s))
      .sort((a, b) => {
        const da = a.diasHastaAgotar == null ? Infinity : a.diasHastaAgotar;
        const db = b.diasHastaAgotar == null ? Infinity : b.diasHastaAgotar;
        return da - db;
      });
  }, [datos, search]);

  const totalPages = Math.max(1, Math.ceil(filtrados.length / perPage));
  const pageItems = filtrados.slice((page - 1) * perPage, page * perPage);
  const enRiesgo = useMemo(() => filtrados.filter((d) => d.diasHastaAgotar != null && d.diasHastaAgotar <= 15), [filtrados]);

  return (
    <div>
      <div className="srtf-card">
        <h3>Predicción de demanda (próximos 30 días)</h3>
        <p className="srtf-hint">
          Se calcula con el historial de ventas de cada producto en los últimos 90 días de tu propio negocio. La tendencia compara los últimos 30 días contra los 30 anteriores (se limita a ±30% para evitar proyecciones exageradas). Solo se listan productos con al menos una venta en ese periodo — sin historial no hay base para predecir.
        </p>
        <input className="srtf-input" placeholder="Buscar producto…" value={search} onChange={(e) => { setSearch(e.target.value); setPage(1); }} />
        {filtrados.length === 0 && <p className="srtf-empty">No hay suficiente historial de ventas todavía para calcular una predicción.</p>}
        {filtrados.length > 0 && (
          <>
            <table className="srtf-table">
              <thead><tr><th>Producto</th><th>Prom. diario</th><th>Tendencia</th><th>Proyección 30 días</th><th>Stock actual</th><th>Se agota en</th><th>Sugerido comprar</th></tr></thead>
              <tbody>
                {pageItems.map((d) => (
                  <tr key={d.id} className={d.diasHastaAgotar != null && d.diasHastaAgotar <= 15 ? "srtf-row-warn" : ""}>
                    <td>{d.nombre}<div className="srtf-row-sub">{d.codigo}</div></td>
                    <td>{d.promedioDiario.toFixed(2)} {d.unidad}/día</td>
                    <td className={d.tendenciaPct > 0 ? "srtf-cell-ok" : d.tendenciaPct < 0 ? "srtf-cell-warn" : ""}>
                      {d.tendenciaPct > 0 ? "▲" : d.tendenciaPct < 0 ? "▼" : "–"} {Math.abs(d.tendenciaPct).toFixed(0)}%
                    </td>
                    <td>{d.proyeccion30} {d.unidad}</td>
                    <td>{d.stock} {d.unidad}</td>
                    <td>{d.diasHastaAgotar == null ? "—" : `${Math.round(d.diasHastaAgotar)} días`}</td>
                    <td>{d.sugerido > 0 ? <strong>{d.sugerido} {d.unidad}</strong> : "—"}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            <div className="srtf-pagination">
              <button className="srtf-btn-secondary" disabled={page <= 1} onClick={() => setPage((p) => p - 1)}>Anterior</button>
              <span>Página {page} de {totalPages}</span>
              <button className="srtf-btn-secondary" disabled={page >= totalPages} onClick={() => setPage((p) => p + 1)}>Siguiente</button>
            </div>
          </>
        )}
      </div>

      <div className="srtf-card">
        <h3>Riesgo de quiebre de stock (se agota en 15 días o menos)</h3>
        {enRiesgo.length === 0 && <p className="srtf-empty">Ningún producto con historial de venta está en riesgo inminente.</p>}
        {enRiesgo.slice(0, 10).map((d) => (
          <div key={d.id} className="srtf-row">
            <div><div className="srtf-row-title">{d.nombre}</div><div className="srtf-row-sub">{d.codigo}</div></div>
            <div className="srtf-row-value warn">{Math.round(d.diasHastaAgotar)} días · comprar {d.sugerido} {d.unidad}</div>
          </div>
        ))}
        {enRiesgo.length > 10 && <p className="srtf-empty">+{enRiesgo.length - 10} producto(s) más en riesgo</p>}
      </div>
    </div>
  );
}

function ReporteTendencias({ ventas, productos }) {
  const meses = useMemo(() => {
    const map = new Map();
    for (const v of ventas) {
      const mes = v.fecha.slice(0, 7);
      map.set(mes, (map.get(mes) || 0) + v.total);
    }
    return [...map.entries()].sort((a, b) => (a[0] < b[0] ? -1 : 1)).slice(-6);
  }, [ventas]);
  const maxMes = Math.max(1, ...meses.map(([, v]) => v));

  const desde30 = fechaHaceDias(30);
  const desde60 = fechaHaceDias(60);

  const categorias = useMemo(() => {
    const catMap = new Map();
    for (const v of ventas) {
      if (v.fecha < desde60) continue;
      for (const i of v.items) {
        const prod = productos.find((p) => p.id === i.productoId);
        const cat = prod ? prod.categoria : "Sin categoría";
        const monto = Number(i.cantidad) * Number(i.precio);
        if (!catMap.has(cat)) catMap.set(cat, { ult30: 0, prev30: 0 });
        const entry = catMap.get(cat);
        if (v.fecha >= desde30) entry.ult30 += monto;
        else entry.prev30 += monto;
      }
    }
    return [...catMap.entries()]
      .map(([cat, d]) => ({ cat, ...d, cambio: d.prev30 > 0 ? ((d.ult30 - d.prev30) / d.prev30) * 100 : d.ult30 > 0 ? 100 : 0 }))
      .sort((a, b) => b.ult30 - a.ult30);
  }, [ventas, productos, desde30, desde60]);

  const productosTendencia = useMemo(() => {
    const ult = new Map(), prev = new Map();
    for (const v of ventas) {
      if (v.fecha < desde60) continue;
      for (const i of v.items) {
        const cant = Number(i.cantidad);
        if (v.fecha >= desde30) ult.set(i.productoId, (ult.get(i.productoId) || 0) + cant);
        else prev.set(i.productoId, (prev.get(i.productoId) || 0) + cant);
      }
    }
    const ids = new Set([...ult.keys(), ...prev.keys()]);
    return [...ids]
      .map((id) => {
        const prod = productos.find((p) => p.id === id);
        const u = ult.get(id) || 0;
        const p = prev.get(id) || 0;
        const cambio = p > 0 ? ((u - p) / p) * 100 : u > 0 ? 100 : 0;
        return { id, nombre: prod ? prod.nombre : "(producto eliminado)", codigo: prod ? prod.codigo : "", ult: u, prev: p, cambio };
      })
      .filter((x) => x.ult >= 3 || x.prev >= 3); // evita ruido de 1-2 unidades sueltas
  }, [ventas, productos, desde30, desde60]);

  const enCrecimiento = [...productosTendencia].sort((a, b) => b.cambio - a.cambio).slice(0, 6);
  const enDeclive = [...productosTendencia].sort((a, b) => a.cambio - b.cambio).slice(0, 6);

  return (
    <div>
      <div className="srtf-card">
        <h3>Ventas por mes (últimos {meses.length} mes(es) con datos)</h3>
        <p className="srtf-hint">
          Esta sección muestra tendencias de <strong>tu propio negocio</strong>, calculadas con tu historial de ventas. El sistema no tiene acceso a datos externos del mercado (precios de competencia, indicadores del sector, etc.), así que no puede mostrar tendencias del mercado en general — solo las de tu empresa.
        </p>
        {meses.length === 0 && <p className="srtf-empty">Aún no hay ventas registradas.</p>}
        {meses.map(([mes, total]) => (
          <div key={mes} className="srtf-trendbar-row">
            <div className="srtf-trendbar-label">{mes}</div>
            <div className="srtf-trendbar-track"><div className="srtf-trendbar-fill" style={{ width: `${(total / maxMes) * 100}%` }}></div></div>
            <div className="srtf-trendbar-value">{formatCOP(total)}</div>
          </div>
        ))}
      </div>

      <div className="srtf-card">
        <h3>Tendencia por categoría (últimos 30 días vs. 30 días anteriores)</h3>
        {categorias.length === 0 && <p className="srtf-empty">No hay suficientes ventas en los últimos 60 días para calcular tendencias.</p>}
        {categorias.length > 0 && (
          <table className="srtf-table">
            <thead><tr><th>Categoría</th><th>Últimos 30 días</th><th>30 días anteriores</th><th>Cambio</th></tr></thead>
            <tbody>
              {categorias.map((c) => (
                <tr key={c.cat}>
                  <td>{c.cat}</td>
                  <td>{formatCOP(c.ult30)}</td>
                  <td>{formatCOP(c.prev30)}</td>
                  <td className={c.cambio > 0 ? "srtf-cell-ok" : c.cambio < 0 ? "srtf-cell-warn" : ""}>
                    {c.cambio > 0 ? "▲" : c.cambio < 0 ? "▼" : "–"} {Math.abs(c.cambio).toFixed(0)}%
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>

      <div className="srtf-twocol">
        <div className="srtf-card">
          <h3>Productos en crecimiento</h3>
          {enCrecimiento.length === 0 && <p className="srtf-empty">Sin datos suficientes en los últimos 60 días.</p>}
          {enCrecimiento.map((p) => (
            <div key={p.id} className="srtf-row">
              <div><div className="srtf-row-title">{p.nombre}</div><div className="srtf-row-sub">{p.codigo}</div></div>
              <div className="srtf-row-value ok">▲ {p.cambio.toFixed(0)}%</div>
            </div>
          ))}
        </div>
        <div className="srtf-card">
          <h3>Productos en declive</h3>
          {enDeclive.length === 0 && <p className="srtf-empty">Sin datos suficientes en los últimos 60 días.</p>}
          {enDeclive.map((p) => (
            <div key={p.id} className="srtf-row">
              <div><div className="srtf-row-title">{p.nombre}</div><div className="srtf-row-sub">{p.codigo}</div></div>
              <div className="srtf-row-value warn">▼ {Math.abs(p.cambio).toFixed(0)}%</div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

/* =========================== ESTILOS =========================== */
const styles = {
  app: { display: "flex", minHeight: "100vh", background: "#EEF1F2", fontFamily: "-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif" },
  loadingWrap: { display: "flex", alignItems: "center", justifyContent: "center", minHeight: "60vh", background: "#EEF1F2" },
  loadingBox: { color: "#55636B", fontSize: 14 },
};

const css = `
* { box-sizing: border-box; }
.srtf-navtoggle { display:none; }
.srtf-sidebar {
  width: 232px; flex-shrink: 0; background: #0B1F3A; color: #E7ECEF;
  display: flex; flex-direction: column; padding: 20px 14px; min-height: 100vh;
}
.srtf-brand { display:flex; align-items:center; gap:10px; margin-bottom:22px; padding: 0 6px; }
.srtf-brand-mark { width:34px; height:34px; border-radius:8px; background:#2563EB; color:#FFFFFF; font-weight:700; display:flex; align-items:center; justify-content:center; font-size:16px; }
.srtf-brand-name { font-size:15px; font-weight:600; color:#fff; }
.srtf-brand-sub { font-size:11px; color:#8FA0AC; }
.srtf-navlist { display:flex; flex-direction:column; gap:2px; flex:1; }
.srtf-navitem { display:flex; align-items:center; gap:10px; text-align:left; background:transparent; border:none; color:#C3CDD3; padding:10px 10px; border-radius:6px; font-size:13.5px; cursor:pointer; }
.srtf-navitem:hover { background:#1F2E3B; }
.srtf-navitem.active { background:#2563EB; color:#FFFFFF; font-weight:600; }
.srtf-itemmodal { max-width:600px; display:flex; flex-direction:column; }
.srtf-itemlista { max-height:min(52vh, 420px); overflow-y:auto; border:1px solid #D8DEE2; border-radius:8px; margin-top:2px; }
.srtf-combo-info { padding:7px 12px; font-size:12px; color:#6B7A85; background:#F6F8F9; border-bottom:1px solid #E3E8EB; position:sticky; top:0; }
.srtf-combo-item { display:grid; grid-template-columns:96px 1fr auto; gap:10px; align-items:center; padding:9px 12px; cursor:pointer; border-bottom:1px solid #F0F3F5; font-size:13.5px; }
.srtf-combo-item.activo { background:#EAF1FE; }
.srtf-combo-cod { font-family:ui-monospace,Menlo,Consolas,monospace; font-size:12px; color:#2563EB; font-weight:600; overflow:hidden; text-overflow:ellipsis; }
.srtf-combo-nom { color:#182228; }
.srtf-combo-meta { font-size:12px; color:#5F717C; white-space:nowrap; }
.srtf-combo-libre { display:block; color:#2563EB; font-size:13px; }
.srtf-item { display:grid; grid-template-columns:1fr auto 28px; gap:12px; align-items:start; padding:14px 0; border-bottom:1px solid #EEF2F4; }
.srtf-item-nom { font-size:16px; font-weight:700; color:#2B3A4A; line-height:1.25; overflow-wrap:anywhere; }
.srtf-item-sub { font-size:13px; color:#9AA6B5; margin-top:4px; }
.srtf-item-val { text-align:right; white-space:nowrap; }
.srtf-item-tot { font-size:17px; font-weight:700; color:#0F1A24; }
.srtf-item-calc { font-size:13px; color:#9AA6B5; margin-top:4px; }
.srtf-item-menu { position:relative; }
.srtf-item-dots { background:none; border:none; font-size:22px; line-height:1; color:#8B98A8; cursor:pointer; padding:0 6px; }
.srtf-item-overlay { position:fixed; inset:0; z-index:40; }
.srtf-item-popup { position:absolute; right:0; top:28px; z-index:41; background:#fff; border:1px solid #D8DEE2; border-radius:8px; box-shadow:0 8px 22px rgba(11,31,58,0.18); min-width:140px; overflow:hidden; }
.srtf-item-popup button { display:block; width:100%; text-align:left; background:none; border:none; padding:10px 14px; font-size:14px; cursor:pointer; }
.srtf-item-popup button:hover { background:#F3F6FA; }
.srtf-sem { display:inline-flex; align-items:center; gap:8px; }
.srtf-luces { display:inline-flex; gap:4px; background:#2B3A4A; padding:4px 6px; border-radius:10px; }
.srtf-luz { width:11px; height:11px; border-radius:50%; background:#55637A; display:inline-block; }
.srtf-luz.r.on { background:#FF4B3E; box-shadow:0 0 6px #FF4B3E; }
.srtf-luz.a.on { background:#FFC21A; box-shadow:0 0 6px #FFC21A; }
.srtf-luz.v.on { background:#2BD36B; box-shadow:0 0 6px #2BD36B; }
.srtf-progreso { height:8px; background:#E3E8EB; border-radius:6px; margin-top:12px; overflow:hidden; }
.srtf-progreso > div { height:100%; background:#2563EB; transition:width .25s; }
.srtf-pick { padding:12px 12px 12px 14px; margin-bottom:10px; background:#FAFBFC; border-radius:8px; }
.srtf-addbtn { display:block; width:100%; margin-top:14px; padding:20px 12px; border:none; border-radius:16px; background:#F0F4F9; color:#2563EB; font-size:17px; font-weight:700; cursor:pointer; }
.srtf-addbtn:hover { background:#E6EDF7; }
@media (max-width: 820px) {
  .srtf-combo-item { grid-template-columns:1fr auto; }
  .srtf-combo-cod { grid-column:1 / 3; }
  .srtf-itemmodal .srtf-formgrid { grid-template-columns:1fr 1fr; }
}
.srtf-navparent { width:100%; }
.srtf-navsub { width:100%; padding-left:30px; font-size:13px; }
.srtf-navparent.hover { background:#1F2E3B; }
.srtf-navparent.active.hover { background:#2563EB; }
.srtf-flyout { position:fixed; z-index:60; min-width:236px; background:#0B1F3A; border:1px solid #2C3E4D; border-radius:0 10px 10px 0; padding:8px; box-shadow:6px 6px 22px rgba(0,0,0,0.28); display:flex; flex-direction:column; gap:2px; }
.srtf-flyout-title { font-size:11px; color:#8FA0AC; font-weight:600; padding:4px 10px 6px; text-transform:uppercase; letter-spacing:.4px; }
.srtf-flyout .srtf-navitem { width:100%; }
.srtf-navgroup { font-size:11px; color:#5F717C; font-weight:600; padding:14px 10px 4px; }
.srtf-grid-2 { display:grid; grid-template-columns:repeat(auto-fit,minmax(320px,1fr)); gap:14px; }
.srtf-hallazgo { display:flex; gap:14px; align-items:flex-start; padding:12px 12px; border-left:4px solid #8894A0; border-bottom:1px solid #EEF1F2; }
.srtf-hallazgo.alerta { border-left-color:#C0432F; }
.srtf-hallazgo.oportunidad { border-left-color:#2F8F6B; }
.srtf-navicon { width:18px; text-align:center; font-size:13px; }
.srtf-navfoot { font-size:11px; color:#5F717C; padding: 10px 6px 0; line-height:1.5; }
.srtf-syncbtn { background:#1F2E3B; color:#C3CDD3; border:1px solid #2C3E4D; border-radius:6px; padding:8px 10px; font-size:12px; cursor:pointer; margin-top:8px; }
.srtf-syncbtn:hover { background:#243545; }
.srtf-syncbtn:disabled { opacity:0.6; cursor:default; }
.srtf-main { flex:1; padding: 24px 28px; min-width:0; }
.srtf-pageheader { display:flex; justify-content:space-between; align-items:flex-start; margin-bottom:18px; flex-wrap:wrap; gap:10px; }
.srtf-banner-error { display:flex; justify-content:space-between; align-items:center; gap:14px; background:#FCEBEB; border:1px solid #E8B4AC; color:#791F1F; padding:12px 16px; border-radius:8px; margin-bottom:16px; font-size:13px; flex-wrap:wrap; }
.srtf-banner-error .srtf-btn-secondary { background:#fff; flex-shrink:0; }
.srtf-pageheader h1 { font-size:20px; font-weight:700; color:#182228; margin:0 0 4px; }
.srtf-pageheader p { font-size:13px; color:#55636B; margin:0; }
.srtf-grid-cards { display:grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap:14px; margin-bottom:18px; }
.srtf-metric { background:#fff; border:1px solid #D8DEE2; border-radius:8px; padding:14px 16px; }
.srtf-metric-label { font-size:12px; color:#55636B; margin-bottom:6px; }
.srtf-metric-value { font-size:21px; font-weight:700; color:#182228; font-variant-numeric: tabular-nums; }
.srtf-metric-value.warn { color:#C0432F; }
.srtf-metric-hint { font-size:11px; color:#8894A0; margin-top:4px; }
.srtf-twocol { display:grid; grid-template-columns: 1fr 1fr; gap:14px; margin-bottom:14px; }
.srtf-card { background:#fff; border:1px solid #D8DEE2; border-radius:8px; padding:16px 18px; margin-bottom:14px; }
.srtf-card h3 { font-size:14px; font-weight:600; color:#182228; margin:0 0 12px; }
.srtf-row { display:flex; justify-content:space-between; align-items:center; padding:8px 0; border-bottom:1px solid #EEF1F2; gap:10px; }
.srtf-row:last-child { border-bottom:none; }
.srtf-row-title { font-size:13px; font-weight:500; color:#182228; }
.srtf-row-sub { font-size:11.5px; color:#8894A0; }
.srtf-row-value { font-size:13px; font-weight:600; color:#182228; font-variant-numeric: tabular-nums; }
.srtf-row-value.warn { color:#C0432F; }
.srtf-row-value.ok { color:#2F8F6B; }
.srtf-empty { font-size:12.5px; color:#8894A0; padding:10px 0; }
.srtf-input { width:100%; padding:9px 10px; border:1px solid #D8DEE2; border-radius:6px; font-size:13.5px; background:#fff; color:#182228; margin-bottom:10px; }
.srtf-input:focus { outline:2px solid #2563EB; outline-offset:1px; }
.srtf-input-qty { width:64px; padding:6px 8px; border:1px solid #D8DEE2; border-radius:6px; font-size:13px; }
.srtf-label { font-size:11.5px; color:#55636B; font-weight:600; display:block; margin-bottom:4px; }
.srtf-inline-form { display:flex; gap:10px; flex-wrap:wrap; }
.srtf-inline-form .srtf-input { flex:1; min-width:180px; margin-bottom:0; }
.srtf-table { width:100%; border-collapse:collapse; margin-top:10px; font-size:13px; }
.srtf-table th { text-align:left; font-size:11px; text-transform:none; color:#8894A0; font-weight:600; padding:8px 8px; border-bottom:1px solid #D8DEE2; }
.srtf-table td { padding:9px 8px; border-bottom:1px solid #EEF1F2; color:#182228; vertical-align:middle; }
.srtf-row-warn td { background:#FCEBEB; }
.srtf-cell-warn { color:#C0432F; font-weight:700; }
.srtf-cell-ok { color:#2F8F6B; font-weight:700; }
.srtf-btn-primary { background:#2563EB; color:#FFFFFF; border:none; padding:10px 18px; border-radius:6px; font-size:13.5px; font-weight:600; cursor:pointer; }
.srtf-btn-primary:disabled { background:#C9D6EE; color:#7B8DB0; cursor:not-allowed; }
.srtf-btn-primary:hover { background:#1D4ED8; }
.srtf-btn-secondary { background:#fff; color:#182228; border:1px solid #D8DEE2; padding:10px 16px; border-radius:6px; font-size:13.5px; font-weight:500; cursor:pointer; }
.srtf-btn-secondary:disabled { opacity:0.5; cursor:not-allowed; }
.srtf-icon-btn { background:transparent; border:1px solid #D8DEE2; border-radius:6px; width:28px; height:28px; cursor:pointer; color:#55636B; }
.srtf-icon-btn:hover { background:#F7F8F9; }
.srtf-badge { font-size:11px; padding:3px 9px; border-radius:100px; font-weight:600; }
.srtf-badge.ok { background:#EAF3DE; color:#27500A; }
.srtf-badge.warn { background:#FAEEDA; color:#633806; }
.srtf-badge.off { background:#EEF1F2; color:#8894A0; }
.srtf-togglerow { display:flex; justify-content:space-between; align-items:center; gap:16px; }
.srtf-reportmodules { display:flex; flex-wrap:wrap; gap:8px; margin-bottom:14px; }
.srtf-reportmodule { background:#F7F8F9; border:1px solid #D8DEE2; color:#55636B; padding:8px 14px; border-radius:100px; font-size:12.5px; font-weight:600; cursor:pointer; }
.srtf-reportmodule.active { background:#0B1F3A; color:#fff; border-color:#0B1F3A; }
.srtf-reporttabs { display:flex; gap:6px; flex-wrap:wrap; margin-top:14px; border-top:1px solid #EEF1F2; padding-top:14px; }
.srtf-reporttab { background:#fff; border:1px solid #D8DEE2; color:#55636B; padding:8px 14px; border-radius:6px; font-size:12.5px; font-weight:500; cursor:pointer; }
.srtf-reporttab.active { background:#2563EB; color:#FFFFFF; border-color:#2563EB; font-weight:600; }
.srtf-trendbar-row { display:flex; align-items:center; gap:10px; padding:6px 0; }
.srtf-trendbar-label { width:64px; flex-shrink:0; font-size:12px; color:#55636B; font-weight:600; }
.srtf-trendbar-track { flex:1; background:#EEF1F2; border-radius:4px; height:16px; overflow:hidden; }
.srtf-trendbar-fill { background:#2563EB; height:100%; border-radius:4px; min-width:2px; }
.srtf-trendbar-value { width:110px; flex-shrink:0; text-align:right; font-size:12.5px; font-weight:600; color:#182228; font-variant-numeric: tabular-nums; }
.srtf-switch { position:relative; display:inline-block; width:44px; height:24px; flex-shrink:0; cursor:pointer; }
.srtf-switch input { opacity:0; width:0; height:0; }
.srtf-switch-track { position:absolute; inset:0; background:#D8DEE2; border-radius:100px; transition:background .15s; }
.srtf-switch-thumb { position:absolute; top:3px; left:3px; width:18px; height:18px; background:#fff; border-radius:50%; transition:left .15s; box-shadow:0 1px 2px rgba(0,0,0,0.2); }
.srtf-switch input:checked + .srtf-switch-track { background:#2563EB; }
.srtf-switch input:checked + .srtf-switch-track .srtf-switch-thumb { left:23px; }
.srtf-linklike { background:none; border:none; padding:0; color:#1D4ED8; text-decoration:underline; cursor:pointer; font-size:inherit; }
.srtf-login-wrap { display:flex; align-items:center; justify-content:center; min-height:100vh; width:100%; background:#EEF1F2; }
.srtf-login-card { background:#fff; border:1px solid #D8DEE2; border-radius:10px; padding:28px; width:100%; max-width:360px; }
.srtf-userbadge { display:flex; align-items:center; justify-content:space-between; gap:10px; padding:10px 8px; margin-top:6px; border-top:1px solid #2C3E4D; color:#E7ECEF; }
.srtf-userbadge .srtf-row-title { color:#fff; font-size:13px; }
.srtf-userbadge .srtf-row-sub { color:#8FA0AC; }
.srtf-permgrid { display:grid; grid-template-columns: 1fr 1fr; gap:8px 14px; margin-bottom:10px; }
.srtf-permitem { display:flex; align-items:center; gap:8px; font-size:13px; color:#182228; }
.srtf-pricingcard-grid { display:grid; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr)); gap:10px; margin-bottom:14px; }
.srtf-pricingcard-item { border:1px solid #D8DEE2; border-radius:8px; padding:10px 12px; display:flex; flex-direction:column; gap:4px; }
.srtf-pricingcard-item span { font-size:11px; color:#8894A0; }
.srtf-pricingcard-item strong { font-size:14px; color:#182228; font-variant-numeric: tabular-nums; }
.srtf-pricingcard-item.destacado { background:#EAF1FE; border-color:#2563EB; }
.srtf-pricingcard-item.destacado strong { color:#FFFFFF; }
.srtf-pricingcard-decision { display:flex; align-items:center; justify-content:space-between; background:#F7F8F9; border-radius:8px; padding:10px 14px; margin-bottom:10px; font-size:13px; font-weight:600; color:#182228; }
.srtf-suggest { border:1px solid #D8DEE2; border-radius:6px; margin: -4px 0 10px; max-height:360px; overflow-y:auto; }
.srtf-suggest-item { width:100%; display:flex; justify-content:space-between; align-items:center; background:#fff; border:none; border-bottom:1px solid #EEF1F2; padding:9px 12px; cursor:pointer; text-align:left; }
.srtf-suggest-item:last-child { border-bottom:none; }
.srtf-suggest-item:hover { background:#F7F8F9; }
.srtf-suggest-main { display:flex; align-items:center; gap:10px; }
.srtf-thumb { border-radius:6px; object-fit:cover; flex-shrink:0; background:#F0F2F3; }
.srtf-thumb-placeholder { display:flex; align-items:center; justify-content:center; color:#8894A0; font-weight:700; background:#EEF1F2; border:1px solid #D8DEE2; }
.srtf-imgpicker { display:flex; align-items:center; gap:14px; margin-bottom:12px; }
.srtf-imgpicker-controls { display:flex; flex-direction:column; gap:6px; }
.srtf-clienterow { display:flex; align-items:center; gap:10px; padding:8px 0; margin-bottom:8px; border-bottom:1px solid #EEF1F2; font-size:13.5px; }
.srtf-cliente-panel { border:1px solid #D8DEE2; border-radius:8px; padding:12px; margin-bottom:12px; background:#F7F8F9; }
.srtf-filelabel { display:inline-block; cursor:pointer; text-align:center; }
.srtf-pos-layout { display:grid; grid-template-columns: 1fr 300px; gap:14px; align-items:start; }
.srtf-pos-summary { position: sticky; top: 20px; }
.srtf-cobro-acciones { display:flex; flex-direction:column; gap:8px; margin-top:10px; }
.srtf-cobro-acciones .srtf-btn-secondary, .srtf-cobro-acciones .srtf-btn-primary { width:100%; }
.srtf-quickpay { display:flex; flex-wrap:wrap; gap:8px; margin-bottom:12px; }
.srtf-quickpay-btn { background:#F7F8F9; border:1px solid #D8DEE2; color:#182228; padding:9px 14px; border-radius:6px; font-size:13px; font-weight:600; cursor:pointer; }
.srtf-quickpay-btn.active { background:#2563EB; border-color:#2563EB; color:#FFFFFF; }
.srtf-summary-line { display:flex; justify-content:space-between; font-size:13px; color:#55636B; padding:4px 0; }
.srtf-summary-total { display:flex; justify-content:space-between; font-size:16px; font-weight:700; color:#182228; padding:10px 0; border-top:1px solid #D8DEE2; margin-top:6px; }
.srtf-estado-linea { display:flex; justify-content:space-between; font-size:13.5px; color:#182228; padding:5px 0; }
.srtf-estado-linea.sub { color:#55636B; padding-left:14px; font-size:13px; }
.srtf-estado-linea.total { font-weight:700; border-top:1px solid #EEF1F2; margin-top:4px; padding-top:7px; }
.srtf-estado-linea.final { font-weight:800; font-size:16px; border-top:2px solid #182228; margin-top:6px; padding-top:10px; }
.srtf-pagination { display:flex; justify-content:center; align-items:center; gap:14px; margin-top:14px; font-size:12.5px; color:#55636B; }
.srtf-modal-backdrop { position:fixed; inset:0; background:rgba(20,28,34,0.45); display:flex; align-items:center; justify-content:center; z-index:50; padding:16px; }
.srtf-modal { background:#fff; border-radius:10px; padding:22px; width:100%; max-width:420px; max-height:88vh; overflow:auto; }
.srtf-modal.wide { max-width:640px; }
.srtf-modal h3 { margin:0 0 14px; font-size:15px; color:#182228; }
.srtf-formgrid { display:grid; grid-template-columns: 1fr 1fr; gap:0 12px; }
.srtf-modal-actions { display:flex; justify-content:flex-end; gap:10px; margin-top:14px; }
.srtf-hint { font-size:11.5px; color:#8894A0; margin: -4px 0 10px; }
.srtf-toast { position:fixed; bottom:20px; left:50%; transform:translateX(-50%); background:#182228; color:#fff; padding:11px 18px; border-radius:8px; font-size:13px; z-index:100; }
.srtf-toast.error { background:#791F1F; }

.srtf-lastinvoice { display:flex; justify-content:space-between; align-items:center; gap:14px; background:#EAF1FE; border-color:#C9D6EE; }

.srtf-tirilla { background:#fff; width:302px; max-width:100%; margin:0 auto; padding:14px 12px; font-family: ui-monospace, "SFMono-Regular", Consolas, "Liberation Mono", Menlo, monospace; color:#182228; font-size:12px; line-height:1.5; }
.srtf-tirilla-empresa { text-align:center; font-size:15px; font-weight:800; text-transform:uppercase; letter-spacing:0.5px; }
.srtf-tirilla-sub { text-align:center; font-size:11px; color:#55636B; }
.srtf-tirilla-divider { border-top:1px dashed #A9B3B9; margin:8px 0; }
.srtf-tirilla-titulo { text-align:center; font-weight:700; font-size:12px; letter-spacing:1px; margin-bottom:4px; }
.srtf-tirilla-row { display:flex; justify-content:space-between; gap:8px; }
.srtf-tirilla-item { margin-bottom:4px; }
.srtf-tirilla-item-nombre { font-weight:600; }
.srtf-tirilla-total { font-weight:800; font-size:14px; margin-top:2px; }
.srtf-tirilla-pie { text-align:center; font-style:italic; margin-top:4px; }
.srtf-tirilla-legal { text-align:center; font-size:9.5px; color:#8894A0; margin-top:8px; }

@media print {
  body * { visibility: hidden; }
  #srtf-print-area, #srtf-print-area * { visibility: visible; }
  #srtf-print-area { position:absolute; top:0; left:0; width:80mm; padding:0; }
  .srtf-tirilla { width:100%; }
  .srtf-modal-backdrop { position:static; background:none; }
  .srtf-modal { box-shadow:none; max-width:100%; padding:0; }
  @page { size: 80mm auto; margin: 4mm; }
}

@media (max-width: 820px) {
  .srtf-navtoggle { display:block; width:100%; text-align:left; background:#0B1F3A; color:#fff; border:none; padding:14px 18px; font-size:14px; font-weight:600; position:sticky; top:0; z-index:30; padding-top:max(14px, env(safe-area-inset-top)); }
  .srtf-sidebar { position:fixed; left:-260px; top:0; bottom:0; z-index:40; transition:left .18s ease; box-shadow:2px 0 12px rgba(0,0,0,0.25); }
  .srtf-sidebar.open { left:0; }
  .srtf-app { flex-direction:column; }
  .srtf-main { padding:16px; }
  .srtf-twocol { grid-template-columns: 1fr; }
  .srtf-pos-layout { grid-template-columns: 1fr; }
  .srtf-pos-summary { position:static; }
  .srtf-formgrid { grid-template-columns: 1fr; }
}
`;
