import React, { useEffect, useMemo, useRef, useState, useDeferredValue } from "react";

// Pantalla del VENDEDOR: ve el catálogo sin costos, arma pedidos y los envía. No ve ventas, costos, cartera ni nada del negocio.
// Solo puede leer "srtf-catalogo" y "srtf-pedidos-estado", y escribir en su propia llave de pedidos (lo impone la base de datos).

const KEY_CATALOGO = "srtf-catalogo";
const KEY_ESTADO = "srtf-pedidos-estado";
const keyReporte = (uid) => "srtf-reporte-" + uid;
const uid = () => (window.crypto && crypto.randomUUID ? crypto.randomUUID() : "id-" + Date.now() + "-" + Math.random().toString(36).slice(2, 9));
const moneda = (v) => "$" + (Number(v) || 0).toLocaleString("es-CO", { maximumFractionDigits: 2 });
const norm = (t) => String(t || "").toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "");

async function leerJson(key, fallback) {
  const r = await window.storage.get(key);
  if (r && r.value != null) { try { return JSON.parse(r.value); } catch (e) { return fallback; } }
  return fallback;
}

function SelectorProducto({ indice, enPedido, precioDe, onElegir, onCerrar }) {
  const [texto, setTexto] = useState("");
  const [activo, setActivo] = useState(0);
  const [limite, setLimite] = useState(50);
  const [elegido, setElegido] = useState(null);
  const [cant, setCant] = useState("1");
  const q = useDeferredValue(texto);
  const res = useMemo(() => {
    const tok = norm(q).split(/\s+/).filter(Boolean);
    if (!tok.length) return indice;
    return indice.filter((e) => tok.every((t) => e.s.includes(t)));
  }, [q, indice]);
  function elegir(p) { const ya = enPedido.find((i) => i.productoId === p.id); setElegido(p); setCant(ya ? String(ya.cantidad) : "1"); }
  function confirmar(seguir) { const n = Number(cant); if (!(n > 0)) return; onElegir(elegido, n, seguir); if (seguir) { setElegido(null); setTexto(""); setActivo(0); } }
  function tecla(e) {
    if (e.key === "ArrowDown") { e.preventDefault(); setActivo((a) => Math.min(a + 1, Math.min(res.length, limite) - 1)); }
    else if (e.key === "ArrowUp") { e.preventDefault(); setActivo((a) => Math.max(a - 1, 0)); }
    else if (e.key === "Enter") { e.preventDefault(); if (res[activo]) elegir(res[activo].p); }
    else if (e.key === "Escape") onCerrar();
  }
  return (
    <div className="v-back" onMouseDown={(e) => { if (e.target === e.currentTarget) onCerrar(); }}>
      <div className="v-modal">
        {!elegido ? (
          <>
            <h3>Agregar producto</h3>
            <input autoFocus className="v-in" placeholder="Nombre o código…" value={texto} onChange={(e) => { setTexto(e.target.value); setActivo(0); setLimite(50); }} onKeyDown={tecla} autoComplete="off" />
            <div className="v-lista" onScroll={(e) => { const el = e.currentTarget; if (el.scrollTop + el.clientHeight >= el.scrollHeight - 60 && limite < res.length) setLimite((l) => l + 50); }}>
              <div className="v-info">{res.length.toLocaleString("es-CO")} producto(s)</div>
              {res.slice(0, limite).map((e, i) => (
                <div key={e.p.id} className={"v-fila" + (i === activo ? " act" : "")} onMouseDown={(ev) => { ev.preventDefault(); elegir(e.p); }}>
                  <span className="v-cod">{e.p.codigo || "—"}</span>
                  <span className="v-nom">{e.p.nombre}</span>
                  <span className="v-meta"><span style={{ color: e.p.stock <= 0 ? "#B3261E" : "#5F717C" }}>{e.p.stock <= 0 ? "Sin stock" : "Stock " + e.p.stock}</span> · {moneda(precioDe(e.p))}</span>
                </div>
              ))}
              {res.length === 0 && <div className="v-info">No hay productos con esa búsqueda.</div>}
            </div>
            <div className="v-acc"><button className="v-sec" onClick={onCerrar}>Cancelar</button></div>
          </>
        ) : (
          <>
            <h3>{elegido.nombre}</h3>
            <div className="v-sub">{elegido.codigo} · {moneda(precioDe(elegido))} / {elegido.unidad || "und"}{elegido.stock <= 0 ? " · sin stock" : " · stock " + elegido.stock}</div>
            <label className="v-lab">Cantidad</label>
            <input autoFocus className="v-in" type="number" min="0" step="any" value={cant} onFocus={(e) => e.target.select()} onChange={(e) => setCant(e.target.value)} onKeyDown={(e) => { if (e.key === "Enter") confirmar(false); }} />
            <div className="v-tot">Subtotal: <strong>{moneda(Math.round(Number(cant) * precioDe(elegido)))}</strong> <span className="v-sub">(antes de IVA)</span></div>
            <div className="v-acc">
              <button className="v-sec" onClick={() => setElegido(null)}>← Cambiar</button>
              <button className="v-sec" disabled={!(Number(cant) > 0)} onClick={() => confirmar(true)}>Agregar y seguir</button>
              <button className="v-pri" disabled={!(Number(cant) > 0)} onClick={() => confirmar(false)}>Agregar</button>
            </div>
          </>
        )}
      </div>
    </div>
  );
}


const hoyLocal = () => new Date(Date.now() - new Date().getTimezoneOffset() * 60000).toISOString().slice(0, 10);
const MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];

function MiReporte({ rep, mis, estados }) {
  const [abierto, setAbierto] = useState(null);
  if (!rep) return <div className="v-card">Todavía no hay datos de ventas. Se publican cuando el administrador abre Salue; toca ↻ en unos minutos.</div>;
  const hoy = hoyLocal();
  const ym = hoy.slice(0, 7);
  const [Y, M, D] = hoy.split("-").map(Number);
  const diasMes = new Date(Y, M, 0).getDate();
  const dias = rep.dias || {};
  const sumaMes = (pref) => Object.entries(dias).reduce((s, [f, d]) => (f.startsWith(pref) ? s + d.t : s), 0);
  const vendidoMes = sumaMes(ym);
  const hoyT = (dias[hoy] || { t: 0 }).t, hoyN = (dias[hoy] || { n: 0 }).n;
  const meta = Number(rep.meta) || 0;
  const pct = meta ? Math.round((vendidoMes / meta) * 100) : null;
  const faltan = Math.max(0, meta - vendidoMes);
  const diasRest = Math.max(0, diasMes - D);
  const proyeccion = D ? Math.round((vendidoMes / D) * diasMes) : 0;
  const porDia = Array.from({ length: diasMes }, (_, i) => { const f = ym + "-" + String(i + 1).padStart(2, "0"); return { d: i + 1, t: (dias[f] || { t: 0 }).t }; });
  const maxDia = Math.max(1, ...porDia.map((x) => x.t));
  const meses = Array.from({ length: 6 }, (_, k) => { const dt = new Date(Y, M - 1 - (5 - k), 1); const p = dt.getFullYear() + "-" + String(dt.getMonth() + 1).padStart(2, "0"); return { p, nom: MESES[dt.getMonth()] + " " + String(dt.getFullYear()).slice(2), t: sumaMes(p) }; });
  const maxMes = Math.max(1, ...meses.map((x) => x.t));
  const enProceso = mis.filter((p) => { const e = (estados[p.id] && estados[p.id].estado) || "pendiente"; return e !== "facturado" && e !== "rechazado"; })
    .reduce((s, p) => s + (p.items || []).reduce((a, i) => a + Math.round(i.cantidad * i.precio), 0), 0);
  const colorMeta = pct == null ? "#2563EB" : pct >= 100 ? "#1B9E4B" : pct >= 70 ? "#2563EB" : pct >= 40 ? "#E8A200" : "#D93025";
  return (
    <>
      <div className="v-card">
        <h3>Meta de {MESES[M - 1]} {Y}</h3>
        {meta > 0 ? (
          <>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline" }}>
              <div style={{ fontSize: 26, fontWeight: 800, color: colorMeta }}>{pct}%</div>
              <div className="v-sub">{moneda(vendidoMes)} de {moneda(meta)}</div>
            </div>
            <div className="v-barra"><div style={{ width: Math.min(100, pct) + "%", background: colorMeta }} /></div>
            <div className="v-kpis">
              <div><span>Te faltan</span><strong>{moneda(faltan)}</strong></div>
              <div><span>Días restantes</span><strong>{diasRest}</strong></div>
              <div><span>Necesitas por día</span><strong>{diasRest && faltan ? moneda(Math.ceil(faltan / diasRest)) : "—"}</strong></div>
              <div><span>Al ritmo actual cerrarías en</span><strong style={{ color: proyeccion >= meta ? "#1B9E4B" : "#B26B00" }}>{moneda(proyeccion)}</strong></div>
            </div>
          </>
        ) : (
          <div className="v-sub">El administrador aún no ha definido tu meta mensual. Este mes llevas <strong>{moneda(vendidoMes)}</strong>.</div>
        )}
      </div>

      <div className="v-card">
        <h3>Hoy</h3>
        <div className="v-kpis">
          <div><span>Ventas de hoy</span><strong>{moneda(hoyT)}</strong></div>
          <div><span>Facturas hoy</span><strong>{hoyN}</strong></div>
          <div><span>Este mes</span><strong>{moneda(vendidoMes)}</strong></div>
          <div><span>Pedidos en proceso</span><strong>{moneda(enProceso)}</strong></div>
        </div>
        <div className="v-sub" style={{ marginTop: 6 }}>Las ventas cuentan cuando el pedido ya fue facturado (antes de IVA). “En proceso” son pedidos tuyos aún sin facturar.</div>
      </div>

      <div className="v-card">
        <h3>Ventas diarias del mes</h3>
        <div className="v-dias">{porDia.map((x) => <div key={x.d} className="v-dia" title={x.d + ": " + moneda(x.t)}><div style={{ height: Math.max(2, (x.t / maxDia) * 100) + "%", background: x.d === D ? "#2563EB" : "#9DB8EA" }} /></div>)}</div>
        <div className="v-sub" style={{ display: "flex", justifyContent: "space-between" }}><span>1</span><span>{Math.round(diasMes / 2)}</span><span>{diasMes}</span></div>
      </div>

      <div className="v-card">
        <h3>Ventas mensuales</h3>
        {meses.map((m) => (
          <div key={m.p} className="v-mes"><span>{m.nom}</span><div className="v-barra" style={{ margin: 0 }}><div style={{ width: (m.t / maxMes) * 100 + "%", background: m.p === ym ? "#2563EB" : "#9DB8EA" }} /></div><strong>{moneda(m.t)}</strong></div>
        ))}
      </div>

      <div className="v-card">
        <h3>Mis clientes: qué compra cada uno</h3>
        {(rep.clientes || []).length === 0 && <div className="v-sub">Aún no hay facturas de tus pedidos.</div>}
        {(rep.clientes || []).map((c, i) => (
          <div key={i} className="v-ped" onClick={() => setAbierto(abierto === i ? null : i)}>
            <div style={{ display: "flex", justifyContent: "space-between", gap: 8 }}>
              <div><strong>{c.nombre}</strong><div className="v-sub">{c.n} factura(s) · última compra {c.ultima}</div></div>
              <div className="v-itot">{moneda(c.total)}</div>
            </div>
            {abierto === i && (
              <div className="v-det">
                <div className="v-sub" style={{ marginBottom: 4 }}>Productos que más compra (últimos 12 meses):</div>
                {c.productos.map((p, k) => <div key={k} style={{ display: "flex", justifyContent: "space-between", gap: 8 }}><span>{k + 1}. {p.nombre} <span className="v-sub">× {p.cant}</span></span><strong>{moneda(p.monto)}</strong></div>)}
              </div>
            )}
          </div>
        ))}
      </div>
    </>
  );
}

export default function VendedorApp({ usuarioId, nombre, correo, cerrarSesion }) {
  const KEY_MIS = "srtf-pedidos-" + usuarioId;
  const [vista, setVista] = useState("nuevo");
  const [cat, setCat] = useState(null);
  const [error, setError] = useState("");
  const [mis, setMis] = useState([]);
  const [estados, setEstados] = useState({});
  const [cliente, setCliente] = useState(null);      // { id, nombre } existente
  const [nuevoCli, setNuevoCli] = useState(null);    // { nombre, nit, telefono, direccion }
  const [busCli, setBusCli] = useState("");
  const [items, setItems] = useState([]);
  const [notas, setNotas] = useState("");
  const [modal, setModal] = useState(false);
  const [enviando, setEnviando] = useState(false);
  const [aviso, setAviso] = useState("");
  const [abierto, setAbierto] = useState(null);
  const [rep, setRep] = useState(null);

  async function cargar() {
    setError("");
    try {
      const [c, m, e, r] = await Promise.all([leerJson(KEY_CATALOGO, null), leerJson(KEY_MIS, []), leerJson(KEY_ESTADO, {}), leerJson(keyReporte(usuarioId), null)]);
      setRep(r);
      setCat(c || { productos: [], clientes: [], vacio: true }); setMis(Array.isArray(m) ? m : []); setEstados(e || {});
    } catch (e) { setError(String((e && e.message) || e)); }
  }
  useEffect(() => { cargar(); }, []);

  const indice = useMemo(() => ((cat && cat.productos) || []).map((p) => ({ p, s: norm((p.codigo || "") + " " + (p.nombre || "") + " " + (p.categoria || "")) })).sort((a, b) => (norm(a.p.nombre) < norm(b.p.nombre) ? -1 : 1)), [cat]);
  const sugeridos = useMemo(() => {
    const s = norm(busCli).trim(); if (!s || !cat) return [];
    return (cat.clientes || []).filter((c) => norm(c.nombre).includes(s) || norm(c.nit).includes(s)).slice(0, 6);
  }, [busCli, cat]);
  // Precio según la lista del cliente elegido (si el producto no tiene precio en esa lista, se usa el precio base).
  const precioDe = (p) => { const l = cliente && cliente.listaId; const v = l && p.pl ? Number(p.pl[l]) : 0; return v > 0 ? v : p.precio; };
  const listaNombre = (id) => { const l = ((cat && cat.listas) || []).find((x) => x.id === id); return l ? l.nombre : "Precio base"; };
  const condiciones = (c) => (c.formaPago === "credito" ? "Crédito " + (c.plazoDias || 30) + " días" : "Contado") + " · " + (c.listaId ? listaNombre(c.listaId) : "Precio base");
  useEffect(() => {
    if (!cat) return;
    setItems((its) => its.map((i) => { const p = (cat.productos || []).find((x) => x.id === i.productoId); return p ? { ...i, precio: precioDe(p) } : i; }));
  }, [cliente && cliente.id]);
  const total = items.reduce((s, i) => s + Math.round(Number(i.cantidad) * Number(i.precio)), 0);

  function agregar(p, cantidad, seguir) {
    setItems((its) => {
      const ya = its.find((i) => i.productoId === p.id);
      if (ya) return its.map((i) => (i.productoId === p.id ? { ...i, cantidad } : i));
      return [...its, { productoId: p.id, nombre: p.nombre, codigo: p.codigo || "", unidad: p.unidad || "", cantidad, precio: precioDe(p) }];
    });
    if (!seguir) setModal(false);
  }

  async function enviar() {
    setAviso("");
    if (!cliente && !(nuevoCli && nuevoCli.nombre.trim())) { setAviso("Elige el cliente o crea uno nuevo."); return; }
    if (items.length === 0) { setAviso("Agrega al menos un producto."); return; }
    setEnviando(true);
    try {
      const ahora = new Date();
      const pedido = {
        id: uid(), numero: "PV-" + ahora.toISOString().slice(2, 10).replace(/-/g, "") + "-" + Math.random().toString(36).slice(2, 5).toUpperCase(),
        fecha: ahora.toISOString().slice(0, 10), hora: ahora.toTimeString().slice(0, 5),
        vendedorId: usuarioId, vendedorNombre: nombre || correo || "",
        clienteId: cliente ? cliente.id : null, clienteNombre: cliente ? cliente.nombre : nuevoCli.nombre.trim(),
        clienteNuevo: !cliente && nuevoCli ? { nombre: nuevoCli.nombre.trim(), nit: nuevoCli.nit.trim(), telefono: nuevoCli.telefono.trim(), direccion: nuevoCli.direccion.trim() } : null,
        items: items.map(({ productoId, nombre, codigo, unidad, cantidad, precio }) => ({ productoId, nombre, codigo, unidad, cantidad: Number(cantidad), precio })),
        notas: notas.trim(),
        formaPago: cliente ? cliente.formaPago || "contado" : "contado", plazoDias: cliente ? cliente.plazoDias || null : null, listaId: cliente ? cliente.listaId || "" : "",
      };
      const actuales = await leerJson(KEY_MIS, []);
      const nueva = [...(Array.isArray(actuales) ? actuales : []), pedido];
      await window.storage.set(KEY_MIS, JSON.stringify(nueva));
      setMis(nueva);
      setItems([]); setCliente(null); setNuevoCli(null); setBusCli(""); setNotas("");
      setAviso("✔ Pedido " + pedido.numero + " enviado.");
      setVista("mis");
    } catch (e) { setAviso("No se pudo enviar: " + String((e && e.message) || e) + ". Revisa la conexión y vuelve a intentar."); }
    setEnviando(false);
  }

  const estadoDe = (p) => (estados[p.id] && estados[p.id].estado) || "pendiente";
  const ETQ = { pendiente: "Pendiente", porSeparar: "En bodega · por separar", enSeparacion: "En bodega · separando", despachado: "Despachado", facturado: "Facturado", rechazado: "Rechazado" };

  return (
    <div className="v-app">
      <style>{CSS}</style>
      <header className="v-head">
        <div><strong>Salue</strong><span className="v-sub" style={{ color: "#BFD3FF", marginLeft: 8 }}>{nombre || correo}</span></div>
        <div style={{ display: "flex", gap: 8 }}>
          <button className="v-hbtn" onClick={cargar}>↻</button>
          <button className="v-hbtn" onClick={cerrarSesion}>Salir</button>
        </div>
      </header>
      <nav className="v-tabs">
        <button className={vista === "nuevo" ? "on" : ""} onClick={() => setVista("nuevo")}>Nuevo pedido</button>
        <button className={vista === "mis" ? "on" : ""} onClick={() => setVista("mis")}>Mis pedidos ({mis.length})</button>
        <button className={vista === "rep" ? "on" : ""} onClick={() => setVista("rep")}>Mi reporte</button>
      </nav>
      <main className="v-main">
        {error && <div className="v-err">No se pudo cargar: {error}</div>}
        {!cat && !error && <div className="v-card">Cargando catálogo…</div>}
        {cat && cat.vacio && <div className="v-err">El administrador aún no ha publicado el catálogo. Pídele que abra Salue y espere unos segundos.</div>}
        {aviso && <div className={aviso.startsWith("✔") ? "v-ok" : "v-err"}>{aviso}</div>}

        {cat && vista === "nuevo" && (
          <>
            <div className="v-card">
              <h3>Cliente</h3>
              {cliente ? (
                <div><strong>{cliente.nombre}</strong> <button className="v-link" onClick={() => setCliente(null)}>Cambiar</button><div className="v-sub">{condiciones(cliente)}</div></div>
              ) : nuevoCli ? (
                <div className="v-grid">
                  <input className="v-in" placeholder="Nombre o razón social *" value={nuevoCli.nombre} onChange={(e) => setNuevoCli({ ...nuevoCli, nombre: e.target.value })} />
                  <input className="v-in" placeholder="NIT / documento" value={nuevoCli.nit} onChange={(e) => setNuevoCli({ ...nuevoCli, nit: e.target.value })} />
                  <input className="v-in" placeholder="Teléfono" value={nuevoCli.telefono} onChange={(e) => setNuevoCli({ ...nuevoCli, telefono: e.target.value })} />
                  <input className="v-in" placeholder="Dirección" value={nuevoCli.direccion} onChange={(e) => setNuevoCli({ ...nuevoCli, direccion: e.target.value })} />
                  <button className="v-link" onClick={() => setNuevoCli(null)}>Cancelar cliente nuevo</button>
                </div>
              ) : (
                <>
                  <input className="v-in" placeholder="Buscar cliente por nombre o NIT…" value={busCli} onChange={(e) => setBusCli(e.target.value)} />
                  {sugeridos.map((c) => <div key={c.id} className="v-sug" onClick={() => { setCliente(c); setBusCli(""); }}>{c.nombre} <span className="v-sub">{c.nit ? "NIT " + c.nit + " · " : ""}{condiciones(c)}</span></div>)}
                  <button className="v-link" onClick={() => setNuevoCli({ nombre: busCli, nit: "", telefono: "", direccion: "" })}>+ Es un cliente nuevo</button>
                </>
              )}
            </div>

            <div className="v-card">
              <h3>Productos</h3>
              {items.map((i) => (
                <div className="v-item" key={i.productoId}>
                  <div style={{ flex: 1, minWidth: 0 }}>
                    <div className="v-inom">{i.nombre}</div>
                    <div className="v-sub">{i.codigo} · {i.cantidad} × {moneda(i.precio)}</div>
                  </div>
                  <div className="v-itot">{moneda(Math.round(i.cantidad * i.precio))}</div>
                  <button className="v-x" aria-label="Quitar" onClick={() => setItems((its) => its.filter((x) => x.productoId !== i.productoId))}>✕</button>
                </div>
              ))}
              <button className="v-add" onClick={() => setModal(true)}>+ Agrega un producto</button>
            </div>

            <div className="v-card">
              <h3>Notas para el pedido</h3>
              <textarea className="v-in" rows={2} placeholder="Dirección de entrega, condiciones, observaciones…" value={notas} onChange={(e) => setNotas(e.target.value)} />
              <div className="v-tot" style={{ marginTop: 10 }}>Total estimado: <strong>{moneda(total)}</strong> <span className="v-sub">(antes de IVA; el administrador factura)</span></div>
              <button className="v-pri v-wide" disabled={enviando} onClick={enviar}>{enviando ? "Enviando…" : "Enviar pedido"}</button>
            </div>
          </>
        )}

        {cat && vista === "rep" && <MiReporte rep={rep} mis={mis} estados={estados} />}

        {vista === "mis" && (
          <div className="v-card">
            <h3>Mis pedidos</h3>
            {mis.length === 0 && <div className="v-sub">Aún no has enviado pedidos.</div>}
            {[...mis].reverse().map((p) => (
              <div className="v-ped" key={p.id} onClick={() => setAbierto(abierto === p.id ? null : p.id)}>
                <div style={{ display: "flex", justifyContent: "space-between", gap: 8 }}>
                  <div><strong>{p.numero}</strong><div className="v-sub">{p.fecha} {p.hora} · {p.clienteNombre}</div></div>
                  <div style={{ textAlign: "right" }}>
                    <div className="v-itot">{moneda((p.items || []).reduce((s, i) => s + Math.round(i.cantidad * i.precio), 0))}</div>
                    <span className={"v-est " + estadoDe(p)}>{ETQ[estadoDe(p)] || estadoDe(p)}{estados[p.id] && estados[p.id].numero ? " · " + estados[p.id].numero : ""}</span>
                  </div>
                </div>
                {abierto === p.id && <div className="v-det">{(p.items || []).map((i, k) => <div key={k}>{i.cantidad} × {i.nombre}</div>)}{p.notas && <div className="v-sub">Notas: {p.notas}</div>}</div>}
              </div>
            ))}
          </div>
        )}
      </main>
      {modal && cat && <SelectorProducto indice={indice} enPedido={items} precioDe={precioDe} onElegir={agregar} onCerrar={() => setModal(false)} />}
    </div>
  );
}

const CSS = `
.v-app{min-height:100vh;background:#EEF1F5;font-family:Inter,system-ui,-apple-system,Segoe UI,sans-serif;color:#182228;padding-bottom:calc(24px + env(safe-area-inset-bottom))}
.v-head{background:#0B1F3A;color:#fff;display:flex;justify-content:space-between;align-items:center;padding:12px 14px;position:sticky;top:0;z-index:5}
.v-hbtn{background:#1E3A66;color:#fff;border:none;border-radius:6px;padding:7px 12px;font-size:14px;cursor:pointer}
.v-tabs{display:flex;background:#fff;border-bottom:1px solid #D8DEE2}
.v-tabs button{flex:1;padding:13px 4px;background:none;border:none;border-bottom:3px solid transparent;font-size:15px;font-weight:600;color:#5F717C;cursor:pointer}
.v-tabs button.on{color:#2563EB;border-bottom-color:#2563EB}
.v-main{max-width:640px;margin:0 auto;padding:12px}
.v-card{background:#fff;border:1px solid #E1E6EA;border-radius:12px;padding:14px;margin-bottom:12px}
.v-card h3{margin:0 0 10px;font-size:15px}
.v-in{width:100%;box-sizing:border-box;padding:11px 12px;border:1px solid #CBD3D9;border-radius:8px;font-size:16px;font-family:inherit}
.v-grid{display:grid;gap:8px}
.v-sub{font-size:13px;color:#7A8894}
.v-lab{display:block;font-size:13px;font-weight:600;margin:10px 0 4px}
.v-link{background:none;border:none;color:#2563EB;text-decoration:underline;cursor:pointer;font-size:14px;padding:6px 0}
.v-sug{padding:10px 8px;border-bottom:1px solid #EEF1F3;cursor:pointer}
.v-item{display:flex;align-items:flex-start;gap:10px;padding:11px 0;border-bottom:1px solid #EEF2F4}
.v-inom{font-weight:700;font-size:15px;overflow-wrap:anywhere}
.v-itot{font-weight:700;white-space:nowrap}
.v-x{background:none;border:none;color:#8B98A8;font-size:18px;cursor:pointer}
.v-add{display:block;width:100%;margin-top:12px;padding:16px;border:none;border-radius:14px;background:#F0F4F9;color:#2563EB;font-size:16px;font-weight:700;cursor:pointer}
.v-pri{background:#2563EB;color:#fff;border:none;border-radius:8px;padding:12px 18px;font-size:15px;font-weight:600;cursor:pointer}
.v-pri:disabled{background:#C9D6EE}
.v-sec{background:#fff;color:#182228;border:1px solid #CBD3D9;border-radius:8px;padding:12px 14px;font-size:14px;cursor:pointer}
.v-wide{width:100%;margin-top:12px;padding:15px}
.v-tot{font-size:15px}
.v-err{background:#FDECEA;color:#8A1F17;border-radius:10px;padding:12px;margin-bottom:12px;font-size:14px}
.v-ok{background:#E6F4EA;color:#1B5E32;border-radius:10px;padding:12px;margin-bottom:12px;font-size:14px}
.v-ped{padding:12px 0;border-bottom:1px solid #EEF2F4;cursor:pointer}
.v-det{margin-top:8px;font-size:14px}
.v-est{font-size:12px;font-weight:700;text-transform:uppercase}
.v-est.pendiente{color:#8B98A8}.v-est.porSeparar{color:#D93025}.v-est.enSeparacion{color:#C98A00}.v-est.despachado{color:#1B9E4B}.v-est.facturado{color:#2563EB}.v-est.rechazado{color:#B3261E}
.v-back{position:fixed;inset:0;background:rgba(10,20,35,.5);z-index:50;display:flex;align-items:center;justify-content:center;padding:12px}
.v-modal{background:#fff;border-radius:14px;padding:16px;width:100%;max-width:560px;max-height:92vh;display:flex;flex-direction:column}
.v-modal h3{margin:0 0 10px}
.v-lista{overflow-y:auto;max-height:min(52vh,420px);border:1px solid #D8DEE2;border-radius:8px;margin-top:8px}
.v-info{padding:7px 12px;font-size:12px;color:#6B7A85;background:#F6F8F9;position:sticky;top:0}
.v-fila{display:grid;grid-template-columns:90px 1fr auto;gap:8px;align-items:center;padding:10px 12px;border-bottom:1px solid #F0F3F5;cursor:pointer;font-size:14px}
.v-fila.act{background:#EAF1FE}
.v-cod{font-family:ui-monospace,Menlo,monospace;font-size:12px;color:#2563EB;font-weight:600}
.v-meta{font-size:12px;color:#5F717C;white-space:nowrap}
.v-acc{display:flex;gap:8px;justify-content:flex-end;flex-wrap:wrap;margin-top:12px}
@media (max-width:600px){.v-tabs button{font-size:13.5px}}
.v-barra{height:10px;background:#E3E8EB;border-radius:6px;overflow:hidden;margin:8px 0}
.v-barra>div{height:100%;border-radius:6px;transition:width .3s}
.v-kpis{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-top:8px}
.v-kpis>div{background:#F5F7FA;border-radius:10px;padding:10px}
.v-kpis span{display:block;font-size:12px;color:#7A8894;margin-bottom:2px}
.v-kpis strong{font-size:16px}
.v-dias{display:flex;align-items:flex-end;gap:2px;height:110px;margin:6px 0 4px}
.v-dia{flex:1;height:100%;display:flex;align-items:flex-end}
.v-dia>div{width:100%;border-radius:2px 2px 0 0}
.v-mes{display:grid;grid-template-columns:56px 1fr auto;gap:8px;align-items:center;padding:5px 0;font-size:14px}
@media (max-width:600px){.v-fila{grid-template-columns:1fr auto}.v-cod{grid-column:1/3}}
`;
